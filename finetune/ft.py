"""Fine-tune Tesseract 5 tiếng Việt (tessdata_best) – chạy bằng CPU.

Các bước (chạy từ thư mục gốc của dự án):

    .venv\\Scripts\\python.exe finetune\\ft.py check                 kiểm tra công cụ, tách model gốc
    .venv\\Scripts\\python.exe finetune\\ft.py synth --count 2000    sinh ảnh dòng chữ từ phông chữ (dữ liệu tổng hợp)
    .venv\\Scripts\\python.exe finetune\\ft.py import D:\\dataset     nhập dataset có sẵn (thư mục hoặc file nhãn .tsv/.csv/.jsonl)
    .venv\\Scripts\\python.exe finetune\\ft.py cut trang1.png a.pdf  cắt tài liệu thật thành từng dòng để gõ đáp án
    .venv\\Scripts\\python.exe finetune\\ft.py lstmf                 chuyển ảnh + đáp án thành dữ liệu huấn luyện
    .venv\\Scripts\\python.exe finetune\\ft.py train --iterations 1000
    .venv\\Scripts\\python.exe finetune\\ft.py eval                  so model gốc với model vừa huấn luyện
    .venv\\Scripts\\python.exe finetune\\ft.py export                xuất ra models\\tessdata_best\\vie_ft.traineddata

Dữ liệu là các cặp  <tên>.png  +  <tên>.gt.txt  (ảnh MỘT dòng chữ và đúng dòng chữ đó) nằm trong
finetune\\data\\<bộ dữ liệu>\\ . Xem finetune\\README.md.
"""
from __future__ import annotations

import argparse
import io
import os
import random
import re
import shutil
import subprocess
import sys
import time
import unicodedata
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

FT_DIR = Path(__file__).resolve().parent
ROOT = FT_DIR.parent
sys.path.insert(0, str(ROOT))
import tesseract_engine  # noqa: E402

BASE_LANG = "vie"
BASE_TRAINEDDATA = ROOT / "models" / "tessdata_best" / f"{BASE_LANG}.traineddata"
DATA_DIR = FT_DIR / "data"
LANGDATA_DIR = FT_DIR / "langdata"
WORK = FT_DIR / "work"
BASE_DIR = WORK / "base"            # các phần tách ra từ vie.traineddata
TESSDATA = WORK / "tessdata"        # vie.traineddata + configs\lstm.train dùng khi tạo .lstmf
LSTMF_DIR = WORK / "lstmf"
CKPT_DIR = WORK / "checkpoints"
LIST_TRAIN = WORK / "list.train"
LIST_EVAL = WORK / "list.eval"
EVAL_MEMBERS = WORK / "eval_members.txt"     # mọi dòng từng được xếp vào tập kiểm tra (không bao giờ đem huấn luyện)
TRAIN_MEMBERS = WORK / "train_members.txt"
TRAIN_LOG = WORK / "train.log"
TOOLS = ["tesseract", "combine_tessdata", "lstmtraining", "lstmeval"]
LANGDATA_URL = "https://raw.githubusercontent.com/tesseract-ocr/langdata_lstm/main/vie/vie.training_text"

# Phông chữ Windows có đủ chữ tiếng Việt, dùng khi sinh dữ liệu tổng hợp
FONTS = {
    "times": "times.ttf", "times-dam": "timesbd.ttf", "times-nghieng": "timesi.ttf", "times-dam-nghieng": "timesbi.ttf",
    "arial": "arial.ttf", "arial-dam": "arialbd.ttf", "arial-nghieng": "ariali.ttf",
    "tahoma": "tahoma.ttf", "tahoma-dam": "tahomabd.ttf",
    "calibri": "calibri.ttf", "calibri-dam": "calibrib.ttf",
    "cambria-dam": "cambriab.ttf",
    "segoe": "segoeui.ttf", "segoe-dam": "segoeuib.ttf",
    "verdana": "verdana.ttf", "verdana-dam": "verdanab.ttf",
    "courier": "cour.ttf", "courier-dam": "courbd.ttf",
}
NAME_RE = re.compile(r"[A-Za-z0-9_-]{1,40}")   # tên bộ dữ liệu / model: dùng làm tên thư mục và tên file
TRAIN_IMAGE_EXTS ={".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"}   # tesseract đọc thẳng được
IMPORT_IMAGE_EXTS = TRAIN_IMAGE_EXTS | {".webp", ".gif"}                  # lệnh import đổi sang PNG
# Dataset đã chia sẵn: ảnh nằm trong thư mục con có tên này thì chỉ dùng để kiểm tra, không đem huấn luyện
EVAL_DIR_NAMES = {"test", "tests", "val", "valid", "validation", "eval", "dev", "kiem_tra", "kiemtra"}
REVIEW_NAME = "ocr_review.tsv"     # trong finetune\data\<bộ>\: kết quả lệnh review (OCR đọc lại từng dòng)
EVAL_LIST_NAME = "eval_list.txt"   # trong finetune\data\<bộ>\: tên các dòng (không đuôi) thuộc tập kiểm tra
VIETNAMESE_PROBE ="ăâđêôơưạảấầẩẫậắằẳẵặẹẻẽếềểễệỉịọỏốồổỗộớờởỡợụủứừửữựỳỵỷỹĐƯƠ"
# Ký tự không có trong bảng ký tự của model gốc -> đổi sang ký tự gần nhất mà model biết
REPLACEMENTS = {"–": "-", "—": "-", "…": "...", "‘": "'", "’": "'", "\u00a0": " ", "\t": " "}


def log(*args):
    print(*args, flush=True)


def rel(path: Path) -> str:
    """Đường dẫn tương đối so với finetune\\ (mọi công cụ đều chạy với cwd = finetune\\)."""
    return os.path.relpath(path, FT_DIR).replace("\\", "/")


def tool(name: str) -> Path:
    exe = tesseract_engine.find_tesseract()
    if exe is None:
        raise SystemExit("Chua cai Tesseract (xem README.md o thu muc goc).")
    path = exe.parent / f"{name}.exe"
    if not path.is_file():
        raise SystemExit(
            f"Khong thay {path.name} canh tesseract.exe ({exe.parent}). "
            "Can ban Tesseract day du cua UB Mannheim (co kem cong cu huan luyen)."
        )
    return path


def run(name: str, args: list[str], **kwargs) -> subprocess.CompletedProcess:
    return subprocess.run(
        [str(tool(name))] + args, cwd=str(FT_DIR), capture_output=True,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), **kwargs,
    )


def out_text(proc: subprocess.CompletedProcess) -> str:
    return (proc.stdout + proc.stderr).decode("utf-8", "replace").replace("\r\n", "\n")


# ----------------------------------------------------------------------------
# check: công cụ + model gốc
# ----------------------------------------------------------------------------
def ensure_base(quiet: bool = True) -> None:
    """Tách vie.traineddata thành các phần (mạng LSTM, bảng ký tự...) và dựng work\\tessdata."""
    if not BASE_TRAINEDDATA.is_file():
        raise SystemExit(f"Thieu {BASE_TRAINEDDATA} - chay: python download_model.py tesseract")
    if not (BASE_DIR / f"{BASE_LANG}.lstm").is_file():
        BASE_DIR.mkdir(parents=True, exist_ok=True)
        proc = run("combine_tessdata", ["-u", os.path.relpath(BASE_TRAINEDDATA, FT_DIR), rel(BASE_DIR / f"{BASE_LANG}.")])
        if not (BASE_DIR / f"{BASE_LANG}.lstm").is_file():
            raise SystemExit("Khong tach duoc model goc:\n" + out_text(proc))
    if not (TESSDATA / f"{BASE_LANG}.traineddata").is_file():
        (TESSDATA / "configs").mkdir(parents=True, exist_ok=True)
        shutil.copy2(BASE_TRAINEDDATA, TESSDATA / f"{BASE_LANG}.traineddata")
    for name in ("lstm.train", "tsv"):   # lstm.train: tạo .lstmf; tsv: lấy toạ độ từng dòng cho lệnh cut
        config = TESSDATA / "configs" / name
        if not config.is_file():
            src = tool("tesseract").parent / "tessdata" / "configs" / name
            if not src.is_file():
                raise SystemExit(f"Khong thay {src} - ban cai Tesseract thieu thu muc tessdata\\configs.")
            config.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, config)
    if not quiet:
        log(f"Model goc: {BASE_TRAINEDDATA}")
        log(f"Da tach vao: {BASE_DIR}")


def charset() -> set[str]:
    ensure_base()
    lines = (BASE_DIR / f"{BASE_LANG}.lstm-unicharset").read_text(encoding="utf-8").split("\n")[1:]
    return {line.split(" ")[0] for line in lines if line} - {"NULL", "Joined", "|Broken|0|1"}


def clean_text(text: str) -> str:
    """Chuẩn hoá đáp án về dạng model dùng: chữ dựng sẵn (NFC), một dấu cách giữa các từ."""
    text = unicodedata.normalize("NFC", text)
    for a, b in REPLACEMENTS.items():
        text = text.replace(a, b)
    return re.sub(r"\s+", " ", text).strip()


def unknown_chars(text: str, known: set[str]) -> list[str]:
    return sorted({c for c in text if c != " " and c not in known})


def cmd_check(args) -> None:
    for name in TOOLS:
        proc = subprocess.run([str(tool(name)), "--version"], capture_output=True)
        version = out_text(proc).strip().split("\n")[0]
        log(f"  {name:18} {version}")
    ensure_base(quiet=False)
    version = (BASE_DIR / f"{BASE_LANG}.version").read_text(encoding="utf-8", errors="replace").strip()
    log(f"Mang cua model goc: {version}")
    log(f"Bang ky tu: {len(charset())} ky tu (khong co dau gach dai va dau ba cham; chung duoc doi thanh - va ...)")
    text = LANGDATA_DIR / "vie.training_text"
    log(f"Van ban huan luyen: {text} ({'co' if text.is_file() else 'CHUA CO - lenh synth se tu tai'})")
    pairs = sum(1 for _ in DATA_DIR.rglob("*.gt.txt")) if DATA_DIR.is_dir() else 0
    log(f"Du lieu hien co trong finetune\\data: {pairs} dong")
    log("Moi truong san sang.")


# ----------------------------------------------------------------------------
# synth: sinh ảnh dòng chữ từ phông chữ
# ----------------------------------------------------------------------------
def load_corpus(path: Path | None, known: set[str]) -> list[str]:
    if path is None:
        path = LANGDATA_DIR / "vie.training_text"
        if not path.is_file():
            import urllib.request

            log("Dang tai van ban huan luyen tieng Viet cua Tesseract (22 MB)...")
            LANGDATA_DIR.mkdir(parents=True, exist_ok=True)
            urllib.request.urlretrieve(LANGDATA_URL, path)
    lines = []
    for raw in path.read_text(encoding="utf-8").split("\n"):
        line = clean_text(raw)
        if len(line) >= 8 and not unknown_chars(line, known):
            lines.append(line)
    if not lines:
        raise SystemExit(f"Khong co dong nao dung duoc trong {path}")
    return lines


def take_words(line: str, max_chars: int) -> str:
    out = ""
    for word in line.split(" "):
        if out and len(out) + 1 + len(word) > max_chars:
            break
        out = f"{out} {word}".strip()
    return out


def render_line(text: str, font_file: str, rng: random.Random, clean: bool = False) -> Image.Image:
    size = rng.randint(34, 58)
    font = ImageFont.truetype(font_file, size)
    left, top, right, bottom = font.getbbox(text)
    pad_x, pad_y = rng.randint(8, 22), rng.randint(6, 16)
    ascent, descent = font.getmetrics()
    width = right - left + 2 * pad_x
    height = ascent + descent + 2 * pad_y
    background = 255 if clean else rng.randint(228, 255)
    ink = 0 if clean else rng.randint(0, 75)
    img = Image.new("L", (width, height), background)
    ImageDraw.Draw(img).text((pad_x - left, pad_y), text, font=font, fill=ink)
    if not clean:
        if rng.random() < 0.5:    # lệch nhẹ như khi scan
            img = img.rotate(rng.uniform(-0.7, 0.7), resample=Image.BICUBIC, fillcolor=background)
        if rng.random() < 0.6:    # hơi mờ
            img = img.filter(ImageFilter.GaussianBlur(rng.uniform(0.3, 1.1)))
        if rng.random() < 0.4:    # độ phân giải thấp: thu nhỏ rồi phóng lại
            scale = rng.uniform(0.45, 0.8)
            small = img.resize((max(8, int(width * scale)), max(8, int(height * scale))), Image.BICUBIC)
            img = small.resize((width, height), Image.BICUBIC)
        if rng.random() < 0.5:    # nhiễu hạt
            noise = Image.effect_noise((width, height), rng.uniform(4, 14))
            img = Image.blend(img, noise, rng.uniform(0.04, 0.12))
    return img


def font_glyphs(font_file: str, chars: set[str]) -> set[str]:
    """Các ký tự mà phông thật sự có hình chữ (phông thiếu chữ sẽ vẽ ra một ô vuông giống hệt nhau)."""
    font = ImageFont.truetype(font_file, 40)

    def bitmap(ch: str) -> bytes:
        img = Image.new("L", (80, 80), 0)
        ImageDraw.Draw(img).text((10, 10), ch, font=font, fill=255)
        return img.tobytes()

    missing = bitmap("￿")
    return {c for c in chars if bitmap(c) != missing}


def cmd_synth(args) -> None:
    known = charset()
    rng = random.Random(args.seed)
    fonts_dir = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "Fonts"
    names = args.fonts or list(FONTS)
    fonts, glyphs = {}, {}
    for name in names:
        if name not in FONTS:
            raise SystemExit(f"Khong co phong '{name}'. Chon trong: {', '.join(FONTS)}")
        if not (fonts_dir / FONTS[name]).is_file():
            log(f"  [bo qua] may nay khong co phong {FONTS[name]}")
            continue
        glyphs[name] = font_glyphs(str(fonts_dir / FONTS[name]), known)
        if not (set(VIETNAMESE_PROBE) & known) <= glyphs[name]:
            log(f"  [bo qua] phong {FONTS[name]} thieu chu tieng Viet")
            continue
        fonts[name] = str(fonts_dir / FONTS[name])
    if not fonts:
        raise SystemExit("Khong co phong chu nao dung duoc.")
    corpus = load_corpus(Path(args.text) if args.text else None, known)
    out_dir = DATA_DIR / args.name
    out_dir.mkdir(parents=True, exist_ok=True)
    start = len(list(out_dir.glob("*.gt.txt")))
    font_names = sorted(fonts)
    made = 0
    while made < args.count:
        text = take_words(rng.choice(corpus), rng.randint(25, 70))
        if rng.random() < args.upper:
            text = text.upper()
        font_name = font_names[(start + made) % len(font_names)]   # chia đều cho các phông
        if len(text) < 4 or unknown_chars(text, glyphs[font_name]):
            continue   # có ký tự model không biết hoặc phông không có hình chữ
        stem = f"{font_name}_{start + made + 1:06d}"
        render_line(text, fonts[font_name], rng, clean=args.clean).save(out_dir / f"{stem}.png")
        (out_dir / f"{stem}.gt.txt").write_text(text + "\n", encoding="utf-8")
        made += 1
    log(f"Da sinh {made} dong vao {out_dir} ({len(fonts)} phong, {args.upper:.0%} dong CHU IN HOA).")


# ----------------------------------------------------------------------------
# cut: cắt tài liệu thật thành từng dòng, kèm bản nháp đáp án để sửa tay
# ----------------------------------------------------------------------------
def page_images(path: Path):
    if path.suffix.lower() == ".pdf":
        import pymupdf

        with pymupdf.open(str(path)) as doc:
            for i, page in enumerate(doc):
                pix = page.get_pixmap(dpi=300, colorspace=pymupdf.csRGB, alpha=False)
                yield f"{path.stem}_p{i + 1}", Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    else:
        img = Image.open(str(path))
        for i in range(getattr(img, "n_frames", 1)):
            img.seek(i)
            yield (path.stem if i == 0 else f"{path.stem}_p{i + 1}"), img.convert("RGB")


def cmd_cut(args) -> None:
    ensure_base()
    out_dir = DATA_DIR / args.name
    out_dir.mkdir(parents=True, exist_ok=True)
    total = 0
    for src in args.files:
        path = Path(src)
        if not path.is_file():
            log(f"  [bo qua] khong thay {src}")
            continue
        for stem, img in page_images(path):
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            proc = run("tesseract", ["stdin", "stdout", "--tessdata-dir", rel(TESSDATA), "-l", BASE_LANG,
                                     "--oem", "1", "--psm", str(args.psm), "tsv"], input=buf.getvalue())
            if proc.returncode != 0:
                log(f"  [loi] {stem}: {proc.stderr.decode('utf-8', 'replace')[-300:]}")
                continue
            lines: dict[tuple, dict] = {}
            for row in proc.stdout.decode("utf-8", "replace").replace("\r\n", "\n").split("\n")[1:]:
                cols = row.split("\t")
                if len(cols) < 12:
                    continue
                key = tuple(cols[1:5])   # trang, khối, đoạn, dòng
                if cols[0] == "4":
                    x, y, w, h = map(int, cols[6:10])
                    lines.setdefault(key, {"words": []})["box"] = (x, y, x + w, y + h)
                elif cols[0] == "5" and cols[11].strip():
                    lines.setdefault(key, {"words": []})["words"].append(cols[11].strip())
            n = 0
            for item in lines.values():
                if "box" not in item or not item["words"]:
                    continue
                x0, y0, x1, y1 = item["box"]
                if y1 - y0 < 12 or x1 - x0 < 30:
                    continue
                pad = 6
                crop = img.crop((max(0, x0 - pad), max(0, y0 - pad), min(img.width, x1 + pad), min(img.height, y1 + pad)))
                n += 1
                name = f"{stem}_l{n:03d}"
                crop.save(out_dir / f"{name}.png")
                (out_dir / f"{name}.gt.txt").write_text(clean_text(" ".join(item["words"])) + "\n", encoding="utf-8")
            total += n
            log(f"  {stem}: {n} dong")
    log(f"Da cat {total} dong vao {out_dir}.")
    log("QUAN TRONG: file .gt.txt moi la ban nhap do Tesseract doc. Mo tung file, sua cho dung voi anh .png")
    log("(va xoa cap file nao cat hong) truoc khi chay lenh lstmf.")


# ----------------------------------------------------------------------------
# import: đưa dataset có sẵn (nhiều định dạng) về dạng <ten>.png + <ten>.gt.txt
# ----------------------------------------------------------------------------
IMAGE_COLUMNS = ("image", "image_path", "img", "img_path", "file", "filename", "file_name", "path", "anh")
TEXT_COLUMNS = ("text", "label", "gt", "ground_truth", "transcription", "transcript", "content", "noi_dung")


def read_utf8(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        raise SystemExit(
            f"{path} khong phai ma UTF-8. Mo bang Notepad > File > Save As > Encoding: UTF-8 "
            "(Excel: Save As > 'CSV UTF-8 (Comma delimited)')."
        ) from None


def _pick(row: dict, names: tuple) -> str | None:
    lowered = {str(k).strip().lower(): v for k, v in row.items()}
    for n in names:
        if n in lowered and lowered[n] is not None:
            return str(lowered[n])
    return None


def read_label_file(path: Path) -> list[tuple[str, str]]:
    """File nhãn -> [(đường dẫn ảnh, chữ)]. Nhận:
    - .tsv / .txt : mỗi dòng 'duong_dan_anh<TAB>chu' (kiểu PaddleOCR)
    - .csv        : có dòng tiêu đề (cột ảnh: image/file/path..., cột chữ: text/label...) hoặc 2 cột không tiêu đề
    - .jsonl/.json: mỗi bản ghi {"image": ..., "text": ...} (tên khoá như .csv)
    """
    import csv
    import json

    raw = read_utf8(path)
    ext = path.suffix.lower()
    pairs: list[tuple[str, str]] = []
    if ext in (".jsonl", ".json"):
        if ext == ".json":
            data = json.loads(raw)
            records = data if isinstance(data, list) else [{"image": k, "text": v} for k, v in data.items()]
        else:
            records = [json.loads(l) for l in raw.splitlines() if l.strip()]
        for r in records:
            img, text = _pick(r, IMAGE_COLUMNS), _pick(r, TEXT_COLUMNS)
            if img is not None and text is not None:
                pairs.append((img, text))
    elif ext == ".csv":
        rows = list(csv.reader(io.StringIO(raw)))
        if not rows:
            return []
        header = [h.strip().lower() for h in rows[0]]
        img_col = next((header.index(c) for c in IMAGE_COLUMNS if c in header), None)
        txt_col = next((header.index(c) for c in TEXT_COLUMNS if c in header), None)
        if img_col is None or txt_col is None:   # không có tiêu đề: cột 1 = ảnh, cột 2 = chữ
            img_col, txt_col, body = 0, 1, rows
        else:
            body = rows[1:]
        pairs = [(r[img_col], r[txt_col]) for r in body if len(r) > max(img_col, txt_col)]
    else:
        for line in raw.splitlines():
            if "\t" in line:
                img, text = line.split("\t", 1)
                pairs.append((img, text))
    return pairs


def cmd_import(args) -> None:
    known = charset()
    src = Path(args.source).expanduser().resolve()
    if not src.exists():
        raise SystemExit(f"Khong thay {src}")
    out_dir = DATA_DIR / args.name
    if out_dir.exists() and any(out_dir.iterdir()) and not args.append:
        raise SystemExit(f"{out_dir} da co du lieu. Dung --name khac, hoac --append de them vao.")
    out_dir.mkdir(parents=True, exist_ok=True)

    # 1) Gom các cặp (ảnh, chữ)
    pairs: list[tuple[Path, str]] = []
    no_text = []
    eval_imgs: set[Path] = set()   # ảnh trong thư mục con test/val...: giữ cách chia có sẵn của dataset
    if src.is_dir():
        for img in sorted(src.rglob("*")):
            if img.suffix.lower() not in IMPORT_IMAGE_EXTS:
                continue
            for cand in (img.with_name(img.stem + ".gt.txt"), img.with_suffix(".txt")):
                if cand.is_file():
                    pairs.append((img, read_utf8(cand)))
                    if any(part.lower() in EVAL_DIR_NAMES for part in img.relative_to(src).parent.parts):
                        eval_imgs.add(img)
                    break
            else:
                no_text.append(img)
    else:
        root = Path(args.root).resolve() if args.root else src.parent
        for img, text in read_label_file(src):
            p = Path(img.strip())
            pairs.append((p if p.is_absolute() else root / p, text))
    if not pairs:
        raise SystemExit("Khong tim thay cap anh + chu nao. Xem cac dinh dang ho tro: ft.py import -h")

    # 2) Kiểm tra và chép vào finetune\data\<name>
    start = len(list(out_dir.glob("*.gt.txt")))
    stats = Counter()
    bad_chars: Counter = Counter()
    examples: dict[str, str] = {}
    eval_stems: list[str] = []
    for i, (img_path, text) in enumerate(pairs):
        if "\n" in text.strip():
            stats["nhieu_dong"] += 1
            examples.setdefault("nhieu_dong", str(img_path))
            continue
        text = clean_text(text)
        if not text:
            stats["rong"] += 1
            continue
        if not img_path.is_file():
            stats["thieu_anh"] += 1
            examples.setdefault("thieu_anh", str(img_path))
            continue
        try:
            with Image.open(img_path) as im:
                im.load()
                w, h = im.size
                stem = f"{start + i + 1:06d}_{re.sub(r'[^0-9A-Za-z_-]+', '_', img_path.stem)[:40]}"
                if img_path.suffix.lower() in TRAIN_IMAGE_EXTS and im.mode in ("L", "RGB", "1", "P"):
                    shutil.copy2(img_path, out_dir / f"{stem}{img_path.suffix.lower()}")
                else:   # webp, ảnh có kênh trong suốt, 16 bit...: đổi sang PNG nền trắng
                    rgba = im.convert("RGBA")
                    bg = Image.new("RGB", rgba.size, "white")
                    bg.paste(rgba, mask=rgba.split()[-1])
                    bg.save(out_dir / f"{stem}.png")
        except Exception as exc:  # noqa: BLE001
            stats["anh_hong"] += 1
            examples.setdefault("anh_hong", f"{img_path}: {exc}")
            continue
        if h > w:
            stats["anh_doc"] += 1
            examples.setdefault("anh_doc", str(img_path))
        bad = unknown_chars(text, known)
        if bad:
            stats["ky_tu_la"] += 1
            bad_chars.update(bad)
        (out_dir / f"{stem}.gt.txt").write_text(text + "\n", encoding="utf-8")
        stats["ok"] += 1
        if img_path in eval_imgs:
            eval_stems.append(stem)

    log(f"Da nhap {stats['ok']} dong vao {out_dir}")
    notes = {
        "nhieu_dong": "bo qua: dap an co nhieu dong (Tesseract chi hoc anh MOT dong chu)",
        "thieu_anh": "bo qua: khong thay file anh",
        "anh_hong": "bo qua: khong mo duoc anh",
        "rong": "bo qua: dap an rong",
        "anh_doc": "CANH BAO: anh cao hon rong - co the khong phai anh mot dong chu (van giu lai)",
        "ky_tu_la": "CANH BAO: co ky tu model khong biet - lenh lstmf se bo qua cac dong nay",
    }
    for key, note in notes.items():
        if stats[key]:
            log(f"  {stats[key]:6} dong  {note}" + (f"\n          vd: {examples[key]}" if key in examples else ""))
    if bad_chars:
        log("          ky tu la hay gap: " + " ".join(f"{c}({n})" for c, n in bad_chars.most_common(15)))
    if no_text:
        log(f"  {len(no_text):6} anh khong co file chu di kem (bo qua), vd: {no_text[0]}")
    if eval_stems:
        with (out_dir / EVAL_LIST_NAME).open("a", encoding="utf-8", newline="\n") as f:
            f.write("".join(s + "\n" for s in eval_stems))
        dirs = sorted({part for i in eval_imgs for part in i.relative_to(src).parent.parts
                       if part.lower() in EVAL_DIR_NAMES})
        log(f"Giu cach chia co san: {len(eval_stems)} dong trong thu muc {', '.join(dirs)} chi dung de KIEM TRA, "
            f"{stats['ok'] - len(eval_stems)} dong con lai de huan luyen.")
        if len(eval_stems) == stats["ok"]:
            log("  Luu y: ca bo nay chi dung de kiem tra, khong dong nao duoc dem huan luyen.")
    log("Tiep theo:  ft.py lstmf")


# ----------------------------------------------------------------------------
# lstmf: ảnh + đáp án -> .box -> .lstmf, rồi chia danh sách huấn luyện / kiểm tra
# ----------------------------------------------------------------------------
def write_box(image: Path, text: str) -> None:
    """File .box kiểu "cả dòng": mỗi ký tự mang khung của cả dòng (giống generate_line_box.py của tesstrain)."""
    with Image.open(image) as img:
        width, height = img.size
    rows = [f"{ch} 0 0 {width} {height} 0" for ch in text]
    rows.append(f"\t {width} {height} {width + 1} {height + 1} 0")
    image.with_suffix(".box").write_text("\n".join(rows) + "\n", encoding="utf-8", newline="\n")


def make_lstmf(image: Path, known: set[str], force: bool) -> tuple[Path | None, str]:
    gt = image.with_name(image.stem + ".gt.txt")
    text = clean_text(gt.read_text(encoding="utf-8"))
    if not text:
        return None, "dap an rong"
    bad = unknown_chars(text, known)
    if bad:
        return None, "ky tu ngoai bang ky tu cua model: " + " ".join(bad)
    out_base = LSTMF_DIR / image.parent.relative_to(DATA_DIR) / image.stem
    lstmf = out_base.with_suffix(".lstmf")
    if lstmf.is_file() and not force and lstmf.stat().st_mtime >= max(gt.stat().st_mtime, image.stat().st_mtime):
        return lstmf, ""
    out_base.parent.mkdir(parents=True, exist_ok=True)
    write_box(image, text)
    proc = run("tesseract", [rel(image), rel(out_base), "--tessdata-dir", rel(TESSDATA), "-l", BASE_LANG,
                             "--psm", "13", "lstm.train"])
    if not lstmf.is_file() or lstmf.stat().st_size == 0:
        return None, "tesseract khong tao duoc .lstmf: " + out_text(proc).strip()[-200:]
    return lstmf, ""


def _read_members(path: Path) -> set[str]:
    return {l.strip() for l in path.read_text(encoding="utf-8").split("\n") if l.strip()} if path.is_file() else set()


def split(good: list[Path], eval_ratio: float, seed: int) -> tuple[list[Path], list[Path]]:
    """Chia tập huấn luyện / kiểm tra, CỐ ĐỊNH qua các lần chạy.

    Dòng đã từng được xếp vào tập nào thì giữ nguyên tập đó (ghi trong work\\eval_members.txt,
    work\\train_members.txt), chỉ dòng mới được chia. Nếu chia lại từ đầu mỗi lần thêm dữ liệu, các dòng
    model cũ đã học có thể rơi vào tập kiểm tra và số đo của model cũ đẹp giả.
    Dòng mới được chia theo từng bộ dữ liệu, nên bộ nhỏ (vài chục dòng) vẫn có dòng kiểm tra.
    """
    if not EVAL_MEMBERS.is_file() and LIST_EVAL.is_file():   # lần đầu dùng cách chia cố định: lấy từ danh sách cũ
        EVAL_MEMBERS.write_text(LIST_EVAL.read_text(encoding="utf-8"), encoding="utf-8", newline="\n")
        TRAIN_MEMBERS.write_text(LIST_TRAIN.read_text(encoding="utf-8"), encoding="utf-8", newline="\n")
    in_eval, in_train = _read_members(EVAL_MEMBERS), _read_members(TRAIN_MEMBERS)
    eval_set, train_set, new = [], [], {}
    for p in good:
        key = rel(p)
        if key in in_eval:
            eval_set.append(p)
        elif key in in_train:
            train_set.append(p)
        else:
            new.setdefault(dataset_of(p), []).append(p)
    rng = random.Random(seed)
    for name in sorted(new):
        items = sorted(new[name])
        fixed = _read_members(DATA_DIR / name / EVAL_LIST_NAME)
        if fixed:   # dataset đã chia sẵn (thư mục test/val lúc nhập): theo đúng cách chia đó
            ev = [p for p in items if p.stem in fixed]
            tr = [p for p in items if p.stem not in fixed]
        else:
            rng.shuffle(items)
            n_eval = max(1, round(len(items) * eval_ratio))
            ev, tr = items[:n_eval], items[n_eval:]
        eval_set += ev
        train_set += tr
        in_eval |= {rel(p) for p in ev}
        in_train |= {rel(p) for p in tr}
    EVAL_MEMBERS.write_text("\n".join(sorted(in_eval)) + "\n", encoding="utf-8", newline="\n")
    TRAIN_MEMBERS.write_text("\n".join(sorted(in_train)) + "\n", encoding="utf-8", newline="\n")
    # Danh sách huấn luyện phải xáo trộn: lstmtraining đọc lần lượt từ đầu danh sách, nếu sắp theo tên file
    # (theo phông, theo bộ dữ liệu) thì vài nghìn vòng đầu chỉ thấy một phần dữ liệu.
    train_set = sorted(train_set)
    random.Random(seed).shuffle(train_set)
    return sorted(eval_set), train_set


def cmd_lstmf(args) -> None:
    known = charset()
    datasets = [DATA_DIR / d for d in args.data] if args.data else [d for d in sorted(DATA_DIR.iterdir()) if d.is_dir()]
    images = []
    for d in datasets:
        if not d.is_dir():
            raise SystemExit(f"Khong thay thu muc du lieu {d}")
        images += [p for p in sorted(d.rglob("*")) if p.suffix.lower() in TRAIN_IMAGE_EXTS
                   and p.with_name(p.stem + ".gt.txt").is_file()]
    if not images:
        raise SystemExit("Chua co du lieu: can cac cap <ten>.png + <ten>.gt.txt trong finetune\\data\\<bo du lieu>\\")
    log(f"Dang tao .lstmf cho {len(images)} dong...")
    t0 = time.time()
    good, skipped = [], []
    with ThreadPoolExecutor(max_workers=max(1, (os.cpu_count() or 2) - 1)) as pool:
        for image, (lstmf, why) in zip(images, pool.map(lambda p: make_lstmf(p, known, args.force), images)):
            (good.append(lstmf) if lstmf else skipped.append((image, why)))
    for image, why in skipped[:15]:
        log(f"  [bo qua] {rel(image)}: {why}")
    if len(skipped) > 15:
        log(f"  ... va {len(skipped) - 15} dong khac bi bo qua")
    if len(good) < 10:
        raise SystemExit(f"Chi co {len(good)} dong hop le - qua it de huan luyen.")
    eval_set, train_set = split(good, args.eval_ratio, args.seed)
    LIST_EVAL.write_text("\n".join(rel(p) for p in eval_set) + "\n", encoding="utf-8", newline="\n")
    LIST_TRAIN.write_text("\n".join(rel(p) for p in train_set) + "\n", encoding="utf-8", newline="\n")
    log(f"Xong sau {time.time() - t0:.0f} giay: {len(train_set)} dong huan luyen, {len(eval_set)} dong kiem tra, "
        f"{len(skipped)} dong bi bo qua.")
    for name, n in sorted(Counter(dataset_of(p) for p in good).items()):
        log(f"  bo du lieu {name}: {n} dong")
    # Kinh nghiệm: khoảng 1,5 lượt qua toàn bộ dữ liệu là đủ; ít nhất 2000 vòng
    suggest = max(2000, round(len(train_set) * 1.5 / 1000) * 1000)
    log(f"Goi y:  ft.py train --iterations {suggest}   (khoang {suggest / 9 / 60:.0f} phut tren may nay)")


# ----------------------------------------------------------------------------
# review: cho model đọc lại từng dòng của một bộ dữ liệu để tìm đáp án nghi sai
# ----------------------------------------------------------------------------
def default_review_model() -> str:
    return "vie_ft" if BASE_TRAINEDDATA.with_name("vie_ft.traineddata").is_file() else BASE_LANG


def read_review(dataset_dir: Path) -> tuple[str, dict[str, tuple[float, str]]]:
    """-> (model, {id ảnh: (tỉ lệ lệch, chữ OCR)}); id ảnh = đường dẫn tương đối trong bộ dữ liệu."""
    f = dataset_dir / REVIEW_NAME
    if not f.is_file():
        return "", {}
    model, rows = "", {}
    for line in f.read_text(encoding="utf-8").split("\n"):
        parts = line.split("\t")
        if line.startswith("#"):
            model = parts[1] if len(parts) > 1 else ""
        elif len(parts) == 3:
            rows[parts[0]] = (float(parts[1]), parts[2])
    return model, rows


def write_review(dataset_dir: Path, model: str, rows: dict[str, tuple[float, str]]) -> None:
    body = "".join(f"{k}\t{c:.4f}\t{h}\n" for k, (c, h) in sorted(rows.items()))
    (dataset_dir / REVIEW_NAME).write_text(f"#\t{model}\t{time.strftime('%Y-%m-%d %H:%M')}\n" + body,
                                           encoding="utf-8", newline="\n")


def line_error(truth: str, ocr: str) -> float:
    return levenshtein(truth, ocr) / max(1, len(truth))


def cmd_review(args) -> None:
    d = DATA_DIR / args.name
    if not d.is_dir():
        raise SystemExit(f"Khong co bo du lieu {d}")
    images = [p for p in sorted(d.rglob("*")) if p.suffix.lower() in TRAIN_IMAGE_EXTS
              and p.with_name(p.stem + ".gt.txt").is_file()]
    if not images:
        raise SystemExit("Bo du lieu rong.")
    model = args.model or default_review_model()
    ensure_base()
    temp = None
    if model == BASE_LANG:
        lang = BASE_LANG
    else:
        lang = f"{model}_review"
        temp = TESSDATA / f"{lang}.traineddata"
        if BASE_TRAINEDDATA.with_name(f"{model}.traineddata").is_file():
            shutil.copy2(BASE_TRAINEDDATA.with_name(f"{model}.traineddata"), temp)
        elif last_checkpoint(model).is_file():
            export_model(model, temp)
        else:
            raise SystemExit(f"Khong thay model '{model}' (models\\tessdata_best\\{model}.traineddata hoac checkpoint).")
    log(f"Cho model {model} doc lai {len(images)} dong cua bo {args.name}...")
    t0 = time.time()
    batches = [images[i:i + 50] for i in range(0, len(images), 50)]
    try:
        with ThreadPoolExecutor(max_workers=max(1, (os.cpu_count() or 2) - 1)) as pool:
            outs = list(pool.map(lambda b: recognize(lang, b), batches))
    finally:
        if temp:
            temp.unlink(missing_ok=True)
    rows = {}
    for batch, texts in zip(batches, outs):
        for img, text in zip(batch, texts):
            truth = clean_text(img.with_name(img.stem + ".gt.txt").read_text(encoding="utf-8"))
            rows[img.relative_to(d).as_posix()] = (line_error(truth, text), text)
    write_review(d, model, rows)
    errs = [c for c, _ in rows.values()]
    log(f"Xong sau {time.time() - t0:.0f} giay. So dap an voi chu model {model} doc duoc:")
    log(f"  {sum(c == 0 for c in errs):6} dong khop hoan toan")
    log(f"  {sum(0 < c <= 0.1 for c in errs):6} dong lech it (<= 10% ky tu)")
    log(f"  {sum(0.1 < c <= 0.3 for c in errs):6} dong lech nhieu (10-30%)")
    log(f"  {sum(c > 0.3 for c in errs):6} dong lech rat nhieu (> 30%) - thuong la anh cat hong, con dau/chu ky de len, hoac dap an sai")
    log("Dong lech chua chac la dap an sai (model cung co the doc sai), nhung la cho nen xem truoc.")
    log("Xem: trang /finetune > Xem / sua > tick 'Chi dong lech voi OCR'.")


# ----------------------------------------------------------------------------
# train / export / eval
# ----------------------------------------------------------------------------
def need_lists() -> None:
    if not LIST_TRAIN.is_file() or not LIST_EVAL.is_file():
        raise SystemExit("Chua co danh sach du lieu - chay lenh lstmf truoc.")


def last_checkpoint(name: str) -> Path:
    return CKPT_DIR / f"{name}_checkpoint"


CKPT_FILE_RE = re.compile(r"^(.+)_\d+(?:\.\d+)?_\d+_\d+\.checkpoint$")   # file "model tốt nhất" của lstmtraining


def checkpoint_files(name: str) -> list[Path]:
    """Mọi file kết quả huấn luyện của đúng model này (không lẫn sang model có tên bắt đầu giống, vd vie_ft2)."""
    if not CKPT_DIR.is_dir():
        return []
    return [f for f in CKPT_DIR.iterdir()
            if f.name in (f"{name}_checkpoint", f"{name}.from")
            or ((m := CKPT_FILE_RE.match(f.name)) and m.group(1) == name)]


def source_of(name: str) -> str:
    """Model mà `name` bắt đầu học từ đó (ghi lúc bắt đầu huấn luyện)."""
    f = CKPT_DIR / f"{name}.from"
    return f.read_text(encoding="utf-8").strip() if f.is_file() else BASE_LANG


def source_start(source: str) -> Path:
    """Điểm xuất phát để học từ model `source`: model gốc, kết quả huấn luyện của nó, hoặc file đã xuất."""
    if source == BASE_LANG:
        return BASE_DIR / f"{BASE_LANG}.lstm"
    if last_checkpoint(source).is_file():
        return last_checkpoint(source)
    traineddata = BASE_TRAINEDDATA.with_name(f"{source}.traineddata")
    if traineddata.is_file():   # chỉ còn file đã xuất: tách mạng LSTM ra để học tiếp
        out = WORK / "sources" / f"{source}.lstm"
        out.parent.mkdir(parents=True, exist_ok=True)
        proc = run("combine_tessdata", ["-e", os.path.relpath(traineddata, FT_DIR), rel(out)])
        if out.is_file() and out.stat().st_size > 0:
            return out
        raise SystemExit(f"Khong tach duoc mang LSTM tu {traineddata}:\n" + out_text(proc)[-400:])
    raise SystemExit(f"Khong co model '{source}' (chua huan luyen, cung khong co {traineddata.name}).")


def cmd_train(args) -> None:
    ensure_base()
    need_lists()
    if args.source == args.name:
        raise SystemExit(f"Muon hoc tiep '{args.name}' thi chi can chay lai voi so vong lon hon, khong can --from.")
    if args.fresh:
        for f in checkpoint_files(args.name):
            f.unlink()
    CKPT_DIR.mkdir(parents=True, exist_ok=True)
    checkpoint = last_checkpoint(args.name)
    resume = checkpoint.is_file()
    if resume:
        source = source_of(args.name)
        if args.source not in (None, source):
            log(f"CANH BAO: '{args.name}' da huan luyen tu '{source}' - bo qua --from {args.source}. "
                "Muon bat dau lai tu model khac thi them --fresh (hoac dat ten moi).")
        start = checkpoint
    else:
        source = args.source or BASE_LANG
        start = source_start(source)
        (CKPT_DIR / f"{args.name}.from").write_text(source + "\n", encoding="utf-8")
    cmd = [
        str(tool("lstmtraining")),
        "--traineddata", rel(TESSDATA / f"{BASE_LANG}.traineddata"),
        "--continue_from", rel(start),
        "--model_output", rel(CKPT_DIR / args.name),
        "--train_listfile", rel(LIST_TRAIN),
        "--eval_listfile", rel(LIST_EVAL),
        "--learning_rate", str(args.lr),
        "--max_iterations", str(args.iterations),
        # -1 = in chi tiết từng vòng. Không cần nội dung đó (bị lọc bỏ bên dưới), nhưng khi chạy nền lstmtraining
        # giữ đầu ra trong bộ đệm: in ít thì dòng tiến độ chỉ ra lúc kết thúc, in nhiều thì bộ đệm đầy và đẩy ra đều.
        "--debug_interval", "-1",
    ]
    if resume:
        log(f"Hoc tiep '{args.name}' tu lan luu gan nhat (model nay bat dau tu '{source}')")
    elif source == BASE_LANG:
        log("Bat dau tu model goc vie (tessdata_best)")
    else:
        log(f"Bat dau model moi '{args.name}' tu model da huan luyen '{source}' ({rel(start)})")
    log(f"Muc tieu: {args.iterations} vong lap, toc do hoc {args.lr}. Nhat ky: {TRAIN_LOG}")
    t0 = time.time()
    with open(TRAIN_LOG, "a", encoding="utf-8") as logf:
        logf.write(f"\n=== {time.strftime('%Y-%m-%d %H:%M:%S')}  {' '.join(cmd[1:])}\n")
        proc = subprocess.Popen(cmd, cwd=str(FT_DIR), stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        logf.flush()
        for raw in proc.stdout:
            line = raw.decode("utf-8", "replace").rstrip()
            if line.startswith(("Iteration ", "File ", "Mean rms", "ALIGNED TRUTH", "BEST OCR TEXT", "GROUND")) or not line:
                continue   # chi tiết từng vòng (xem --debug_interval ở trên)
            logf.write(line + "\n")
            logf.flush()
            if line.startswith(("At iteration", "Finished", "Loaded", "Continuing")) or "rror" in line:
                log(" ", line)
        code = proc.wait()
    log(f"lstmtraining ket thuc (ma {code}) sau {time.time() - t0:.0f} giay.")
    if code != 0 or not checkpoint.is_file():
        raise SystemExit(f"Huan luyen khong thanh cong - xem {TRAIN_LOG}")
    log("Tiep theo:  ft.py eval   (so voi model goc)   va   ft.py export")


def export_model(name: str, dest: Path) -> None:
    checkpoint = last_checkpoint(name)
    if not checkpoint.is_file():
        raise SystemExit(f"Chua co {checkpoint} - chay lenh train truoc.")
    dest.parent.mkdir(parents=True, exist_ok=True)
    proc = run("lstmtraining", ["--stop_training", "--continue_from", rel(checkpoint),
                                "--traineddata", rel(TESSDATA / f"{BASE_LANG}.traineddata"),
                                "--model_output", os.path.relpath(dest, FT_DIR)])
    if proc.returncode != 0 or not dest.is_file():
        raise SystemExit("Khong xuat duoc model:\n" + out_text(proc)[-600:])


def cmd_export(args) -> None:
    ensure_base()
    dest = BASE_TRAINEDDATA.with_name(f"{args.name}.traineddata")
    export_model(args.name, dest)
    log(f"Da xuat: {dest} ({dest.stat().st_size / 1048576:.1f} MB)")
    log(f"Dung thu:  tesseract anh.png stdout --tessdata-dir models\\tessdata_best -l {args.name}")


def dataset_of(lstmf: Path | str) -> str:
    """work/lstmf/<bộ dữ liệu>/... -> tên bộ dữ liệu."""
    parts = Path(lstmf).resolve().relative_to(LSTMF_DIR.resolve()).parts
    return parts[0] if len(parts) > 1 else "(goc)"


def levenshtein(a, b) -> int:
    if len(a) < len(b):
        a, b = b, a
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def recognize(lang: str, images: list[Path]) -> list[str]:
    """Cho Tesseract đọc các ảnh dòng (một lần nạp model cho cả loạt), trả về chữ của từng ảnh."""
    listfile = WORK / f"list.ocr.{lang}.{os.getpid()}.{id(images)}.txt"
    listfile.write_text("\n".join(rel(p) for p in images) + "\n", encoding="utf-8", newline="\n")
    try:
        proc = run("tesseract", [rel(listfile), "stdout", "--tessdata-dir", rel(TESSDATA), "-l", lang,
                                 "--oem", "1", "--psm", "13"])
    finally:
        listfile.unlink(missing_ok=True)
    pages = proc.stdout.decode("utf-8", "replace").replace("\r\n", "\n").split("\x0c")
    if len(pages) < len(images):   # không tách được theo trang: đọc từng ảnh một
        pages = []
        for img in images:
            one = run("tesseract", [rel(img), "stdout", "--tessdata-dir", rel(TESSDATA), "-l", lang,
                                    "--oem", "1", "--psm", "13"])
            pages.append(one.stdout.decode("utf-8", "replace"))
    return [clean_text(t) for t in pages[:len(images)]]


def image_of(lstmf_line: str) -> Path | None:
    """work/lstmf/<bộ>/<tên>.lstmf -> data/<bộ>/<tên>.<đuôi ảnh>"""
    p = Path(lstmf_line)
    folder = DATA_DIR.joinpath(*p.parts[2:-1])
    for ext in TRAIN_IMAGE_EXTS:
        img = folder / (p.stem + ext)
        if img.is_file():
            return img
    return None


def cmd_eval(args) -> None:
    """Đo bằng cách cho Tesseract đọc từng ảnh dòng của tập kiểm tra rồi so với đáp án.

    CER = tổng số ký tự phải sửa / tổng số ký tự đáp án (cách tính như benchmark). Không dùng lstmeval:
    con số của nó là trung bình trượt phụ thuộc thứ tự dòng, không tách được theo từng bộ dữ liệu.
    """
    ensure_base()
    need_lists()
    lines = [l for l in LIST_EVAL.read_text(encoding="utf-8").split("\n") if l.strip()]
    samples = []   # (bộ dữ liệu, ảnh, đáp án)
    for line in lines:
        img = image_of(line)
        if img is not None:
            samples.append((dataset_of(FT_DIR / line), img,
                            clean_text(img.with_name(img.stem + ".gt.txt").read_text(encoding="utf-8"))))
    if not samples:
        raise SystemExit("Khong tim thay anh cua tap kiem tra - chay lai lenh lstmf.")
    models = [(f"goc ({BASE_LANG})", BASE_LANG)]
    temps: list[Path] = []   # file model tạm trong work\tessdata, xoá khi đo xong

    def stage(name: str, tag: str) -> str | None:
        """Đặt model `name` vào work\\tessdata để tesseract đọc được; trả về tên dùng với -l."""
        lang = f"{name}_{tag}"
        dest = TESSDATA / f"{lang}.traineddata"
        if last_checkpoint(name).is_file():
            export_model(name, dest)
        elif BASE_TRAINEDDATA.with_name(f"{name}.traineddata").is_file():
            shutil.copy2(BASE_TRAINEDDATA.with_name(f"{name}.traineddata"), dest)
        else:
            return None
        temps.append(dest)
        return lang

    source = source_of(args.name) if last_checkpoint(args.name).is_file() else BASE_LANG
    if args.compare and args.compare != BASE_LANG:
        source = args.compare
    if source != BASE_LANG:   # model học tiếp từ một model đã fine-tune: so thêm với model đó
        lang = stage(source, "src")
        if lang:
            models.append((f"nguon ({source})", lang))
        else:
            log(f"(khong tim thay model nguon '{source}' de so sanh)")
    if last_checkpoint(args.name).is_file():
        models.append((f"fine-tune ({args.name})", stage(args.name, "eval")))
    log(f"Do tren {len(samples)} dong kiem tra (khong dung de huan luyen): Tesseract doc tung anh dong roi so voi dap an.")
    log("CER = ti le ky tu sai, WER = ti le tu sai; cang thap cang tot.")
    batches = [(m, samples[i:i + 50]) for m in range(len(models)) for i in range(0, len(samples), 50)]
    try:
        with ThreadPoolExecutor(max_workers=max(1, (os.cpu_count() or 2) - 1)) as pool:
            outs = list(pool.map(lambda b: recognize(models[b[0]][1], [s[1] for s in b[1]]), batches))
    finally:
        for f in temps:
            f.unlink(missing_ok=True)
    # tổng lỗi theo (model, bộ dữ liệu): [lỗi ký tự, số ký tự, lỗi từ, số từ, số dòng]
    totals: dict[tuple[int, str], list[int]] = {}
    for (m, batch), texts in zip(batches, outs):
        for (group, _, truth), text in zip(batch, texts):
            for key in ((m, group), (m, "tat ca")):
                t = totals.setdefault(key, [0, 0, 0, 0, 0])
                t[0] += levenshtein(truth, text)
                t[1] += len(truth)
                t[2] += levenshtein(truth.split(), text.split())
                t[3] += len(truth.split())
                t[4] += 1
    groups = sorted({s[0] for s in samples})
    rows = ["tat ca"] + (groups if len(groups) > 1 else [])   # bộ lớn lấn át số chung nên tách từng bộ
    log(f"  {'Bo du lieu':22} {'So dong':>7}  " + "  ".join(f"{m:>26}" for m, _ in models))
    for name in rows:
        cells = []
        for m in range(len(models)):
            e, n, we, wn, _ = totals[(m, name)]
            cells.append(f"CER {100 * e / max(n, 1):6.2f}%  WER {100 * we / max(wn, 1):6.2f}%")
        log(f"  {name:22} {totals[(0, name)][4]:7}  " + "  ".join(f"{c:>26}" for c in cells))
    if not last_checkpoint(args.name).is_file():
        log(f"  (chua huan luyen '{args.name}' - chay lenh train)")


def main() -> None:
    if not sys.stdout.isatty():   # chuyển hướng ra file/ống dẫn: tránh lỗi in ký tự lạ (vd chữ Thổ Nhĩ Kỳ)
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Fine-tune Tesseract tieng Viet (tessdata_best) bang CPU")
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("check", help="kiem tra cong cu, tach model goc").set_defaults(func=cmd_check)

    p = sub.add_parser("synth", help="sinh anh dong chu tu phong chu")
    p.add_argument("--count", type=int, default=2000, help="so dong can sinh")
    p.add_argument("--name", default="synth", help="ten bo du lieu (thu muc trong finetune\\data)")
    p.add_argument("--fonts", nargs="+", help="chi dung cac phong nay: " + ", ".join(FONTS))
    p.add_argument("--upper", type=float, default=0.15, help="ti le dong viet CHU IN HOA (0-1)")
    p.add_argument("--text", help="file van ban rieng (moi dong mot cau); mac dinh dung van ban cua Tesseract")
    p.add_argument("--clean", action="store_true", help="anh sach, khong lam mo / nhieu / lech")
    p.add_argument("--seed", type=int, default=1)
    p.set_defaults(func=cmd_synth)

    p = sub.add_parser("cut", help="cat tai lieu that (anh/PDF) thanh tung dong")
    p.add_argument("files", nargs="+")
    p.add_argument("--name", default="real", help="ten bo du lieu (thu muc trong finetune\\data)")
    p.add_argument("--psm", type=int, default=3, help="che do bo cuc cua Tesseract khi tim dong")
    p.set_defaults(func=cmd_cut)

    p = sub.add_parser(
        "import",
        help="nhap dataset co san (thu muc cap anh + .txt, hoac file nhan .tsv/.csv/.jsonl)",
        description="Nguon la THU MUC chua anh + file chu cung ten (anh.png + anh.gt.txt hoac anh.txt), "
                    "hoac FILE NHAN: .tsv/.txt (duong_dan_anh<TAB>chu), .csv (cot image + text), "
                    ".jsonl/.json (khoa image + text). Moi anh phai la MOT dong chu.",
    )
    p.add_argument("source", help="thu muc dataset hoac file nhan")
    p.add_argument("--name", default="real", help="ten bo du lieu (thu muc trong finetune\\data)")
    p.add_argument("--root", help="thu muc goc cua duong dan anh trong file nhan (mac dinh: thu muc chua file nhan)")
    p.add_argument("--append", action="store_true", help="them vao bo du lieu da co")
    p.set_defaults(func=cmd_import)

    p = sub.add_parser("review", help="cho model doc lai bo du lieu de tim dap an nghi sai")
    p.add_argument("--name", required=True, help="ten bo du lieu (thu muc trong finetune\\data)")
    p.add_argument("--model", help="model doc thu (mac dinh: vie_ft neu co, khong thi vie)")
    p.set_defaults(func=cmd_review)

    p = sub.add_parser("lstmf", help="chuyen anh + dap an thanh du lieu huan luyen")
    p.add_argument("--data", nargs="+", help="chi dung cac bo du lieu nay (mac dinh: tat ca trong finetune\\data)")
    p.add_argument("--eval-ratio", type=float, default=0.1, help="phan de rieng de kiem tra")
    p.add_argument("--force", action="store_true", help="tao lai tat ca .lstmf")
    p.add_argument("--seed", type=int, default=1)
    p.set_defaults(func=cmd_lstmf)

    p = sub.add_parser("train", help="huan luyen (chay lai se tiep tuc tu lan truoc)")
    p.add_argument("--iterations", type=int, default=1000, help="tong so vong lap muon dat toi")
    p.add_argument("--lr", type=float, default=0.0001, help="toc do hoc")
    p.add_argument("--name", default="vie_ft")
    p.add_argument("--from", dest="source", default=None,
                   help="model moi bat dau hoc tu model nay (vd vie_ft); mac dinh: model goc vie")
    p.add_argument("--fresh", action="store_true", help="xoa ket qua cu cua --name, bat dau lai")
    p.set_defaults(func=cmd_train)

    p = sub.add_parser("eval", help="so model goc voi model fine-tune tren tap kiem tra")
    p.add_argument("--name", default="vie_ft")
    p.add_argument("--compare", help="so them voi model nay (mac dinh: model ma --name bat dau hoc tu do, neu khong phai vie)")
    p.set_defaults(func=cmd_eval)

    p = sub.add_parser("export", help="xuat model ra models\\tessdata_best\\<ten>.traineddata")
    p.add_argument("--name", default="vie_ft")
    p.set_defaults(func=cmd_export)

    args = ap.parse_args()
    name = getattr(args, "name", None)
    if name is not None:
        if not NAME_RE.fullmatch(name):
            raise SystemExit(f"Ten '{name}' khong hop le: chi dung chu khong dau, so, '_' va '-' (toi da 40 ky tu).")
        if args.cmd in ("train", "eval", "export") and name == BASE_LANG:
            raise SystemExit(f"Khong dat ten model la '{BASE_LANG}' - se ghi de model goc. Dung ten khac, vd vie_ft.")
    for other in (getattr(args, "source", None) if args.cmd == "train" else None, getattr(args, "compare", None),
                  getattr(args, "model", None)):
        if other is not None and not NAME_RE.fullmatch(other):
            raise SystemExit(f"Ten model '{other}' khong hop le.")
    args.func(args)


if __name__ == "__main__":
    main()
