"""OCR bằng Tesseract 5 với dữ liệu tiếng Việt tessdata_best (gọi tesseract.exe)."""
from __future__ import annotations

import collections
import difflib
import io
import os
import re
import shutil
import subprocess
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

from PIL import Image

import bang_bieu

BASE_DIR = Path(__file__).parent
TESSDATA_DIR = BASE_DIR / "models" / "tessdata_best"
LANG = "vie"
TESSDATA_URL = "https://github.com/tesseract-ocr/tessdata_best/raw/main/vie.traineddata"

# Chế độ phân tích bố cục trang (--psm) đưa ra giao diện
PSM_MODES = {3: "Tự động", 4: "Một cột", 6: "Một khối văn bản", 11: "Chữ rải rác"}


def find_tesseract() -> Optional[Path]:
    candidates = [
        os.environ.get("TESSERACT_EXE"),
        BASE_DIR / "tools" / "tesseract" / "tesseract.exe",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Tesseract-OCR" / "tesseract.exe",
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Tesseract-OCR" / "tesseract.exe",
        shutil.which("tesseract"),
    ]
    for c in candidates:
        if c and Path(c).is_file():
            return Path(c)
    return None


AGRI_LANG = "vie_agri"   # fine-tune cho văn bản Agribank – mặc định khi có
# Bản học thêm cho bản quét THÔ (dưới 200 dpi, nhất là đen trắng 1 bit): app tự dùng thay cho model bên trái
# khi trang quét dưới LOWRES_DPI. Trên trang quét nét nó kém hơn (hay bỏ mất dấu thanh) nên không dùng ở đó.
LOWRES_MODELS = {AGRI_LANG: "vie_agri150"}
LOWRES_DPI = 200
LANG_LABELS = {LANG: "bản gốc (tessdata_best)", AGRI_LANG: "Văn bản Agribank",
               "vie_agri150": "Agribank, bản quét thô dưới 200 dpi"}


def model_for(lang: str, scan_dpi: float) -> str:
    """Model dùng cho một trang: bản cho quét thô nếu trang quét dưới LOWRES_DPI và có sẵn file."""
    low = LOWRES_MODELS.get(lang)
    if low and 0 < scan_dpi < LOWRES_DPI and (TESSDATA_DIR / f"{low}.traineddata").is_file():
        return low
    return lang


def lang_label(lang: str) -> str:
    return LANG_LABELS.get(lang, "đã fine-tune")


def list_langs() -> list[str]:
    """Các model có trong models/tessdata_best: vie_agri, vie trước, rồi các bản fine-tune khác."""
    if not TESSDATA_DIR.is_dir():
        return []
    names = sorted(p.stem for p in TESSDATA_DIR.glob("*.traineddata") if not p.stem.startswith("kiemtra_"))
    order = [AGRI_LANG, LANG]
    return sorted(names, key=lambda n: (order.index(n) if n in order else len(order), n))


def default_lang() -> str:
    return AGRI_LANG if (TESSDATA_DIR / f"{AGRI_LANG}.traineddata").is_file() else LANG


def lang_updated(lang: str) -> Optional[float]:
    """Thời điểm (mtime) của file .traineddata – với vie_agri là lúc xuất bản fine-tune đang dùng."""
    path = TESSDATA_DIR / f"{lang}.traineddata"
    return path.stat().st_mtime if path.is_file() else None


def replace_lang(lang: str, data: bytes, source_mtime: Optional[float] = None) -> Path:
    """Thay models/tessdata_best/<lang>.traineddata bằng file mới sau khi chạy thử được với Tesseract.
    Bản cũ giữ lại thành <lang>.traineddata.bak (không hiện trong danh sách model)."""
    import time
    import uuid

    if len(data) < 1_000_000:
        raise ValueError("File quá nhỏ, không phải dữ liệu huấn luyện Tesseract (.traineddata ~12 MB).")
    TESSDATA_DIR.mkdir(parents=True, exist_ok=True)
    test_name = f"kiemtra_{uuid.uuid4().hex[:8]}"
    test_path = TESSDATA_DIR / f"{test_name}.traineddata"
    test_path.write_bytes(data)
    try:
        probe = Image.new("RGB", (400, 60), "white")
        from PIL import ImageDraw

        ImageDraw.Draw(probe).text((10, 20), "Agribank 2026", fill="black")
        try:
            ocr(probe, psm=7, lang=test_name)
        except RuntimeError as exc:
            raise ValueError("Tesseract không đọc được file này – không phải file .traineddata hợp lệ "
                             "(hoặc file bị hỏng khi chép).") from exc
        dest = TESSDATA_DIR / f"{lang}.traineddata"
        if dest.is_file():
            shutil.copy2(dest, dest.with_name(dest.name + ".bak"))
        for attempt in range(5):  # tác vụ OCR đang dùng file thì Windows chưa cho thay – chờ chút
            try:
                os.replace(test_path, dest)
                break
            except PermissionError:
                if attempt == 4:
                    raise ValueError("File đang được dùng (có tác vụ OCR đang chạy). Đợi xong rồi thử lại.")
                time.sleep(1)
        if source_mtime:
            os.utime(dest, (time.time(), source_mtime))
        return dest
    finally:
        test_path.unlink(missing_ok=True)


def availability() -> tuple[bool, str]:
    """(dùng được hay không, lý do nếu không)."""
    if find_tesseract() is None:
        return False, "Bản cài này không kèm Tesseract. Chạy lại file cài đặt và chọn thêm Tesseract (hoặc xem README.md)."
    if not (TESSDATA_DIR / f"{LANG}.traineddata").is_file():
        return False, (
            f"Chưa tải dữ liệu tiếng Việt ({LANG}.traineddata, 12 MB). Chạy tai_model.bat trong thư mục app "
            "(hoặc mục «Tải model» trong Start menu)."
        )
    return True, ""


# Dòng mở đầu một mục mới (gạch đầu dòng, "1.", "a)", "II.", "Điều 3") thì không nối vào dòng trước
_LIST_START = re.compile(
    r"^\s*(?:[-–•]|[+*]\s|\d{1,3}[.)]\s|[a-zđ][.)]\s|[IVXLC]+[.)]\s|Điều\s+\d+\b"
    r"|[^\s:|]+(?:\s[^\s:|]+){0,4}:\s)",      # nhãn biểu mẫu: "Địa chỉ: ...", "Thời gian: ..."
    re.I,
)
_TABLE_ROW = re.compile(r"^\s*\d{1,3}\s+(\S)")  # hàng của bảng: "1 Máy in ..." (chữ sau số viết hoa)


# Dòng kết thúc bằng chữ cái dính liền gạch nối ("trans-"): từ bị ngắt giữa chừng. Gạch có dấu cách
# đứng trước ("kinh tế -") là gạch ngang của câu, không ghép.
_HYPHEN_BREAK = re.compile(r"[^\W\d_]-$")


def _starts_new_item(line: str) -> bool:
    if _LIST_START.match(line):
        return True
    m = _TABLE_ROW.match(line)
    return bool(m and m.group(1).isupper())


def reflow(text: str) -> str:
    """Nối các dòng bị ngắt do hết chiều ngang trang thành một đoạn.

    Tesseract tách đoạn bằng dòng trống. Trong một đoạn, chỉ nối dòng sau vào dòng trước
    khi dòng trước dài gần tới lề phải và chưa kết thúc câu (tức là bị ngắt dòng tự nhiên),
    để không gộp nhầm tiêu đề, danh sách hay phần chữ ký.
    """
    lengths = sorted(len(l.strip()) for l in text.split("\n") if l.strip() and not l.strip().startswith("|"))
    if not text.strip():
        return ""
    full_width = (lengths[int(len(lengths) * 0.9)] if len(lengths) >= 5 else lengths[-1]) if lengths else 0
    threshold = max(full_width * 0.75, 30)
    out: list[str] = []
    for block in re.split(r"\n[ \t]*\n", text):
        lines = [l.strip() for l in block.split("\n") if l.strip()]
        if not lines:
            continue
        cur = prev = lines[0]
        for line in lines[1:]:
            # Dòng trước đã kết thúc câu (. : ; ! ?) thì coi như hết ý, không nối; hàng bảng ("| … |") không nối
            wrapped = len(prev) >= threshold and prev[-1] not in ".:;!?" \
                and not prev.startswith("|") and not line.startswith("|")
            if wrapped and not _starts_new_item(line):
                if _HYPHEN_BREAK.search(cur) and line[:1].islower():
                    cur = cur[:-1] + line    # từ bị ngắt bằng gạch nối ("trans-" + "action")
                else:
                    cur += " " + line
            else:
                out.append(cur)
                cur = line
            prev = line
        out.append(cur)
        out.append("")
    return "\n".join(out).strip()


SCAN_WHITE_LEVEL = 185   # mức xám từ đây trở lên coi là nền (dấu chìm, chữ thấm mặt sau)


def clean_scan(image: Image.Image, white_level: int = SCAN_WHITE_LEVEL) -> Image.Image:
    """Làm sạch trang scan ĐỦ NÉT (>= 200 dpi) trước khi đưa vào Tesseract.

    Văn bản scan thường có dấu chìm chéo màu xám ("Vanthu..._15/03/2026"), chữ mặt sau thấm qua và
    con dấu đỏ đè lên chữ. Nét chữ in đen đậm hơn hẳn các thứ đó, nên kéo giãn mức xám
    (xám >= white_level thành trắng) xoá được chúng mà vẫn giữ nét chữ. Pixel ĐỎ rõ (con dấu) bị đưa
    về trắng; mực xanh/đen GIỮ NGUYÊN vì số văn bản và ngày ký thường viết tay bằng bút bi xanh.
    KHÔNG dùng cho scan thô (~72-150 dpi): ở đó nét chữ và dấu thanh chỉ là vài pixel xám,
    kéo giãn sẽ xoá luôn dấu.

    Chỉ dùng Pillow (không dùng numpy): bản cài đặt không kèm numpy, numpy chỉ có khi tải Vintern.
    """
    from PIL import ImageMath

    r, g, b = (c.convert("F") for c in image.convert("RGB").split())
    out = ImageMath.lambda_eval(
        lambda m: m["min"](
            m["max"]((m["r"] + m["g"] + m["b"]) * (255.0 / (3 * white_level)),   # xám trung bình, kéo giãn
                     (m["r"] - m["max"](m["g"], m["b"]) > 60) * 255.0),           # pixel đỏ rõ -> trắng
            255.0),
        r=r, g=g, b=b,
    )
    return out.convert("L")


@dataclass
class OcrResult:
    text: str
    confidence: float      # độ tin cậy trung bình (0–100) của các từ có chữ cái; 0 nếu trang không có chữ
    line_height: float     # chiều cao dòng trung vị (điểm ảnh); 0 nếu không có dòng
    layout: Optional[dict] = None   # vị trí các dòng chữ (xem _layout_from_tsv)


def _tsv_words(rows: list[list[str]]) -> list[tuple]:
    """Các từ của bảng TSV: (trái, trên, phải, dưới, chữ, khoá dòng), theo thứ tự Tesseract đọc."""
    return [(int(c[6]), int(c[7]), int(c[6]) + int(c[8]), int(c[7]) + int(c[9]), c[11].strip(), tuple(c[1:5]))
            for c in rows if c[0] == "5" and c[11].strip()]


def _text_from_tsv(rows: list[list[str]], owner: Optional[dict] = None, tables_md: Optional[list] = None) -> str:
    """Dựng lại văn bản từ bảng TSV đúng như đầu ra chữ của Tesseract (đã so trên 29 trang: giống hệt):
    từ cách nhau một dấu cách, hết dòng xuống dòng, hết đoạn thêm một dòng trống.
    owner / tables_md (bang_bieu.page_text_parts): từ thuộc bảng kẻ khung không ghi ra; bảng (các dòng markdown)
    ghi thành một đoạn riêng ở chỗ từ đầu tiên của nó."""
    out: list[str] = []
    prev = None
    wi = -1
    done: set = set()
    for c in rows:
        if c[0] != "5" or not c[11].strip():
            continue
        wi += 1
        if owner and wi in owner:
            ti = owner[wi]
            if ti not in done:
                done.add(ti)
                if out:
                    out.append("\n\n")
                out.append("\n".join(tables_md[ti]))
                prev = ("bang",)
            continue
        line = (c[1], c[2], c[3], c[4])
        if prev is not None:
            out.append(" " if line == prev else "\n" if line[:3] == prev[:3] else "\n\n")
        out.append(c[11].strip())
        prev = line
    return "".join(out)


def _layout_from_tsv(rows: list[list[str]], size: tuple[int, int]) -> dict:
    """Vị trí các dòng chữ trên trang (điểm ảnh của ảnh đã đưa vào Tesseract), theo thứ tự Tesseract đọc:
    {"width", "height", "lines": [{"top", "bottom", "words": [[trái, phải, chữ], ...]}]}.
    Dùng để tách khối tiêu đề / khối chữ ký hai cột khi xuất Word theo thể thức (nd30_docx.py)."""
    lines: dict[tuple, dict] = {}
    for c in rows:
        key = tuple(c[1:5])
        if c[0] == "4":
            top, h = int(c[7]), int(c[9])
            lines.setdefault(key, {"words": []}).update(top=top, bottom=top + h)
        elif c[0] == "5" and c[11].strip():
            left, w = int(c[6]), int(c[8])
            lines.setdefault(key, {"words": []})["words"].append([left, left + w, c[11].strip()])
    out = [v for v in lines.values() if v["words"] and "top" in v]
    return {"width": size[0], "height": size[1], "lines": out}


def ocr_result(
    image: Image.Image, psm: int = 3, dpi: Optional[int] = None, join_lines: bool = True, lang: str = LANG,
    tables: Optional[list] = None,
) -> OcrResult:
    """Như ``ocr`` nhưng trả thêm độ tin cậy của trang (Tesseract chỉ chạy một lần, xuất dạng TSV).
    tables: bảng kẻ khung (bang_bieu.detect, cùng toạ độ với image, đường kẻ đã xoá bằng bang_bieu.erase_lines):
    chữ trong bảng ghi thành bảng markdown thay vì dòng chữ."""
    rows = _run_tsv(image, psm, dpi, lang)
    if tables:
        owner, tables_md = bang_bieu.page_text_parts(
            tables, _tsv_words(rows), image, lambda strip: _tsv_words(_run_tsv(strip, 6, dpi, lang, min_conf=30)))
        text = _text_from_tsv(rows, owner, tables_md).strip()
    else:
        text = _text_from_tsv(rows).strip()
    confs = [float(c[10]) for c in rows if c[0] == "5" and re.search(r"[^\W\d_]", c[11])]
    heights = sorted(int(c[9]) for c in rows if c[0] == "4")
    return OcrResult(
        text=reflow(text) if join_lines else text,
        confidence=sum(confs) / len(confs) if confs else 0.0,
        line_height=float(heights[len(heights) // 2]) if heights else 0.0,
        layout=_layout_from_tsv(rows, image.size),
    )


def _run_tsv(image: Image.Image, psm: int, dpi: Optional[int], lang: str, min_conf: float = -1) -> list[list[str]]:
    """Chạy tesseract.exe một lần, trả các dòng TSV (từ có độ tin cậy dưới min_conf bị bỏ)."""
    exe = find_tesseract()
    ok, why = availability()
    if not ok or exe is None:
        raise RuntimeError(why)
    if not (TESSDATA_DIR / f"{lang}.traineddata").is_file():
        raise RuntimeError(f"Không có model {lang}.traineddata trong {TESSDATA_DIR}")
    # tesseract.exe không nhận được đường dẫn có dấu tiếng Việt qua tham số dòng lệnh (vd thư mục
    # người dùng "C:\Users\Nguyễn"). Vì vậy không truyền đường dẫn nào cả: ảnh gửi qua stdin,
    # còn thư mục dữ liệu ghi theo đường dẫn tương đối so với thư mục làm việc.
    buf = io.BytesIO()
    image.convert("RGB").save(buf, format="PNG")
    cmd = [
        str(exe), "stdin", "stdout",
        "--tessdata-dir", TESSDATA_DIR.name,
        "-l", lang,
        "--oem", "1",  # LSTM – tessdata_best chỉ có mô hình LSTM
        "--psm", str(int(psm)),
        "-c", "tessedit_create_tsv=1",
    ]
    if dpi:
        cmd += ["--dpi", str(int(dpi))]
    proc = subprocess.run(
        cmd,
        input=buf.getvalue(),
        capture_output=True,
        timeout=600,
        cwd=str(TESSDATA_DIR.parent),
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    if proc.returncode != 0:
        err = proc.stderr.decode("utf-8", "replace").strip()[-400:]
        raise RuntimeError(f"Tesseract lỗi (mã {proc.returncode}): {err}")
    raw = proc.stdout.decode("utf-8", "replace").replace("\r\n", "\n").replace("\r", "\n")  # Windows xuất CRLF
    rows = [c for c in (line.split("\t") for line in raw.split("\n")[1:]) if len(c) >= 12]
    if min_conf >= 0:
        rows = [c for c in rows if c[0] != "5" or float(c[10]) >= min_conf]
    return rows


def ocr(
    image: Image.Image, psm: int = 3, dpi: Optional[int] = None, join_lines: bool = True, lang: str = LANG
) -> str:
    return ocr_result(image, psm, dpi, join_lines, lang).text


# ----------------------------------------------------------------------------
# Đọc kỹ bản quét thô: đọc nhiều lần rồi bỏ phiếu từng từ
# ----------------------------------------------------------------------------
# Chế độ tự động: đọc kỹ khi độ tin cậy trung bình của lần đọc đầu dưới mức này. Chọn trên 14 ảnh benchmark và
# 8 trang PDF có đáp án, với cách chọn model ở model_for (README, mục «Đọc kỹ»): dưới mức này đọc kỹ có lợi,
# trên mức này lúc lợi lúc hại. Độ tin cậy tuỳ model – đổi model thì đo lại.
CAREFUL_CONFIDENCE = 92.0


def needs_careful(result: "OcrResult") -> bool:
    return 0 < result.confidence < CAREFUL_CONFIDENCE

_WORD = re.compile(r"\w+")


def remove_vertical_lines(image: Image.Image, dpi: int) -> Image.Image:
    """Xoá kẻ dọc của bảng và vệt dọc của máy quét: các đoạn đen liền dài từ nửa inch trở lên (dài hơn
    nét đứng của mọi cỡ chữ thường dùng). Kẻ dính vào chữ ở ô bên cạnh hay bị đọc thành "1", "|", "]"."""
    gray = image.convert("L")
    # Xoay để mỗi cột thành một hàng byte liền nhau, tìm đoạn đen bằng bytes.find cho nhanh (không cần numpy)
    turned = gray.transpose(Image.Transpose.TRANSPOSE)
    w, h = turned.size
    black = turned.point(lambda v: 1 if v < 128 else 0).tobytes()
    run = b"\x01" * max(int(dpi / 2), 30)
    for y in range(h):
        row = black[y * w:(y + 1) * w]
        x = row.find(run)
        while x >= 0:
            end = row.find(b"\x00", x)
            end = w if end < 0 else end
            turned.paste(255, (x, y, end, y + 1))
            x = row.find(run, end)
    return turned.transpose(Image.Transpose.TRANSPOSE)


def _aligned(words: list[str], other: list[str]):
    """Các cặp (vị trí, chữ bản kia đọc) ở những đoạn hai bản có cùng số từ."""
    matcher = difflib.SequenceMatcher(None, words, other, autojunk=False)
    for op, i1, i2, j1, j2 in matcher.get_opcodes():
        if op == "equal" or (op == "replace" and i2 - i1 == j2 - j1):
            for k in range(i2 - i1):
                yield i1 + k, other[j1 + k]


def _vote(text: str, others: list[str]) -> tuple[str, list[tuple[int, int, str]]]:
    """Sửa ``text`` theo đa số và trả về chỗ còn bất đồng: (đầu, cuối, cách đọc khác).

    Một từ bị thay khi ít nhất hai bản khác cùng đọc một chữ khác và không bản nào đọc giống ``text``
    nhiều hơn thế. Bố cục, dấu câu luôn lấy theo ``text``."""
    other_words = [_WORD.findall(o) for o in others]
    spans = list(_WORD.finditer(text))
    words = [m.group() for m in spans]
    votes = [collections.Counter() for _ in words]
    for o in other_words:
        for i, w in _aligned(words, o):
            votes[i][w] += 1
    parts, cur = [], 0
    for m, word, v in zip(spans, words, votes):
        if not v:
            continue
        best, n = v.most_common(1)[0]
        if best != word and n >= 2 and n > v[word]:
            parts += [text[cur:m.start()], best]
            cur = m.end()
    text = "".join(parts) + text[cur:]

    spans = list(_WORD.finditer(text))
    words = [m.group() for m in spans]
    differs = [collections.Counter() for _ in words]
    for o in other_words:
        for i, w in _aligned(words, o):
            if w != words[i]:
                differs[i][w] += 1
    doubts = [(m.start(), m.end(), d.most_common(1)[0][0])
              for m, word, d in zip(spans, words, differs)
              if d and len(word) > 1 and word.isalpha()]     # số và ký hiệu: hay lệch do chữ viết tay, con dấu
    return text, doubts


def ocr_careful(
    image: Image.Image, psm: int = 3, dpi: Optional[int] = None, join_lines: bool = True, lang: str = LANG,
    line_height: float = 0.0, tables: Optional[list] = None,
) -> tuple[str, list[tuple[int, int, str]], Optional[dict]]:
    """Đọc trang quét thô bốn lần (bản xoá kẻ dọc + ba bản làm mờ / phóng to) rồi bỏ phiếu từng từ.

    Ở 150 dpi đen trắng, dấu mũ chỉ còn vài điểm ảnh nên mô hình hay đọc thừa dấu (Trâm→Trầm, tôi→tối);
    mỗi cách xử lý ảnh sai ở chỗ khác nhau. Trả về (văn bản, chỗ các lần đọc không khớp nhau, vị trí các dòng chữ của lần đọc chính)."""
    from PIL import ImageFilter

    gray = image.convert("L")

    def scaled(img: Image.Image, factor: float) -> Image.Image:
        return img.resize((round(img.width * factor), round(img.height * factor)), Image.Resampling.BICUBIC)

    # Ảnh không rõ dpi: ước theo chiều cao dòng (chữ cỡ 12–13 cách dòng đơn ~ 1/5 inch)
    line_dpi = dpi or (line_height * 5 if line_height else 150)
    scale = (lambda f: round(dpi * f)) if dpi else (lambda f: None)
    # bảng kẻ khung (đường kẻ đã xoá khỏi ảnh): mọi lần đọc dựng cùng một khung bảng, toạ độ theo tỉ lệ phóng
    sc = lambda f: [t.scaled(f) for t in tables] if tables else None  # noqa: E731
    runs = [
        (remove_vertical_lines(gray, int(line_dpi)), dpi, tables),
        (gray.filter(ImageFilter.GaussianBlur(0.7)), dpi, tables),
        (scaled(gray, 1.5), scale(1.5), sc(1.5)),
        (scaled(gray.filter(ImageFilter.GaussianBlur(1)), 2), scale(2), sc(2)),
    ]
    with ThreadPoolExecutor(len(runs)) as pool:
        results = list(pool.map(lambda r: ocr_result(r[0], psm, r[1], join_lines, lang, r[2]), runs))
    texts = [unicodedata.normalize("NFC", r.text) for r in results]
    text, doubts = _vote(texts[0], texts[1:])
    return text, doubts, results[0].layout


def _ssl_context():
    """Kho chứng chỉ của Windows cộng bộ chứng chỉ gốc của certifi.

    Python chỉ đọc những chứng chỉ gốc đang có sẵn trong Windows. Máy mới cài và Windows Sandbox
    chỉ có vài chứng chỉ gốc (Windows tải thêm khi trình duyệt cần), nên chỉ dùng kho Windows thì
    tải từ GitHub báo CERTIFICATE_VERIFY_FAILED. Vẫn giữ kho Windows để mạng công ty có proxy
    kiểm tra HTTPS (chứng chỉ riêng cài trong Windows) vẫn tải được."""
    import ssl

    ctx = ssl.create_default_context()
    try:
        import certifi

        ctx.load_verify_locations(cafile=certifi.where())
    except (ImportError, OSError):
        pass
    return ctx


def download_tessdata() -> Path:
    """Tải vie.traineddata (tessdata_best) về models/tessdata_best nếu chưa có."""
    import urllib.request

    dest = TESSDATA_DIR / f"{LANG}.traineddata"
    if not dest.is_file():
        TESSDATA_DIR.mkdir(parents=True, exist_ok=True)
        tmp = dest.with_suffix(".part")
        opener = urllib.request.build_opener(urllib.request.HTTPSHandler(context=_ssl_context()))
        with opener.open(TESSDATA_URL, timeout=60) as resp, open(tmp, "wb") as f:
            shutil.copyfileobj(resp, f, 1 << 20)
        tmp.replace(dest)
    return dest
