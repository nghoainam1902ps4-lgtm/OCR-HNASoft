"""Cắt từ PDF scan THẬT các dòng có số/ngày VIẾT TAY để làm dữ liệu huấn luyện Tesseract.

  .venv\\Scripts\\python.exe finetune\\cut_hw_fields.py  <file.pdf | thư mục> ...  [--out finetune\\data\\hw_that]

Với mỗi trang (mặc định MỌI trang; --first N chỉ N trang đầu, --last M thêm M trang cuối) chạy Tesseract (psm 3, vie_agri) lấy từng dòng
có toạ độ, rồi giữ các dòng:
  so    "Số: ... /QĐ-..." ở nửa trên TRANG 1 (số văn bản; hay viết tay)
  ngay  dòng "ngày ... tháng ... năm ..." (mẫu có chỗ trống điền tay) HOẶC dòng có ngày tháng mà mực xanh / chữ số
        nhận dạng kém (dấu hiệu viết tay) — dòng ngày in sẵn trong thân văn bản bị bỏ.
Ảnh cắt từ trang đã làm sạch giống lúc app đọc (clean_scan nếu scan >= 200 dpi), nới 30% chiều cao lên/xuống để lọt
chữ viết tay lệch dòng. Chưa ghi nhãn: lưu `candidates.tsv` (đề xuất của OCR, độ tin cậy, tỉ lệ mực xanh, số suy
từ TÊN FILE) — nhãn thật (.gt.txt) chỉ ghi sau khi xem lại, để không học nhầm chữ OCR đọc sai.
"""
import argparse
import io
import os
import re
import subprocess
import sys
import threading
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pymupdf
from PIL import Image

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(ROOT))
import tesseract_engine as te  # noqa: E402

SO_RE = re.compile(r"^\W*S[ốôoóò6]\s*[:;.]", re.I)
TEMPLATE_RE = re.compile(r"ng[àáa]y\s*\S{0,9}\s*th[áa]ng\s*\S{0,9}\s*n[ăaằ]m", re.I)
DATE_RE = re.compile(r"ng[àáa]y\s*\S{0,9}\s*th[áa]ng|ng[àáa]y\s*\d{1,2}\s*[/.-]\s*\d{1,2}"
                     r"|\b\d{1,2}\s*/\s*\d{1,2}\s*/\s*\d{4}|th[áa]ng\s*\S{0,6}\s*n[ăaằ]m", re.I)
BLUE_MIN = 0.003      # tỉ lệ điểm ảnh mực xanh tối thiểu coi là viết tay
CONF_MAX = 78         # độ tin cậy trung bình của các từ có chữ số, thấp hơn thì nghi viết tay
PDF_LOCK = threading.Lock()


def scan_dpi(pg) -> tuple[int, int]:
    """-> (dpi gốc của ảnh scan, dpi render) giống app._tesseract_pdf_dpi; (0, 300) nếu PDF chữ."""
    area = abs(pg.rect.width * pg.rect.height) or 1.0
    for info in pg.get_image_info():
        x0, y0, x1, y1 = info["bbox"]
        w = x1 - x0
        if w <= 0 or (w * (y1 - y0)) / area < 0.8:
            continue
        nat = round(info["width"] / (w / 72.0))
        return nat, int(min(max(nat * 2 if nat < 120 else nat, 100), 400))
    return 0, 300


def tsv_lines(img: Image.Image, dpi: int, lang: str) -> list[dict]:
    exe = te.find_tesseract()
    buf = io.BytesIO()
    img.convert("RGB").save(buf, format="PNG")
    cmd = [str(exe), "stdin", "stdout", "--tessdata-dir", te.TESSDATA_DIR.name, "-l", lang, "--oem", "1",
           "--psm", "3", "--dpi", str(dpi), "-c", "tessedit_create_tsv=1"]
    env = dict(os.environ, OMP_THREAD_LIMIT="1")
    proc = subprocess.run(cmd, input=buf.getvalue(), capture_output=True, timeout=600, env=env,
                          cwd=str(te.TESSDATA_DIR.parent), creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    rows = proc.stdout.decode("utf-8", "replace").replace("\r", "").split("\n")
    lines: dict[tuple, dict] = {}
    for r in rows[1:]:
        c = r.split("\t")
        if len(c) < 12 or c[0] != "5" or not c[11].strip():
            continue
        key = (c[2], c[3], c[4])
        x, y, w, h, conf = int(c[6]), int(c[7]), int(c[8]), int(c[9]), float(c[10])
        ln = lines.setdefault(key, {"x0": x, "y0": y, "x1": x + w, "y1": y + h, "words": []})
        ln["x0"], ln["y0"] = min(ln["x0"], x), min(ln["y0"], y)
        ln["x1"], ln["y1"] = max(ln["x1"], x + w), max(ln["y1"], y + h)
        ln["words"].append((c[11], conf))
    for ln in lines.values():
        ln["text"] = " ".join(w for w, _ in ln["words"])
    return list(lines.values())


def blue_ratio(img: Image.Image) -> float:
    r, g, b = img.convert("RGB").split()
    from PIL import ImageChops
    diff = ImageChops.subtract(b, r, 1.0, -30)                       # b - r - 30
    n = sum(diff.point(lambda v: 255 if v > 0 else 0).histogram()[255:])
    return n / float(img.width * img.height)


def digit_conf(ln: dict) -> float:
    cs = [c for w, c in ln["words"] if any(ch.isdigit() for ch in w)]
    return sum(cs) / len(cs) if cs else 100.0


def safe(s: str) -> str:
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn").replace("đ", "d").replace("Đ", "D")
    return re.sub(r"[^0-9A-Za-z]+", "_", s).strip("_")[:28]


def name_number(pdf: Path) -> tuple[str, str]:
    """Số văn bản và hậu tố suy từ TÊN FILE: '2236-QyĐ-NHNo-KHCN.pdf' -> ('2236', 'QyĐ-NHNo-KHCN')."""
    base = re.sub(r"\(\d+\)", "", pdf.stem)
    stem = re.split(r"_|\s", base)[0] if re.match(r"\d+[-_ ]", base) else base
    m = re.match(r"(\d+)(?:[-/ ]+(.+))?$", stem)
    return (m.group(1), (m.group(2) or "")) if m else ("", "")


def process(task):
    try:
        return _process(task)
    except Exception as e:   # PDF hỏng / trang lỗi: bỏ qua, không dừng cả đợt
        print(f"  [loi] {task[0].name} trang {task[1] + 1}: {e}", flush=True)
        return []


def _process(task):
    pdf, pno, lang, out, sid = task
    with PDF_LOCK:
        with pymupdf.open(str(pdf)) as doc:
            pg = doc[pno]
            nat, dpi = scan_dpi(pg)
            pix = pg.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
            raw = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    img = te.clean_scan(raw).convert("RGB") if nat >= 200 else raw
    rows = []
    k = 0
    for ln in tsv_lines(img, dpi, lang):
        text = ln["text"]
        h = ln["y1"] - ln["y0"]
        if h < 10 or ln["x1"] - ln["x0"] < 40:
            continue
        kind = ""
        if pno == 0 and ln["y0"] < 0.45 * img.height and SO_RE.search(text):
            kind = "so"
        elif DATE_RE.search(text):
            kind = "ngay"
        if not kind:
            continue
        pad = int(0.3 * h)
        # nới phải thêm 2 lần chiều cao dòng: chữ số viết tay cuối dòng hay nằm ngoài khung dòng Tesseract tìm được
        box = (max(0, ln["x0"] - int(0.5 * h)), max(0, ln["y0"] - pad), min(img.width, ln["x1"] + 2 * h),
               min(img.height, ln["y1"] + pad))
        blue = blue_ratio(raw.crop(box))
        conf = digit_conf(ln)
        hw = blue >= BLUE_MIN or conf < CONF_MAX
        if kind == "ngay":
            # Giữ khi: mẫu "ngày … tháng … năm" mà chữ số nhận dạng kém / mực xanh (viết tay), hoặc dòng ngày
            # khác có mực xanh. Dòng đánh máy (độ tin cậy cao) và ngày in trong thân văn bản bị bỏ.
            if not (hw if TEMPLATE_RE.search(text) else blue >= BLUE_MIN):
                continue
        else:
            # số văn bản: giữ khi OCR đọc KHÁC số trong tên file (lỗi cần học) hoặc có dấu hiệu viết tay
            m = re.search(r"S[ốôoóò6]\s*[:;.]\s*([^\n/]{0,14}?)\s*/", text, re.I)
            ocr_num = re.sub(r"\s+", "", m.group(1)) if m else ""
            if ocr_num and ocr_num == name_number(pdf)[0] and not hw:
                continue
        k += 1
        name = f"{sid}_p{pno + 1:03d}_{kind}{k}"
        img.crop(box).save(out / f"{name}.png")
        rows.append((name, pdf.name, pno + 1, kind, nat, f"{conf:.0f}", f"{blue:.4f}", "hw" if hw else "", text))
    return rows


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--out", default=str(HERE / "data" / "hw_that"))
    ap.add_argument("--model", default=te.AGRI_LANG)
    ap.add_argument("--first", type=int, default=0, help="chỉ N trang đầu mỗi file (0 = mọi trang)")
    ap.add_argument("--last", type=int, default=0, help="thêm N trang cuối mỗi file (dùng cùng --first)")
    ap.add_argument("--skip", nargs="*", default=[], help="candidates.tsv của đợt trước: bỏ các PDF đã cắt")
    ap.add_argument("--exclude", default=r"^Tygia", help="bỏ file có tên khớp mẫu này (mặc định: bảng tỷ giá)")
    a = ap.parse_args()
    files = []
    for p in map(Path, a.paths):
        files += sorted(p.rglob("*.pdf")) if p.is_dir() else [p]
    done_names = set()
    for c in a.skip:
        for line in Path(c).read_text(encoding="utf-8").splitlines()[1:]:
            if line.strip():
                done_names.add(line.split("\t")[1])
    excl = re.compile(a.exclude, re.I) if a.exclude else None
    n0 = len(files)
    files = [f for f in files if f.name not in done_names and not (excl and excl.search(f.name))]
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    # Chạy dài: ghi dần từng trang xong vào candidates.partial.tsv + done.txt, chạy lại thì bỏ trang đã làm.
    partial, done_f = out / "candidates.partial.tsv", out / "done.txt"
    done = set(done_f.read_text(encoding="utf-8").splitlines()) if done_f.is_file() else set()
    tasks, seen = [], {}
    for f in files:
        sid = safe(f.stem)
        seen[sid] = seen.get(sid, 0) + 1
        if seen[sid] > 1:                       # cùng tên file ở hai thư mục tháng khác nhau
            sid = f"{sid}_m{safe(f.parent.name)}"
        try:
            with pymupdf.open(str(f)) as doc:
                n = len(doc)
        except Exception as e:
            print(f"  [loi mo file] {f}: {e}", flush=True)
            continue
        pages = range(n) if not a.first else sorted(set(range(min(a.first, n))) | set(range(max(0, n - a.last), n)))
        tasks += [(f, i, a.model, out, sid) for i in pages if f"{f}|{i}" not in done]
    print(f"{n0} file, bo {n0 - len(files)} (da cat / ty gia); {len(tasks)} trang can doc "
          f"({len(done)} trang da xong tu lan truoc). Dang tim dong so/ngay viet tay...", flush=True)
    t0 = time.time()
    with ThreadPoolExecutor(max_workers=max(1, (os.cpu_count() or 2) - 1)) as pool, \
            open(partial, "a", encoding="utf-8", newline="") as ph, open(done_f, "a", encoding="utf-8") as dh:
        n_rows = 0
        for i, (task, rows) in enumerate(zip(tasks, pool.map(process, tasks)), 1):
            for r in rows:
                ph.write("\t".join(map(str, r)) + "\n")
            n_rows += len(rows)
            dh.write(f"{task[0]}|{task[1]}\n")
            if i % 200 == 0 or i == len(tasks):
                ph.flush(); dh.flush()
                el = time.time() - t0
                print(f"  {i}/{len(tasks)} trang, {n_rows} dong moi, {el / 60:.0f} phut, "
                      f"con khoang {el / i * (len(tasks) - i) / 60:.0f} phut", flush=True)
    results = sorted(tuple(l.split("\t")) for l in partial.read_text(encoding="utf-8").splitlines() if l.strip())
    with open(out / "candidates.tsv", "w", encoding="utf-8", newline="") as fh:
        fh.write("id\tpdf\ttrang\tloai\tdpi_goc\tdo_tin_cay_so\tmuc_xanh\tnghi_viet_tay\tocr\tso_tu_ten_file\n")
        for r in results:
            num, suf = name_number(Path(r[1]))
            hint = f"Số: {num}/{suf}" if r[3] == "so" and num else ""
            fh.write("\t".join(map(str, r)) + "\t" + hint + "\n")
    so = sum(r[3] == "so" for r in results)
    print(f"Xong: {so} dong so, {len(results) - so} dong ngay -> {out} (candidates.tsv). Chua co nhan .gt.txt.")


if __name__ == "__main__":
    main()
