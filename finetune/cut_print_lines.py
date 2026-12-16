"""Cắt dòng CHỮ IN từ PDF scan thật (mỗi văn bản lấy ngẫu nhiên vài trang thân văn bản) để làm dữ liệu huấn luyện.

  python cut_print_lines.py pdf/2026 --docs 300 --pages 1 --out data/in_that

Trang render giống app (dpi gốc của ảnh scan, ×2 nếu < 120 dpi; clean_scan nếu >= 200 dpi), Tesseract (psm 3,
vie_agri) tìm dòng. Bỏ dòng quá thấp/ngắn, ít chữ, nhiều mực màu (dấu đỏ, chữ ký xanh) hoặc độ tin cậy rất thấp.
Ghi ảnh dòng + `candidates.tsv` (id, pdf, trang, dpi gốc, độ tin cậy, chữ OCR, thuộc văn bản kiểm tra). CHƯA có nhãn:
nhãn do `label_print_lines.py` gán khi nhiều bộ đọc độc lập đồng ý.
Bỏ: bảng tỷ giá (Tygia*), văn bản trùng tên với 8 PDF đo (pdf_goc8), file đã có trong --skip.
"""
import argparse
import hashlib
import io
import os
import random
import re
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pymupdf
from PIL import Image, ImageChops

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
sys.path.insert(0, str(HERE))
import tesseract_engine as te  # noqa: E402
from build_hw_labels import doc_key, is_test  # noqa: E402
from cut_hw_fields import PDF_LOCK, safe, scan_dpi  # noqa: E402


def tsv(img: Image.Image, dpi: int, lang: str) -> list[dict]:
    buf = io.BytesIO()
    img.convert("RGB").save(buf, format="PNG")
    cmd = [str(te.find_tesseract()), "stdin", "stdout", "--tessdata-dir", te.TESSDATA_DIR.name, "-l", lang,
           "--oem", "1", "--psm", "3", "--dpi", str(dpi), "-c", "tessedit_create_tsv=1"]
    proc = subprocess.run(cmd, input=buf.getvalue(), capture_output=True, timeout=600,
                          env=dict(os.environ, OMP_THREAD_LIMIT="1"), cwd=str(te.TESSDATA_DIR.parent),
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    lines: dict = {}
    for row in proc.stdout.decode("utf-8", "replace").replace("\r", "").split("\n")[1:]:
        c = row.split("\t")
        if len(c) < 12:
            continue
        key = (c[2], c[3], c[4])
        if c[0] == "4":
            x, y, w, h = map(int, c[6:10])
            lines.setdefault(key, {"words": [], "conf": []})["box"] = (x, y, x + w, y + h)
        elif c[0] == "5" and c[11].strip():
            ln = lines.setdefault(key, {"words": [], "conf": []})
            ln["words"].append(c[11].strip())
            ln["conf"].append(float(c[10]))
    return [ln for ln in lines.values() if "box" in ln and ln["words"]]


def color_ratio(img: Image.Image) -> float:
    """Tỉ lệ điểm ảnh có màu rõ (dấu đỏ, mực xanh)."""
    r, g, b = img.convert("RGB").split()
    mx = ImageChops.lighter(ImageChops.lighter(r, g), b)
    mn = ImageChops.darker(ImageChops.darker(r, g), b)
    sat = ImageChops.subtract(mx, mn)
    n = sum(sat.point(lambda v: 255 if v > 60 else 0).histogram()[255:])
    return n / float(img.width * img.height)


def process(task):
    pdf, pno, out, sid, test = task
    try:
        with PDF_LOCK:
            with pymupdf.open(str(pdf)) as doc:
                pg = doc[pno]
                nat, dpi = scan_dpi(pg)
                pix = pg.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
                raw = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        if nat == 0:            # PDF chữ (không phải scan): bỏ
            return []
        img = te.clean_scan(raw).convert("RGB") if nat >= 200 else raw
        rows = []
        k = 0
        for ln in tsv(img, dpi, te.AGRI_LANG):
            x0, y0, x1, y1 = ln["box"]
            text = " ".join(ln["words"])
            if y1 - y0 < 12 or x1 - x0 < 60 or len(ln["words"]) < 3 or len(re.findall(r"[A-Za-zÀ-ỹĐđ]", text)) < 8:
                continue
            conf = sum(ln["conf"]) / len(ln["conf"])
            if conf < 60:
                continue
            pad = 6
            box = (max(0, x0 - pad), max(0, y0 - pad), min(img.width, x1 + pad), min(img.height, y1 + pad))
            if color_ratio(raw.crop(box)) > 0.004:
                continue
            k += 1
            name = f"{sid}_p{pno + 1:03d}_l{k:03d}"
            img.crop(box).save(out / f"{name}.png")
            rows.append((name, pdf.name, pno + 1, nat, f"{conf:.0f}", text, "test" if test else ""))
        return rows
    except Exception as e:  # noqa: BLE001
        print(f"  [loi] {pdf.name} trang {pno + 1}: {e}", flush=True)
        return []


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--out", default=str(HERE / "data" / "in_that"))
    ap.add_argument("--docs", type=int, default=300, help="số văn bản lấy mẫu")
    ap.add_argument("--pages", type=int, default=1, help="số trang thân văn bản mỗi văn bản")
    ap.add_argument("--seed", type=int, default=11)
    a = ap.parse_args()
    files = []
    for p in map(Path, a.paths):
        files += sorted(p.rglob("*.pdf")) if p.is_dir() else [p]
    eval_keys = {doc_key(p.name) for p in (HERE / "pdf_goc8").glob("*.pdf")}
    files = [f for f in files if not re.match(r"Tygia", f.name, re.I) and doc_key(f.name) not in eval_keys]
    seen_keys, uniq = set(), []
    for f in files:                       # bản sao cùng văn bản ('X_1.pdf', 'X (1).pdf') chỉ lấy một
        k = doc_key(f.name)
        if k not in seen_keys:
            seen_keys.add(k)
            uniq.append(f)
    r = random.Random(a.seed)
    r.shuffle(uniq)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    tasks = []
    for f in uniq:
        if len({t[0] for t in tasks}) >= a.docs:
            break
        try:
            with pymupdf.open(str(f)) as doc:
                n = len(doc)
        except Exception:
            continue
        body = list(range(1, n - 1)) if n >= 3 else list(range(n))     # tránh trang 1 (dấu, số viết tay) và trang ký
        sid = safe(f.stem) + "_" + hashlib.md5(str(f).encode()).hexdigest()[:4]
        test = is_test(doc_key(f.name))
        for pno in sorted(r.sample(body, min(a.pages, len(body)))):
            tasks.append((f, pno, out, sid, test))
    print(f"{len({t[0] for t in tasks})} van ban, {len(tasks)} trang. Dang cat dong chu in...", flush=True)
    results = []
    with ThreadPoolExecutor(max_workers=max(1, (os.cpu_count() or 2) - 1)) as pool:
        for i, rows in enumerate(pool.map(process, tasks), 1):
            results += rows
            if i % 50 == 0 or i == len(tasks):
                print(f"  {i}/{len(tasks)} trang, {len(results)} dong", flush=True)
    with open(out / "candidates.tsv", "w", encoding="utf-8", newline="") as fh:
        fh.write("id\tpdf\ttrang\tdpi_goc\tdo_tin_cay\tocr\tkiem_tra\n")
        for row in results:
            fh.write("\t".join(map(str, row)) + "\n")
    n_test = sum(1 for row in results if row[6])
    print(f"Xong: {len(results)} dong ({n_test} thuoc van ban kiem tra) -> {out}")


if __name__ == "__main__":
    main()
