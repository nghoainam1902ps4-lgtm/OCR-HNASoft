"""Đo đọc SỐ VĂN BẢN và NGÀY KÝ viết tay trên trang 1 của 8 PDF thật (finetune/pdf), chạy như app.
Dùng: hw_fields_eval.py model1 model2 ..."""
import re, sys
from pathlib import Path
import pymupdf
from PIL import Image
ROOT = Path(r"E:\ProjectWeb\OCR VINTERN"); sys.path.insert(0, str(ROOT))
import tesseract_engine as te  # noqa: E402

TRUTH = {"1589": ("1589", "31/12/2024"), "1782": ("1782", "14/9/2020"), "1866": ("1866", "30/6/2026"),
         "2209": ("2209", "18/10/2019"), "2236": ("2236", "31/7/2024"), "333": ("333", "08/3/2018"),
         "456": ("456", "25/6/2026"), "641": ("641", "24/3/2026")}

def scan_dpi(pg):
    area = abs(pg.rect.width * pg.rect.height) or 1.0
    for info in pg.get_image_info():
        x0, y0, x1, y1 = info["bbox"]; w = x1 - x0
        if w <= 0 or (w * (y1 - y0)) / area < 0.8: continue
        nat = round(info["width"] / (w / 72.0))
        return nat, int(min(max(nat * 2 if nat < 120 else nat, 100), 400))
    return 0, 300

def norm_num(s): return re.sub(r"\s+", "", s)
def extract(text):
    so = re.search(r"S[ốôo6]\s*:\s*([^\n/]{0,14}?)\s*/\s*[A-ZĐ]", text)
    nd = re.search(r",\s*ngày\s*([^\n]{0,8}?)\s*tháng\s*([^\n]{0,8}?)\s*n[ăaằ]m\s*(\S{0,6})", text)
    return (norm_num(so.group(1)) if so else "?",
            f"{norm_num(nd.group(1))}/{norm_num(nd.group(2))}/{nd.group(3).strip('.,;')}" if nd else "?")

pages = {}
for f in sorted((ROOT / "finetune" / "pdf_goc8").glob("*.pdf")):
    key = re.match(r"\d+", f.name).group(0)
    with pymupdf.open(str(f)) as doc:
        pg = doc[0]; nat, dpi = scan_dpi(pg)
        pix = pg.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    if nat >= 200: img = te.clean_scan(img)
    pages[key] = (img, dpi)
for mdl in sys.argv[1:]:
    ok = 0; rows = []
    for key, (img, dpi) in pages.items():
        txt = te.ocr(img, psm=3, dpi=dpi, join_lines=False, lang=mdl)
        so, nd = extract(txt); ts, tn = TRUTH[key]
        a, b = so == ts, nd == tn
        ok += a + b
        rows.append(f"  {key:5s} so {so:10s}{'OK' if a else 'SAI'}   ngay {nd:14s}{'OK' if b else 'SAI'}")
    print(f"{mdl}: dung {ok}/16"); print("\n".join(rows), flush=True)
