"""Đánh giá OCR CẢ TRANG trên PDF scan thật (finetune/pdf), chỉ các trang test/val (không model nào học).

Cách làm giống app: render trang ở đúng dpi gốc của ảnh scan, tesseract --psm 3.
Chấm điểm: mỗi dòng nhãn (đã làm sạch, lấy từ finetune/data/*) được dóng vào đoạn khớp nhất trong chữ OCR
của cả trang (semi-global Levenshtein) -> CER = tổng lỗi / tổng ký tự nhãn. Vùng không có nhãn (chữ ký,
dấu) không bị tính, nên các model được so công bằng với nhau.
Dùng: page_eval.py model1 model2 ...   (tên .traineddata trong models/tessdata_best)
"""
import glob
import json
import re
import sys
import unicodedata
from collections import defaultdict
from pathlib import Path

import numpy as np
import pymupdf
from PIL import Image

ROOT = Path(r"E:\ProjectWeb\OCR VINTERN")
sys.path.insert(0, str(ROOT))
import tesseract_engine as te  # noqa: E402

OUT = Path(__file__).parent / "page_eval"
OUT.mkdir(exist_ok=True)
MANIFESTS = ["agribank-4083-20261116", "agribank-333-559", "agribank-1866-2164", "agribank-1589-928",
             "agribank-1782-200", "agribank-2209-1541"]


def norm(s):
    s = unicodedata.normalize("NFC", s)
    s = s.replace("“", '"').replace("”", '"').replace("‘", "'").replace("’", "'").replace("–", "-")
    return re.sub(r"\s+", " ", s).strip()


# nhãn đã làm sạch: id gốc -> chữ
labels = {}
for f in glob.glob(str(ROOT / "finetune" / "data" / "agribank*" / "*.gt.txt")):
    stem = Path(f).name[:-7]
    oid = stem.split("_", 1)[1]
    labels[oid] = Path(f).read_text(encoding="utf-8").strip()

pages = defaultdict(list)  # (pdf, page) -> [(y, text)]
for m in MANIFESTS:
    for x in json.loads((ROOT / "finetune" / "DATASET" / m / "manifest.json").read_text(encoding="utf-8")):
        if x["split"] not in ("test", "val") or x["id"] not in labels:
            continue
        pages[(x["source_pdf"], x["page"])].append((x["bbox"][1], labels[x["id"]]))
pages = dict(sorted(pages.items()))
print(len(pages), "trang kiem tra,", sum(len(v) for v in pages.values()), "dong nhan")


def dpi_of(pg):
    area = abs(pg.rect.width * pg.rect.height) or 1.0
    for info in pg.get_image_info():
        x0, y0, x1, y1 = info["bbox"]
        w = x1 - x0
        if w <= 0 or (w * (y1 - y0)) / area < 0.8:
            continue
        nat = round(info["width"] / (w / 72.0))
        if nat < 120:
            nat *= 2
        return int(min(max(nat, 100), 400))
    return 300


def semiglobal(p, t):
    """Số sửa ít nhất để biến p thành MỘT ĐOẠN BẤT KỲ của t."""
    tb = np.frombuffer(t.encode("utf-32-le"), dtype=np.uint32)
    n = len(tb)
    prev = np.zeros(n + 1, dtype=np.int32)
    idx = np.arange(n + 1, dtype=np.int32)
    for i, ch in enumerate(p, 1):
        cost = (tb != ord(ch)).astype(np.int32)
        T = np.empty(n + 1, dtype=np.int32)
        T[0] = i
        T[1:] = np.minimum(prev[1:] + 1, prev[:-1] + cost)
        prev = np.minimum.accumulate(T - idx) + idx
    return int(prev.min())


if __name__ == "__main__":
    models = sys.argv[1:]
    render = {}
    for (pdf, pno) in pages:
        with pymupdf.open(str(ROOT / "finetune" / pdf.replace("pdf/", "pdf_goc8/", 1))) as doc:
            pg = doc[pno - 1]
            dpi = dpi_of(pg)
            pix = pg.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
            render[(pdf, pno)] = (Image.frombytes("RGB", (pix.width, pix.height), pix.samples), dpi)
    
    res = {}
    for mdl in models:
        per = {}
        for (pdf, pno), lines in pages.items():
            img, dpi = render[(pdf, pno)]
            txt = te.ocr(img, psm=3, dpi=dpi, join_lines=False, lang=mdl)
            (OUT / f"{mdl}__{Path(pdf).stem}_p{pno:03d}.txt").write_text(txt, encoding="utf-8")
            flat = norm(txt)
            errs = chars = 0
            detail = []
            for _, g in sorted(lines):
                g = norm(g)
                e = semiglobal(g, flat)
                errs += e; chars += len(g)
                detail.append((e, g))
            per[f"{pdf}#{pno}"] = (errs, chars, detail)
        res[mdl] = per
        E = sum(v[0] for v in per.values()); C = sum(v[1] for v in per.values())
        print(f"{mdl:22s} CER {100 * E / C:.2f}%  ({E}/{C})", flush=True)
    
    (OUT / "result.json").write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
    # theo văn bản
    docs = sorted({k.split("#")[0] for k in next(iter(res.values()))})
    print("\nCER theo van ban (trang kiem tra):")
    print(f"{'van ban':40s}" + "".join(f"{m[:14]:>15s}" for m in models))
    for d in docs:
        row = f"{d[:40]:40s}"
        for m in models:
            E = sum(v[0] for k, v in res[m].items() if k.split("#")[0] == d)
            C = sum(v[1] for k, v in res[m].items() if k.split("#")[0] == d)
            row += f"{100 * E / C:14.2f}%"
        print(row)
