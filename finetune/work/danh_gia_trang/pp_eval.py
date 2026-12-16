"""Thử tiền xử lý ảnh trang trước Tesseract. pp_eval.py <model> <variant> ...
variant: base | nc | lvT (nc + mức xám: >=T thành trắng) | upN_<v> (phóng N lần khi scan thô <120dpi, rồi v)"""
import sys, json, os
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import numpy as np
from PIL import Image
ARGS = sys.argv[1:]
import page_eval as pe  # chạy phần đầu: nạp nhãn + pages (models rỗng)
mdl, variants = ARGS[0], ARGS[1:]
OUT = Path(__file__).parent / "pp_out"; OUT.mkdir(exist_ok=True)

raw = {}
SEL = os.environ.get('SEL', '')
pe.pages = {k: v for k, v in pe.pages.items() if SEL in k[0]}
for (pdf, pno) in pe.pages:
    with pe.pymupdf.open(str(pe.ROOT / "finetune" / pdf.replace("pdf/", "pdf_goc8/", 1))) as doc:
        pg = doc[pno - 1]
        dpi = pe.dpi_of(pg)
        pix = pg.get_pixmap(dpi=dpi, colorspace=pe.pymupdf.csRGB, alpha=False)
        raw[(pdf, pno)] = (np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width, 3), dpi)

def prep(a, dpi, v):
    up = 1
    if v.startswith("up"):
        n, v = v[2:].split("_", 1)
        if dpi < 200:
            up = int(n)
    if v.startswith('hi_'):
        v = v[3:] if dpi >= 200 else 'base'
    if v == "base":
        img = Image.fromarray(a)
    else:
        f = a.astype(np.int16)
        g = f.mean(2)
        if not v.startswith("gl"):
            g[(f.max(2) - f.min(2)) > 60] = 255          # bỏ pixel có màu (dấu đỏ, bút xanh)
        if v.startswith("lv") or v.startswith("gl"):
            T = int(v[2:])
            g = np.clip(g * 255.0 / T, 0, 255)
        img = Image.fromarray(g.astype(np.uint8))
    if up > 1:
        img = img.resize((img.width * up, img.height * up), Image.LANCZOS)
    return img, dpi * up

def run(key, v):
    (pdf, pno) = key
    a, dpi = raw[key]
    if v.startswith("r") and v[1:4].isdigit():
        R, v = int(v[1:4]), v[5:]
        if dpi < 200:
            with pe.pymupdf.open(str(pe.ROOT / "finetune" / pdf.replace("pdf/", "pdf_goc8/", 1))) as doc:
                pix = doc[pno - 1].get_pixmap(dpi=R, colorspace=pe.pymupdf.csRGB, alpha=False)
            a, dpi = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width, 3), R
    img, d2 = prep(a, dpi, v)
    txt = pe.te.ocr(img, psm=3, dpi=d2, join_lines=False, lang=mdl)
    (OUT / f"{mdl}__{v}__{Path(pdf).stem}_p{pno:03d}.txt").write_text(txt, encoding="utf-8")
    flat = pe.norm(txt)
    det = [(pe.semiglobal(pe.norm(g), flat), pe.norm(g)) for _, g in sorted(pe.pages[key])]
    return key, det

res = {}
for v in variants:
    with ThreadPoolExecutor(4) as ex:
        out = list(ex.map(lambda k: run(k, v), pe.pages))
    per = {f"{p}#{n}": (sum(e for e, _ in d), sum(len(g) for _, g in d), d) for (p, n), d in out}
    res[v] = per
    E = sum(x[0] for x in per.values()); C = sum(x[1] for x in per.values())
    row = f"{v:12s} ALL {100*E/C:.2f}% |"
    for doc in sorted({k.split('#')[0] for k in per}):
        e = sum(x[0] for k, x in per.items() if k.startswith(doc + '#')); c = sum(x[1] for k, x in per.items() if k.startswith(doc + '#'))
        row += f" {Path(doc).stem[:4]} {100*e/c:.2f}"
    print(row, flush=True)
(OUT / f"res_{mdl}_{'_'.join(variants)}.json").write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
