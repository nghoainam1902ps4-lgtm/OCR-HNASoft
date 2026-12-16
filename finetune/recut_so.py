"""Cắt LẠI các dòng "Số: .../..." chưa có nhãn, theo ô từng TỪ của Tesseract (chỉ đoạn chữ liền nhau đầu dòng), để
ảnh không dính dòng chữ bên dưới hay phần ngày bên phải. Chạy lại Tesseract chỉ cho các trang có dòng Số.

  python recut_so.py        ->  data/hw_that/<id>_s.png (+ .gt.txt khi nhãn khớp tên file)
"""
import io
import os
import re
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pymupdf
from PIL import Image

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent))
import tesseract_engine as te  # noqa: E402
from build_hw_labels import D, label_so, read_line, trim_v  # noqa: E402
from cut_hw_fields import PDF_LOCK, SO_RE, scan_dpi  # noqa: E402

PDF_DIR = HERE / "pdf"
_INDEX: dict = {}


def pdf_path(name: str) -> Path:
    """Tên file trong candidates.tsv -> đường dẫn (PDF có thể nằm trong thư mục con, vd pdf/2026/<tháng>/)."""
    if not _INDEX:
        for p in sorted(PDF_DIR.rglob("*.pdf")):
            _INDEX.setdefault(p.name, p)
    return _INDEX.get(name, PDF_DIR / name)


def tsv_words(img: Image.Image, dpi: int) -> list[dict]:
    exe = te.find_tesseract()
    buf = io.BytesIO()
    img.convert("RGB").save(buf, format="PNG")
    cmd = [str(exe), "stdin", "stdout", "--tessdata-dir", te.TESSDATA_DIR.name, "-l", te.AGRI_LANG, "--oem", "1",
           "--psm", "3", "--dpi", str(dpi), "-c", "tessedit_create_tsv=1"]
    proc = subprocess.run(cmd, input=buf.getvalue(), capture_output=True, timeout=600,
                          env=dict(os.environ, OMP_THREAD_LIMIT="1"), cwd=str(te.TESSDATA_DIR.parent),
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    out = []
    for r in proc.stdout.decode("utf-8", "replace").replace("\r", "").split("\n")[1:]:
        c = r.split("\t")
        if len(c) >= 12 and c[0] == "5" and c[11].strip():
            out.append({"key": (c[2], c[3], c[4]), "x": int(c[6]), "y": int(c[7]), "w": int(c[8]), "h": int(c[9]),
                        "text": c[11]})
    return out


def one(task):
    pdf, pno, ids = task
    with PDF_LOCK:
        with pymupdf.open(str(pdf_path(pdf))) as doc:
            pg = doc[pno - 1]
            nat, dpi = scan_dpi(pg)
            pix = pg.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
            raw = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    img = te.clean_scan(raw).convert("RGB") if nat >= 200 else raw
    lines: dict = {}
    for w in tsv_words(img, dpi):
        lines.setdefault(w["key"], []).append(w)
    res = []
    n = 0
    for words in lines.values():
        words.sort(key=lambda w: w["x"])
        if not (SO_RE.search(" ".join(w["text"] for w in words)) and words[0]["y"] < 0.45 * img.height):
            continue
        h = max(w["h"] for w in words)
        seg = [words[0]]
        for w in words[1:]:
            if w["x"] - (seg[-1]["x"] + seg[-1]["w"]) > 2.2 * h:
                break
            seg.append(w)
        x0, x1 = min(w["x"] for w in seg), max(w["x"] + w["w"] for w in seg)
        y0, y1 = min(w["y"] for w in seg), max(w["y"] + w["h"] for w in seg)
        box = (max(0, x0 - int(0.5 * h)), max(0, y0 - int(0.3 * h)), min(img.width, x1 + int(0.8 * h)),
               min(img.height, y1 + int(0.3 * h)))
        crop = trim_v(img.crop(box), only_main=True)
        if n < len(ids):
            res.append((ids[n], crop))
            n += 1
    return res


def main() -> None:
    rows = [l.split("\t") for l in (D / "candidates.tsv").read_text(encoding="utf-8").splitlines()[1:]]
    want: dict = {}
    for r in rows:
        if r[3] == "so" and not (D / f"{r[0]}.gt.txt").is_file() and "_r" not in r[0][-3:]:
            want.setdefault((r[1], int(r[2])), []).append(r[0])
    tasks = [(k[0], k[1], v) for k, v in want.items()]
    print(f"{len(tasks)} trang co dong So chua co nhan; dang cat lai...", flush=True)
    pdf_of = {r[0]: r[1] for r in rows}
    n_ok = n = 0
    with ThreadPoolExecutor(max_workers=max(1, (os.cpu_count() or 2) - 1)) as pool:
        for res in pool.map(one, tasks):
            for rid, crop in res:
                n += 1
                text = read_line(crop)
                lab = label_so(text, pdf_of[rid])
                crop.save(D / f"{rid}_s.png")
                if lab:
                    (D / f"{rid}_s.gt.txt").write_text(lab + "\n", encoding="utf-8")
                    n_ok += 1
    print(f"Da cat {n} dong So, tu gan nhan {n_ok}.")


if __name__ == "__main__":
    main()
