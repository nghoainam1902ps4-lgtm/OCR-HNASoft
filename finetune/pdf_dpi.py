"""Kiểm tra độ phân giải (dpi) của file PDF scan trước khi đưa vào gán nhãn / huấn luyện.

Dùng:  .venv\\Scripts\\python.exe finetune\\pdf_dpi.py  file1.pdf  thu_muc_pdf\\  ...
       (thêm --pages để in từng trang)

Với mỗi trang: tìm ảnh phủ >= 80% trang (trang scan) và tính dpi = số điểm ảnh ngang / bề ngang
trang tính bằng inch — đúng cách app tính khi chọn độ phân giải đọc cho Tesseract.
Trang không có ảnh phủ kín là PDF chữ (vector, xuất từ Word): không có dpi, Tesseract đọc ở 300 dpi.
"""
import argparse
import sys
from collections import Counter
from pathlib import Path

import pymupdf


def page_info(pg) -> tuple[str, int, str]:
    """-> (loại, dpi, màu): loại 'scan' | 'chu' (vector) ; màu 'mau' | 'xam' | 'den trang'."""
    area = abs(pg.rect.width * pg.rect.height) or 1.0
    for info in pg.get_image_info(xrefs=True):
        x0, y0, x1, y1 = info["bbox"]
        w_pt = x1 - x0
        if w_pt <= 0 or (w_pt * (y1 - y0)) / area < 0.8:
            continue
        dpi = round(info["width"] / (w_pt / 72.0))
        n = info.get("colorspace", 0)
        bpc = info.get("bpc", 8)
        color = "den trang" if bpc == 1 else ("mau" if n >= 3 else "xam")
        return "scan", dpi, color
    return "chu", 0, ""


def verdict(dpi: int) -> str:
    if dpi >= 280:
        return "TOT"
    if dpi >= 200:
        return "dat"
    if dpi >= 120:
        return "thap - nen scan lai 300 dpi"
    return "RAT THAP - nen scan lai 300 dpi"


def main() -> None:
    ap = argparse.ArgumentParser(description="In dpi cua PDF scan")
    ap.add_argument("paths", nargs="+", help="file PDF hoac thu muc chua PDF")
    ap.add_argument("--pages", action="store_true", help="in tung trang")
    a = ap.parse_args()
    files = []
    for p in map(Path, a.paths):
        files += sorted(p.rglob("*.pdf")) if p.is_dir() else [p]
    if not files:
        sys.exit("Khong thay file PDF nao.")
    print(f"{'file':<48} {'trang':>5}  {'loai':<5} {'dpi':>9}  {'mau':<9} danh gia")
    for f in files:
        try:
            doc = pymupdf.open(str(f))
        except Exception as e:  # noqa: BLE001
            print(f"{f.name[:48]:<48} LOI: {e}")
            continue
        with doc:
            rows = [page_info(pg) for pg in doc]
        scans = [r for r in rows if r[0] == "scan"]
        if not scans:
            print(f"{f.name[:48]:<48} {len(rows):>5}  chu   {'-':>9}  {'':<9} PDF chu (khong phai scan) - doc rat tot")
        else:
            dpis = [r[1] for r in scans]
            lo, hi = min(dpis), max(dpis)
            rng = f"{lo}" if lo == hi else f"{lo}-{hi}"
            color = Counter(r[2] for r in scans).most_common(1)[0][0]
            kind = "scan" if len(scans) == len(rows) else "tron"
            print(f"{f.name[:48]:<48} {len(rows):>5}  {kind:<5} {rng:>9}  {color:<9} {verdict(lo)}")
        if a.pages:
            for i, (kind, dpi, color) in enumerate(rows, 1):
                print(f"    trang {i:>3}: {kind:<5} {dpi or '-':>5}  {color}")


if __name__ == "__main__":
    main()
