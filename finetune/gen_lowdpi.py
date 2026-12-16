"""Tăng cường ĐỘ PHÂN GIẢI THẤP từ dòng thật: lấy dòng scan 300 dpi (nhãn đã rà soát), làm thô đi như
scan 72-150 dpi rồi phóng lại về cỡ cũ. Nhãn giữ nguyên nên không thêm nhiễu nhãn như dữ liệu giả.

Mô phỏng chuỗi: máy scan (nhoè nhẹ) -> lấy mẫu ở dpi thấp -> (nhị phân hoá, như scan đen trắng)
-> nén JPEG -> app render lại (phóng to, x2 nếu < 120 dpi).

CHỈ lấy dòng thuộc tập huấn luyện, và bỏ cả trang có dòng nằm trong tập kiểm tra, để số đo trang kiểm
tra không bị đẹp giả.

Dùng:  python gen_lowdpi.py [--n 2000] [--out data/lowdpi] [--seed 11]
"""
import argparse
import io
import random
import re
from pathlib import Path

from PIL import Image, ImageFilter

HERE = Path(__file__).parent
DATA = HERE / "data"
WORK = HERE / "work"
# bộ dữ liệu / văn bản scan >= 200 dpi (xem pdf_dpi.py). 2209, 1782 có trang 150 dpi nên không lấy.
SOURCES = {"agribank1866": None, "agribank1589": None, "agribank333": None,
           "agribank": ("agr456", "agr2236")}
PAGE_RE = re.compile(r"_(agr\w+?)_p(\d+)_l\d+$")


def members(name: str) -> set[str]:
    p = WORK / name
    return {l.strip() for l in p.read_text(encoding="utf-8").splitlines() if l.strip()}


def page_key(dataset: str, stem: str):
    m = PAGE_RE.search(stem)
    return (dataset, m.group(1), m.group(2)) if m else None


def sources() -> list[Path]:
    train, ev = members("train_members.txt"), members("eval_members.txt")
    lstmf_stem = lambda s: (s.split("/")[-2], Path(s).stem)  # noqa: E731
    eval_pages = {page_key(d, st) for d, st in map(lstmf_stem, ev)}
    out = []
    for d, st in map(lstmf_stem, train):
        if d not in SOURCES:
            continue
        docs = SOURCES[d]
        pk = page_key(d, st)
        if docs and (not pk or pk[1] not in docs):
            continue
        if pk in eval_pages:
            continue
        img = DATA / d / f"{st}.png"
        if img.is_file() and img.with_name(st + ".gt.txt").is_file():
            out.append(img)
    return sorted(out)


def degrade(img: Image.Image, r: random.Random) -> tuple[Image.Image, int]:
    target = r.choice([72, 72, 75, 96, 100, 110, 120, 150, 150])
    f = target / 300 * r.uniform(0.9, 1.1)
    g = img.convert("L")
    if r.random() < 0.4:
        g = g.filter(ImageFilter.GaussianBlur(r.uniform(0.3, 0.8)))
    w, h = max(8, round(g.width * f)), max(8, round(g.height * f))
    small = g.resize((w, h), r.choice([Image.BOX, Image.BILINEAR, Image.LANCZOS]))
    if target >= 110 and r.random() < 0.25:   # scan đen trắng 1-bit
        t = r.randint(120, 175)
        small = small.point(lambda v: 255 if v > t else 0)
    if r.random() < 0.8:
        buf = io.BytesIO()
        small.convert("L").save(buf, format="JPEG", quality=r.randint(25, 75))
        small = Image.open(buf).convert("L")
    up = 2 if target < 120 else 1                 # app render x2 khi scan < 120 dpi
    rendered = small.resize((w * up, h * up), Image.BICUBIC) if up > 1 else small
    return rendered.resize(img.size, Image.BICUBIC), target


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--n", type=int, default=2000)
    ap.add_argument("--out", default=str(DATA / "lowdpi"))
    ap.add_argument("--seed", type=int, default=11)
    a = ap.parse_args()
    r = random.Random(a.seed)
    src = sources()
    pick = r.sample(src, min(a.n, len(src)))
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    for i, p in enumerate(pick):
        img, dpi = degrade(Image.open(p), r)
        stem = f"ld{dpi}_{p.parent.name}_{p.stem}"
        img.save(out / f"{stem}.png")
        (out / f"{stem}.gt.txt").write_bytes(p.with_name(p.stem + ".gt.txt").read_bytes())
    print(f"Nguon: {len(src)} dong train (scan >= 200 dpi, khong thuoc trang kiem tra). Da sinh {len(pick)} dong vao {out}")


if __name__ == "__main__":
    main()
