"""Nhân bản dòng số/ngày viết tay THẬT (data/hw_that) bằng biến đổi nhẹ: nghiêng, co giãn ngang, độ tương phản/độ nhoè,
nén JPEG. CHỈ cho dòng thuộc văn bản huấn luyện (không nằm trong eval_list.txt). Bản nhân bản có hậu tố _a1, _a2...

  python augment_hw.py [--copies 2] [--seed 3]       (chạy lại sẽ xoá bản nhân bản cũ rồi tạo lại)
"""
import argparse
import io
import random
from pathlib import Path

from PIL import Image, ImageEnhance, ImageFilter

D = Path(__file__).resolve().parent / "data" / "hw_that"


def augment(img: Image.Image, r: random.Random) -> Image.Image:
    g = img.convert("L")
    w, h = g.size
    pad = 12
    canvas = Image.new("L", (w + 2 * pad, h + 2 * pad), 255)
    canvas.paste(g, (pad, pad))
    canvas = canvas.rotate(r.uniform(-1.6, 1.6), resample=Image.BICUBIC, fillcolor=255)
    sx = r.uniform(0.9, 1.1)
    sy = r.uniform(0.92, 1.08)
    canvas = canvas.resize((max(8, int(canvas.width * sx)), max(8, int(canvas.height * sy))), Image.BICUBIC)
    if r.random() < 0.5:
        canvas = canvas.filter(ImageFilter.GaussianBlur(r.uniform(0.3, 0.8)))
    canvas = ImageEnhance.Contrast(canvas).enhance(r.uniform(0.85, 1.15))
    canvas = ImageEnhance.Brightness(canvas).enhance(r.uniform(0.95, 1.05))
    if r.random() < 0.5:
        buf = io.BytesIO()
        canvas.save(buf, format="JPEG", quality=r.randint(45, 90))
        canvas = Image.open(buf).convert("L")
    return canvas


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--copies", type=int, default=2)
    ap.add_argument("--seed", type=int, default=3)
    ap.add_argument("--dir", help="thư mục dữ liệu (mặc định data/hw_that)")
    a = ap.parse_args()
    global D
    if a.dir:
        D = Path(a.dir).resolve()
    for old in list(D.glob("*_a[0-9].png")) + list(D.glob("*_a[0-9].gt.txt")):
        old.unlink()
    test = {l.strip() for l in (D / "eval_list.txt").read_text(encoding="utf-8").splitlines() if l.strip()}
    r = random.Random(a.seed)
    n = 0
    for gt in sorted(D.glob("*.gt.txt")):
        stem = gt.name[:-len(".gt.txt")]
        if stem in test or not gt.read_text(encoding="utf-8").strip() or (D / f"{stem}.png").stat().st_size == 0:
            continue
        label = gt.read_text(encoding="utf-8")
        for k in range(1, a.copies + 1):
            augment(Image.open(D / f"{stem}.png"), r).save(D / f"{stem}_a{k}.png")
            (D / f"{stem}_a{k}.gt.txt").write_text(label, encoding="utf-8")
            n += 1
    print(f"Da tao {n} ban nhan ban tu dong huan luyen (khong dung van ban kiem tra).")


if __name__ == "__main__":
    main()
