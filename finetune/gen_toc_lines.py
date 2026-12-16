"""Sinh dòng MỤC LỤC có dấu chấm dẫn ("Điều 5. Nhận dạng.............. 3") để model không quên cách đọc
loại dòng này khi học thêm dữ liệu khác (trang mục lục hay có ở đầu/cuối văn bản Agribank).
Tiêu đề lấy từ nhãn thật trong finetune/data/agribank*. Số dấu chấm trong nhãn = đúng số chấm đã vẽ.

Dùng:  python gen_toc_lines.py [--n 1000] [--out data/toc_leaders] [--seed 5]
"""
import argparse
import glob
import io
import random
import re
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

FONT_DIR = Path(r"C:\Windows\Fonts")
HERE = Path(__file__).parent


def titles():
    out = set()
    for f in glob.glob(str(HERE / "data" / "agribank*" / "*.gt.txt")):
        t = open(f, encoding="utf-8").read().strip()
        m = re.match(r"^(Điều \d+\.|Chương [IVX]+|Mục \d+\.?|\d+\.)\s*(.+)$", t)
        if m and "..." not in t and len(t) < 90:
            out.add(t)
    caps = ["QUY ĐỊNH CHUNG", "CHO VAY THEO HẠN MỨC", "TỔ CHỨC THỰC HIỆN", "ĐIỀU KHOẢN THI HÀNH",
            "MỘT SỐ NỘI DUNG VỀ HOẠT ĐỘNG CHO VAY", "ĐỐI VỚI KHÁCH HÀNG CÁ NHÂN", "QUY ĐỊNH CỤ THỂ"]
    return sorted(out) + caps * 15


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--n", type=int, default=1000)
    ap.add_argument("--out", default=str(HERE / "data" / "toc_leaders"))
    ap.add_argument("--seed", type=int, default=5)
    a = ap.parse_args()
    r = random.Random(a.seed)
    T = titles()
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    for i in range(a.n):
        title = r.choice(T)
        words = title.split()
        if len(words) > 4 and r.random() < 0.5:
            title = " ".join(words[: r.randint(3, len(words))])
        page = str(r.randint(1, 60))
        style = r.choice(["times.ttf"] * 4 + ["timesbd.ttf", "timesi.ttf"])
        em = r.randint(34, 58)
        f = ImageFont.truetype(str(FONT_DIR / style), em)
        dot_w = ImageDraw.Draw(Image.new("L", (1, 1))).textlength(".", font=f)
        line_w = em * r.uniform(22, 30)
        used = ImageDraw.Draw(Image.new("L", (1, 1))).textlength(title + " " + page, font=f)
        n_dots = max(3, int((line_w - used) / dot_w))
        sp_before = r.random() < 0.3
        sp_after = r.random() < 0.5
        text = title + (" " if sp_before else "") + "." * n_dots + (" " if sp_after else "") + page
        W, H = int(line_w + em * 3), int(em * 2.2)
        img = Image.new("RGB", (W, H), tuple([r.randint(232, 255)] * 3))
        d = ImageDraw.Draw(img)
        d.text((em // 2, int(em * 1.5)), text, fill=tuple([r.randint(0, 50)] * 3), font=f, anchor="ls")
        bb = img.convert("L").point(lambda v: 0 if v > 200 else 255).getbbox()
        pad = r.randint(4, em // 3)
        img = img.crop((max(0, bb[0] - pad), max(0, bb[1] - pad), min(W, bb[2] + pad), min(H, bb[3] + pad)))
        if r.random() < 0.5:
            img = img.filter(ImageFilter.GaussianBlur(r.uniform(0.3, 0.9)))
        s = r.choice([1.0, 0.8, 0.6, 0.45])
        if s < 1:
            img = img.resize((int(img.width * s), max(8, int(img.height * s))), Image.BILINEAR)
        if r.random() < 0.6:
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=r.randint(40, 90))
            img = Image.open(buf).convert("RGB")
        img.save(out / f"toc_{i:05d}.png")
        (out / f"toc_{i:05d}.gt.txt").write_text(text + "\n", encoding="utf-8")
    print(f"Da sinh {a.n} dong muc luc vao {out} ({len(T)} tieu de)")


if __name__ == "__main__":
    main()
