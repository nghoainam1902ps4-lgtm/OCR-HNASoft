"""Sinh dòng BẢNG (hàng có đường kẻ dọc, cột số) giống bảng trong văn bản Agribank scan — loại dòng vie_agri đọc sai
nhiều nhất trên văn bản mới (~80% lỗi ở bộ kiểm tra data/in_that): số có dấu phân cách nghìn "2.606.908" /
"17,681,227,960", phần trăm "4,72%", số âm "-0.02", ngày "29/04/2026", mã "7806-437640122", ô "-", ô chữ ngắn.
Nhãn = chữ các ô nối bằng MỘT dấu cách (đường kẻ không có trong nhãn) — đúng quy ước nhãn của dòng bảng thật.
Ảnh: phông Times (thường/đậm/nghiêng), đường kẻ dọc 1-3 px, đôi khi kẻ ngang trên/dưới, làm mờ, phân ngưỡng đen trắng
như scan 1-bit, nén JPEG, thu nhỏ.

  python gen_table_rows.py [--n 2000] [--out data/table_rows] [--seed 7]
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
PLACES = ["Lai Châu", "Bắc Giang II", "Quảng Ngãi", "Nam TP HCM", "Điện Biên", "Tây Hồ", "Lâm Đồng", "Bắc Hà Nội",
          "Đà Lạt", "Hà Giang", "Thái Bình", "Nghệ An", "Sóc Sơn", "Bình Triệu", "Lạc Dương", "Bảo Lộc", "Đức Trọng",
          "Kỳ Sơn", "Mường Thanh", "Bắc Yên", "Khánh Hòa", "Lào Cai", "Hội sở", "Trung tâm Thẻ", "Sở Giao dịch"]
UNITS = ["Cty TNHH", "Cty CP", "Cty TNHH MTV", "HTX", "Hộ kinh doanh", "DNTN"]


def phrases():
    out = set()
    for f in glob.glob(str(HERE / "data" / "agribank*" / "*.gt.txt")):
        t = open(f, encoding="utf-8").read().strip()
        words = [w for w in re.split(r"\s+", t) if re.search(r"[A-Za-zÀ-ỹĐđ]", w)]
        for k in range(0, len(words), 4):
            seg = " ".join(words[k:k + random.randint(2, 6)]).strip(" ,;:.")
            if 3 <= len(seg) <= 40:
                out.add(seg)
    return sorted(out)


def num(r: random.Random, sep: str) -> str:
    n = r.choice([r.randint(1, 999), r.randint(1000, 99999), r.randint(10 ** 5, 10 ** 8), r.randint(10 ** 8, 10 ** 11)])
    s = f"{n:,}".replace(",", sep)
    return ("-" + s) if r.random() < 0.08 else s


def dec(r: random.Random, dsep: str) -> str:
    v = f"{r.uniform(-30, 120):.2f}" if r.random() < 0.7 else f"{r.uniform(-9, 9):.1f}"
    return v.replace(".", dsep)


def cell(r: random.Random, kind: str, P: list[str], sep: str, dsep: str) -> str:
    if kind == "stt":
        return r.choice([str(r.randint(1, 300)), r.choice(["I", "II", "III", "IV", "V", "a", "b", "c"]),
                         f"{r.randint(1, 9)}.{r.randint(1, 9)}"])
    if kind == "text":
        t = r.choice(P) if r.random() < 0.7 else r.choice(PLACES)
        if r.random() < 0.25:
            t = r.choice(["- ", "+ ", f"{r.randint(1, 9)}. "]) + t
        return t.upper() if r.random() < 0.12 else t
    if kind == "unit":
        return f"{r.choice(UNITS)} {r.choice(P).split()[0].capitalize()} {r.choice(PLACES).split()[-1]}"
    if kind == "num":
        return num(r, sep)
    if kind == "pct":
        return dec(r, dsep) + "%"
    if kind == "dec":
        return dec(r, dsep)
    if kind == "date":
        return f"{r.randint(1, 31):02d}/{r.randint(1, 12):02d}/{r.choice([2024, 2025, 2026])}"
    if kind == "code":
        return r.choice([f"{r.randint(1000, 9999)}-{r.randint(10 ** 8, 10 ** 9 - 1)}{r.randint(0, 99):02d}",
                         f"{r.randint(1000, 9999)}A{r.randint(0, 999):03d}", str(r.randint(10 ** 9, 10 ** 10 - 1)),
                         f"{r.randint(1, 99999)}/NHNo-{r.choice(['KHCN', 'TD', 'KTGS', 'PDTD', 'TTKH'])}"])
    if kind == "small":
        return r.choice([str(r.randint(0, 99)), f"{r.randint(1, 12):02d}", "-", "x", "0"])
    return "-"


LAYOUTS = [
    ["stt", "text", "num", "num", "num", "num", "pct", "num", "pct"],
    ["stt", "text", "num", "num", "num", "dec", "dec", "dec"],
    ["stt", "small", "text", "code", "unit", "num", "small", "num", "num", "small", "date", "date"],
    ["text", "num", "num", "num", "num", "dec", "dec"],
    ["stt", "text", "num", "pct"],
    ["stt", "num", "text"],
    ["text", "small", "pct"],
    ["stt", "text", "code", "code", "text", "date", "date"],
    ["stt", "text", "text", "num", "num"],
]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--n", type=int, default=2000)
    ap.add_argument("--out", default=str(HERE / "data" / "table_rows"))
    ap.add_argument("--seed", type=int, default=7)
    a = ap.parse_args()
    r = random.Random(a.seed)
    random.seed(a.seed)
    P = phrases()
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    for i in range(a.n):
        lay = r.choice(LAYOUTS)
        keep = [k for k in lay if r.random() < 0.9]
        if len(keep) < 2:
            keep = lay[:3]
        sep, dsep = r.choice([(".", ","), (",", "."), (".", ",")])
        cells = [cell(r, k, P, sep, dsep) for k in keep]
        style = r.choice(["times.ttf"] * 5 + ["timesbd.ttf", "timesi.ttf"])
        em = r.randint(30, 52)
        f = ImageFont.truetype(str(FONT_DIR / style), em)
        meas = ImageDraw.Draw(Image.new("L", (1, 1)))
        widths = []
        for c, k in zip(cells, keep):
            tw = meas.textlength(c, font=f)
            widths.append(int(tw + em * (r.uniform(0.6, 4.0) if k not in ("text", "unit") else r.uniform(0.6, 2.0))))
        W, H = sum(widths) + em, int(em * r.uniform(2.0, 2.6))
        bg = r.randint(235, 255)
        img = Image.new("L", (W, H), bg)
        d = ImageDraw.Draw(img)
        ink = r.randint(0, 50)
        x = em // 2
        base = int(em * 1.35 + (H - em * 1.75) * r.uniform(0.2, 0.8))   # chừa chỗ dấu thanh chữ hoa phía trên
        lw = r.choice([1, 2, 2, 3])
        if r.random() < 0.6:
            d.line((0, 1, W, 1), fill=ink, width=lw)
        if r.random() < 0.6:
            d.line((0, H - 2, W, H - 2), fill=ink, width=lw)
        for j, (c, k, w) in enumerate(zip(cells, keep, widths)):
            tw = meas.textlength(c, font=f)
            if k in ("num", "pct", "dec", "code"):
                tx = x + w - tw - em * 0.3          # số: canh phải
            elif k in ("small", "stt", "date") and r.random() < 0.6:
                tx = x + (w - tw) / 2
            else:
                tx = x + em * 0.25
            d.text((tx, base), c, fill=ink, font=f, anchor="ls")
            x += w
            if j < len(cells) - 1 and r.random() < 0.92:
                d.line((x - em * 0.1, 0, x - em * 0.1, H), fill=ink, width=lw)
        if r.random() < 0.5:
            img = img.filter(ImageFilter.GaussianBlur(r.uniform(0.3, 0.9)))
        s = r.choice([1.0, 0.8, 0.65, 0.5])
        if s < 1:
            img = img.resize((int(img.width * s), max(10, int(img.height * s))), Image.BILINEAR)
        if r.random() < 0.55:                            # scan đen trắng 1-bit
            t = r.randint(110, 170)
            img = img.point(lambda v, t=t: 0 if v < t else 255)
        elif r.random() < 0.6:
            buf = io.BytesIO()
            img.convert("RGB").save(buf, format="JPEG", quality=r.randint(40, 90))
            img = Image.open(buf).convert("L")
        text = " ".join(c for c in cells if c)
        img.save(out / f"tbl_{i:05d}.png")
        (out / f"tbl_{i:05d}.gt.txt").write_text(text + "\n", encoding="utf-8")
    print(f"Da sinh {a.n} dong bang vao {out} ({len(P)} cum chu)")


if __name__ == "__main__":
    main()
