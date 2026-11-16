"""Sinh dòng huấn luyện có SỐ VIẾT TAY cho Tesseract: số văn bản và ngày ký.

Văn bản hành chính in sẵn "Số:      /QĐ-NHNo-TTKH" và "Hà Nội, ngày    tháng    năm 2026", phần trống
được viết tay (bút bi xanh/đen). Script này vẽ phần in bằng Times New Roman như văn bản thật và vẽ phần
số bằng các phông kiểu chữ tay có sẵn trong Windows, với độ nghiêng, lệch dòng, cỡ chữ, độ đậm, màu mực,
nhiễu và nén JPEG ngẫu nhiên.

Dùng:  python gen_hw_digits.py [--n 3000] [--out data/hw_so_ngay] [--seed 7]
"""
import argparse
import random
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

from stroke_digits import Writer

STROKE_RATIO = 0.75   # tỉ lệ số vẽ bằng nét bút (còn lại dùng phông chữ tay)

FONT_DIR = Path(r"C:\Windows\Fonts")
HW_FONTS = ["Inkfree.ttf", "Inkfree.ttf", "segoepr.ttf", "segoeprb.ttf", "segoesc.ttf", "LHANDW.TTF", "comic.ttf",
            "MISTRAL.TTF", "FRSCRIPT.TTF", "VLADIMIR.TTF", "CHILLER.TTF", "BRADHITC.TTF", "PRISTINA.TTF",
            "PAPYRUS.TTF", "BRUSHSCI.TTF", "RAGE.TTF", "SCRIPTBL.TTF", "ITCKRIST.TTF"]
PRINT = {"r": "times.ttf", "b": "timesbd.ttf", "i": "timesi.ttf", "bi": "timesbi.ttf"}
KINDS = ["QĐ", "QyĐ", "QC", "NQ", "QTr", "TB", "HD", "CV", "BC", "KH"]
ORGS = ["NHNo", "HĐTV", "NHNo", "NHNo", "BKS"]
DEPTS = ["TTKH", "KHCN", "KHNV", "TD", "TCNS", "PC", "TCKT", "PTD", "TKTH", "KHDN", "KTNB", "VP", "TH",
         "QLRR", "HSX", "CNTT", "DVKH", "KTKSNB", "TTDVTT", "NCPT"]
PLACES = ["Hà Nội"] * 8 + ["TP. Hồ Chí Minh", "Đà Nẵng", "Lâm Đồng", "Cần Thơ", "Hải Phòng", "Đắk Lắk", "Nghệ An",
                           "Lộc Phát", "Bảo Lộc", "Thanh Hóa"]


def suffix(r):
    parts = [r.choice(KINDS), r.choice(ORGS)]
    if r.random() < 0.85:
        parts.append(r.choice(DEPTS))
    return "-".join(parts)


def ink(r):
    if r.random() < 0.6:   # bút bi xanh (sau scan thường thành xanh xám đậm)
        b = r.randint(80, 190)
        return (r.randint(20, 80), r.randint(25, 85), b)
    v = r.randint(10, 80)
    return (v, v, v + r.randint(0, 20))


def hw_number(r, text, size, color):
    """Ảnh RGBA của một số viết tay (từng chữ số lệch, nghiêng ngẫu nhiên)."""
    glyphs = []
    if r.random() < STROKE_RATIO:          # chữ số vẽ bằng nét bút (có kiểu viết Việt Nam)
        wr = Writer(r)
        for ch in text:
            h = int(size * r.uniform(0.62, 0.8))
            g = wr.glyph(ch, h)
            c = Image.new("L", (g.width + size // 4, int(size * 1.6)), 0)
            c.paste(g, (size // 8, int(size * 0.5) - int(h * 0.12)))
            glyphs.append((c.rotate(r.uniform(-5, 5), resample=Image.BICUBIC), r.randint(-size // 12, size // 12)))
        text = ""
    font = ImageFont.truetype(str(FONT_DIR / r.choice(HW_FONTS)), size)
    for ch in text:
        bb = font.getbbox(ch)
        w, h = bb[2] - bb[0] + size // 3, int(size * 1.6)
        g = Image.new("L", (w, h), 0)
        ImageDraw.Draw(g).text((size // 6 - bb[0], int(size * 0.3)), ch, fill=255, font=font)
        g = g.rotate(r.uniform(-9, 9), resample=Image.BICUBIC, expand=False)
        glyphs.append((g, r.randint(-size // 10, size // 10)))
    W = sum(g.width for g, _ in glyphs) + 4
    H = int(size * 1.9)
    m = Image.new("L", (W, H), 0)
    x = 0
    for g, dy in glyphs:
        m.paste(g, (x, int(size * 0.15) + dy), g)
        x += g.width - r.randint(size // 8, size // 4)
    m = m.crop((0, 0, max(x + size // 3, 1), H))
    shear = r.uniform(-0.25, 0.15)
    m = m.transform(m.size, Image.AFFINE, (1, shear, -shear * H / 2, 0, 1, 0), resample=Image.BICUBIC)
    if r.random() < 0.35:
        m = m.filter(ImageFilter.MaxFilter(3))        # nét đậm hơn
    elif size > 70 and r.random() < 0.3:
        m = m.filter(ImageFilter.MinFilter(3))        # nét mảnh (bút bi), chỉ khi chữ đủ to
    out = Image.new("RGBA", m.size, color + (0,))
    out.putalpha(m)
    bb = m.getbbox() or (0, 0, 1, 1)
    return out.crop((bb[0], 0, bb[2], H)), bb   # giữ nguyên chiều cao để canh dòng


def line(r):
    """-> (ds mảnh [(loại, chữ, kiểu)], nhãn). loại: p = chữ in, h = viết tay, g = khoảng trống (em)."""
    if r.random() < 0.5:
        n = str(r.choice([r.randint(1, 99), r.randint(100, 999), r.randint(100, 999), r.randint(1000, 9999),
                          r.randint(1000, 4999)]))
        suf = suffix(r)
        sp = r.random() < 0.45
        style = "b" if r.random() < 0.1 else "r"
        segs = [("p", "Số:", style), ("g", r.uniform(0.15, 1.2), None), ("h", n, None),
                ("g", r.uniform(0.5, 2.0) if sp else r.uniform(0.0, 0.25), None), ("p", "/" + suf, style)]
        return segs, f"Số: {n}{' ' if sp else ''}/{suf}"
    d = r.randint(1, 31)
    m = r.randint(1, 12)
    y = r.randint(2015, 2027)
    ds = f"{d:02d}" if d < 10 and r.random() < 0.3 else str(d)
    ms = f"{m:02d}" if m < 10 and r.random() < 0.15 else str(m)
    place = r.choice(PLACES)
    style = "i" if r.random() < 0.8 else "r"
    g = lambda: ("g", r.uniform(0.2, 1.1), None)  # noqa: E731
    year = [("p", "năm", style), g(), ("h", str(y), None)] if r.random() < 0.12 else [("p", f"năm {y}", style)]
    segs = [("p", f"{place}, ngày", style), g(), ("h", ds, None), g(), ("p", "tháng", style), g(), ("h", ms, None),
            g()] + year
    if r.random() < 0.15:     # đôi khi chỉ có phần ngày tháng (cắt dòng khác)
        segs = segs[1:]
        segs[0] = ("g", 0.1, None)
        segs.insert(0, ("p", "ngày", style))
        label = f"ngày {ds} tháng {ms} năm {y}"
    else:
        label = f"{place}, ngày {ds} tháng {ms} năm {y}"
    return segs, label


def render(r, segs):
    em = r.randint(34, 60)
    pfont = {k: ImageFont.truetype(str(FONT_DIR / v), em) for k, v in PRINT.items()}
    color = ink(r)
    pcol = tuple([r.randint(0, 50)] * 3)
    W, H = em * 40, int(em * 3.2)
    base = int(em * 1.9)
    img = Image.new("RGB", (W, H), tuple([r.randint(232, 255)] * 3))
    d = ImageDraw.Draw(img)
    x = r.randint(em // 4, em)
    hsize = int(em * r.uniform(1.0, 1.6))
    for kind, val, style in segs:
        if kind == "p":
            f = pfont[style]
            d.text((x, base), val, fill=pcol, font=f, anchor="ls")
            x += int(d.textlength(val, font=f))
        elif kind == "g":
            x += int(val * em * 0.6) + int(em * 0.25)
        else:
            hw, _ = hw_number(r, val, hsize, color)
            y = base - int(hsize * 1.25) + r.randint(-em // 6, em // 5)
            img.paste(hw, (x, y), hw)
            x += hw.width
    gray = img.convert("L").point(lambda v: 0 if v > 200 else 255)
    bb = gray.getbbox() if gray.getbbox() else (0, 0, x, H)
    pad = r.randint(4, em // 2)
    img = img.crop((max(0, bb[0] - pad), max(0, bb[1] - pad), min(W, bb[2] + pad), min(H, bb[3] + pad)))
    # suy giảm như ảnh scan
    if r.random() < 0.5:
        img = img.filter(ImageFilter.GaussianBlur(r.uniform(0.3, 1.0)))
    s = r.choice([1.0, 1.0, 0.8, 0.6, 0.45, 0.35])
    if s < 1:
        small = img.resize((max(8, int(img.width * s)), max(8, int(img.height * s))), Image.BILINEAR)
        img = small if r.random() < 0.5 else small.resize(img.size, Image.BICUBIC)
    if r.random() < 0.6:
        import io
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=r.randint(35, 90))
        img = Image.open(buf).convert("RGB")
    return img


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--n", type=int, default=3000)
    ap.add_argument("--out", default=str(Path(__file__).parent / "data" / "hw_so_ngay"))
    ap.add_argument("--seed", type=int, default=7)
    a = ap.parse_args()
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    r = random.Random(a.seed)
    for i in range(a.n):
        segs, label = line(r)
        img = render(r, segs)
        stem = f"hw_{i:05d}"
        img.save(out / f"{stem}.png")
        (out / f"{stem}.gt.txt").write_text(label + "\n", encoding="utf-8")
    print(f"Da sinh {a.n} dong vao {out}")


if __name__ == "__main__":
    main()
