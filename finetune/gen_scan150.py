"""Dữ liệu huấn luyện cho bản quét THÔ, ĐEN TRẮNG (~150 dpi, 1 bit) – loại máy quét văn thư hay xuất.

Ở 150 dpi đen trắng, dấu mũ/dấu thanh chỉ còn vài điểm ảnh, model hay đọc thừa dấu (Trâm→Trầm, tôi→tối,
Rông→Rồng) và đọc nhầm tên người. Script sinh hai bộ dữ liệu:

  scan150_real  – dòng cắt từ các PDF quét NÉT (>= 200 dpi) bạn đưa vào. Nhãn là chữ model đọc ở độ phân
                  giải gốc, chỉ giữ dòng chắc chắn (mọi từ độ tin cậy cao, có trong từ điển, đọc lại khớp).
                  Mỗi dòng ghi 1 bản như app thấy ở độ phân giải gốc và 2 bản làm thô thành 150 dpi đen trắng.
  scan150_synth – dòng vẽ bằng phông Times New Roman/Arial (nhãn đúng tuyệt đối): câu lấy từ các dòng trên,
                  danh sách họ tên tiếng Việt, tiêu đề IN HOA; phần lớn làm thô thành 150 dpi đen trắng.

KHÔNG đưa vào đây tài liệu dùng để đo (ảnh/PDF có đáp án chép tay): model học rồi thì số đo đẹp giả.

Dùng:  python gen_scan150.py a.pdf b.pdf ... [--synth 5000] [--seed 5] [--model vie_agri]
Sau đó: ft.py lstmf  ->  ft.py train --name vie_agri2 --from vie_agri --iterations ...
"""
from __future__ import annotations

import argparse
import io
import random
import re
import subprocess
import sys
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(HERE))
import ft  # noqa: E402
import tesseract_engine as te  # noqa: E402

DATA = HERE / "data"
MIN_SOURCE_DPI = 200          # chỉ cắt dòng từ trang quét nét hơn mức này
RENDER_DPI_MAX = 300          # trang 600 dpi render ở 300 dpi (app render tối đa 400)
WORD_CONF_MIN = 80            # mọi từ của dòng phải có độ tin cậy từ mức này
LINE_CONF_MIN = 90            # và trung bình cả dòng từ mức này

# Họ, tên đệm, tên thông dụng (kiến thức chung, không lấy từ tài liệu đo)
SURNAMES = ("Nguyễn Trần Lê Phạm Hoàng Huỳnh Phan Vũ Võ Đặng Bùi Đỗ Hồ Ngô Dương Lý Đinh Đào Trịnh Mai Lâm Cao "
            "Tạ Lương Châu Thái Hà Vương Bạch Chu Nông Tôn Kiều Quách Lưu Triệu Đoàn Âu Khúc Hứa Văn Từ Đàm "
            "Phùng Lại Tăng Doãn Nghiêm Mạc Ninh Giang Hàn La Lục Ông Đồng").split()
MIDDLES = ("Thị Văn Đức Ngọc Minh Thanh Quốc Hữu Hoàng Thùy Thúy Thu Kim Xuân Bảo Phương Hồng Quang Anh Như "
           "Công Đình Trọng Mạnh Tuấn Hải Diệu Mỹ Khánh Gia Thế Bích Tường Nhật Hoài Thiên Duy Cẩm Lệ Tú Ái "
           "Quỳnh Hương Huyền Thủy Thảo Tiến Viết Xuân Trung Nam Tấn Hồ Lan").split()
GIVENS = ("Trâm Tâm Thủy Thùy Hương Hường Châu Dũng Hùng Tuấn Tuyên Tuyền Huyền Hiền Hiếu Hiệu Thảo Trinh Trang "
          "Lan Lâm Linh Lĩnh Khánh Khang Ngân Nga Ngà Thư Như Nhung Nhàn Oanh Phượng Quyên Quyền Quỳnh Sơn Thắng "
          "Thành Thịnh Toàn Trung Vân Vy Yến Diễm Điệp Đạt Bảo Bình Cường Chiến Chinh Duyên Dung Giang Hà Hạnh "
          "Hằng Hải Hoa Hòa Hoà Huệ Huy Kha Kiều Lệ Loan Long Mai Mạnh Minh My Mi Nam Nhã Nhi Phong Phú Phúc "
          "Quân Sang Sáng Tài Tân Thanh Thạch Thoa Thức Thục Thuận Thu Tiến Tiên Tín Tú Tùng Tuyết Uyên Việt "
          "Xuân Ân Ấn Bắc Cầm Cẩm Chánh Chương Đông Đồng Đức Hân Hậu Hiển Hoàn Hoàng Hồng Hợi Hưng Khải Khiêm "
          "Khoa Kỳ Lực Lương Lưu Mẫn Mỹ Ngọc Nguyên Nhân Nhẫn Phát Phụng Phương Quang Quế Sỹ Tâm Thái Thắm Thơ "
          "Thông Thường Thy Tịnh Toản Trí Triều Trúc Trực Tường Tươi Văn Vĩnh Vũ Vượng Xoan Yên Ánh Ẩn Huân "
          "Dương Điền Định Đĩnh Đoan Lộc Lợi Luân Luận Lũy Nghĩa Nghị Ngư Nhạn Nhuận Quý Quyết Sĩ Tạo Thiện "
          "Thông Thuần Tiệp Toại Trường Tuệ Tùy Uy Vịnh Vỹ").split()
HEADINGS = ("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc", "QUYẾT ĐỊNH", "THÔNG BÁO",
            "DANH SÁCH", "CÔNG VĂN ĐẾN", "KT. GIÁM ĐỐC", "PHÓ GIÁM ĐỐC", "Nơi nhận:", "- Như trên;", "- Lưu: VT.",
            "NGÂN HÀNG NÔNG NGHIỆP VÀ PHÁT TRIỂN NÔNG THÔN VIỆT NAM", "CHI NHÁNH", "BAN CHẤP HÀNH", "TỜ TRÌNH")
FONTS = {"times.ttf": 6, "timesbd.ttf": 3, "timesi.ttf": 2, "timesbi.ttf": 1, "arial.ttf": 1, "arialbd.ttf": 1}


# ----------------------------------------------------------------------------
# Làm thô ảnh dòng thành bản quét 150 dpi đen trắng (hoặc 200 dpi xám nén JPEG)
# ----------------------------------------------------------------------------
def _speckle(img: Image.Image, r: random.Random, density: float) -> None:
    px = img.load()
    for _ in range(int(img.width * img.height * density)):
        x, y = r.randrange(img.width), r.randrange(img.height)
        px[x, y] = 0
        if r.random() < 0.3 and x + 1 < img.width:
            px[x + 1, y] = 0


def _watermark(img: Image.Image, r: random.Random) -> Image.Image:
    """Mảnh chữ đóng dấu chìm chéo trang (kiểu "vanthuCN_11:11 05/01/2026"), nhạt và lấm tấm khi nhị phân."""
    h = img.height
    layer = Image.new("L", (img.width * 2, h * 3), 255)
    font = ImageFont.truetype("arial.ttf", max(10, int(h * r.uniform(0.35, 0.6))))
    text = "".join(r.choice("abcdefghiklmnortuv0123456789_:/") for _ in range(r.randint(10, 24)))
    ImageDraw.Draw(layer).text((r.randint(0, img.width), h), text, font=font, fill=r.randint(150, 200))
    layer = layer.rotate(r.choice([-1, 1]) * r.uniform(35, 55), resample=Image.BILINEAR, fillcolor=255)
    x0, y0 = r.randint(0, img.width), r.randint(h // 2, h * 2)
    layer = layer.crop((x0 // 2, y0 - h // 2, x0 // 2 + img.width, y0 - h // 2 + h))
    return ImageChops.darker(img, layer.resize(img.size))


def degrade(img: Image.Image, src_dpi: int, r: random.Random) -> tuple[Image.Image, str]:
    """-> (ảnh, nhãn kiểu làm thô). 80%: 150 dpi đen trắng; 20%: 200 dpi xám nén JPEG."""
    g = img.convert("L")
    if r.random() < 0.4:
        g = g.rotate(r.uniform(-0.6, 0.6), resample=Image.BICUBIC, expand=False, fillcolor=255)
    if r.random() < 0.25:
        g = _watermark(g, r)
    if r.random() < 0.15:     # mực loang, nét đậm hơn (làm mảnh nét thì chữ 150 dpi đứt hẳn, máy quét thật ít khi vậy)
        g = g.filter(ImageFilter.MinFilter(3))
    if r.random() < 0.8:
        target, kind = 150 * r.uniform(0.94, 1.06), "bw150"
    else:
        target, kind = 200 * r.uniform(0.95, 1.05), "gray200"
    f = target / src_dpi
    if r.random() < 0.3:
        g = g.filter(ImageFilter.GaussianBlur(r.uniform(0.2, 0.6) / f))
    small = g.resize((max(8, round(g.width * f)), max(8, round(g.height * f))),
                     r.choice([Image.BOX, Image.BILINEAR, Image.LANCZOS]))
    if kind == "bw150":
        t = r.randint(135, 200)   # so với bản quét 150 dpi thật: nét mảnh nhưng liền (xem README)
        small = small.point(lambda v: 255 if v > t else 0)
        if r.random() < 0.35:
            _speckle(small, r, r.uniform(0.0005, 0.003))
    else:
        buf = io.BytesIO()
        small.save(buf, format="JPEG", quality=r.randint(35, 80))
        small = Image.open(buf).convert("L")
    return small, kind


# ----------------------------------------------------------------------------
# Dòng thật, nhãn do model đọc ở độ phân giải gốc
# ----------------------------------------------------------------------------
def known_syllables() -> set[str]:
    words: set[str] = set()
    chinhta = ROOT / "tools" / "ChinhtaAI"
    files = [chinhta / "tudien.txt", chinhta / "tudung.txt"] + sorted((ROOT / "dictionaries").glob("*.txt"))
    for f in files:
        if f.is_file():
            for line in f.read_text(encoding="utf-8", errors="replace").splitlines():
                if not line.startswith("#"):
                    words |= set(re.findall(r"[^\W\d_]+", unicodedata.normalize("NFC", line.lower())))
    return words


def tsv(img: Image.Image, dpi: int, lang: str, psm: int) -> list[list[str]]:
    buf = io.BytesIO()
    img.convert("RGB").save(buf, format="PNG")
    p = subprocess.run([str(te.find_tesseract()), "stdin", "stdout", "--tessdata-dir", te.TESSDATA_DIR.name,
                        "-l", lang, "--oem", "1", "--psm", str(psm), "--dpi", str(dpi), "-c", "tessedit_create_tsv=1"],
                       input=buf.getvalue(), capture_output=True, cwd=str(te.TESSDATA_DIR.parent))
    return [c.split("\t") for c in p.stdout.decode("utf-8", "replace").replace("\r\n", "\n").split("\n")[1:] if c]


def page_lines(img: Image.Image, dpi: int, lang: str, vocab: set[str]):
    """Các dòng chắc chắn của trang: (ảnh dòng, nhãn)."""
    rows = tsv(te.clean_scan(img), dpi, lang, 3)
    lines: dict[tuple, dict] = {}
    for c in rows:
        if len(c) < 12:
            continue
        key = tuple(c[1:5])
        if c[0] == "4":
            x, y, w, h = map(int, c[6:10])
            lines.setdefault(key, {"w": []})["box"] = (x, y, x + w, y + h)
        elif c[0] == "5" and c[11].strip():
            lines.setdefault(key, {"w": []})["w"].append((c[11].strip(), float(c[10])))
    for item in lines.values():
        if "box" not in item or len(item["w"]) < 2:
            continue
        words = [w for w, _ in item["w"]]
        confs = [c for _, c in item["w"]]
        text = ft.clean_text(" ".join(words))
        x0, y0, x1, y1 = item["box"]
        h = y1 - y0
        if len(text) < 8 or h < dpi * 0.08 or h > dpi * 0.5 or min(confs) < WORD_CONF_MIN \
                or sum(confs) / len(confs) < LINE_CONF_MIN:
            continue
        tokens = re.findall(r"[^\W\d_]+", text)
        if not tokens or any(t.lower() not in vocab for t in tokens if not (t.isupper() and len(t) <= 6)):
            continue
        pad_y, pad_x = max(4, h // 4), max(6, h // 3)
        crop = img.crop((max(0, x0 - pad_x), max(0, y0 - pad_y), min(img.width, x1 + pad_x), min(img.height, y1 + pad_y)))
        yield crop, text


def cut_real(pdfs: list[Path], lang: str, out: Path, r: random.Random) -> list[str]:
    import pymupdf

    vocab = known_syllables()
    jobs = []
    for pdf in pdfs:
        with pymupdf.open(str(pdf)) as doc:
            for i, pg in enumerate(doc):
                info = [x for x in pg.get_image_info() if x["bbox"][2] - x["bbox"][0] > 0]
                if not info:
                    continue
                big = max(info, key=lambda x: x["width"])
                native = round(big["width"] / ((big["bbox"][2] - big["bbox"][0]) / 72))
                if native >= MIN_SOURCE_DPI:
                    jobs.append((pdf, i, min(native, RENDER_DPI_MAX)))

    def one(job):
        pdf, i, dpi = job
        with pymupdf.open(str(pdf)) as doc:
            pix = doc[i].get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        good = []
        for crop, text in page_lines(img, dpi, lang, vocab):
            # đọc lại riêng dòng (psm 7): phải ra đúng nhãn, không thì bỏ
            again = " ".join(c[11].strip() for c in tsv(te.clean_scan(crop), dpi, lang, 7) if len(c) == 12 and c[11].strip())
            if ft.clean_text(again) == text:
                good.append((crop, text))
        return pdf, i, dpi, good

    out.mkdir(parents=True, exist_ok=True)
    texts, n = [], 0
    with ThreadPoolExecutor(8) as pool:
        for pdf, i, dpi, good in pool.map(one, jobs):
            tag = re.sub(r"[^A-Za-z0-9]+", "", pdf.stem)[:12]   # tesseract không mở được đường dẫn có chữ có dấu + f"_p{i + 1:03d}"
            for k, (crop, text) in enumerate(good):
                stem = f"{tag}_l{k:03d}"
                variants = [("src", te.clean_scan(crop) if dpi >= 200 else crop.convert("L"))]
                variants += [(f"d{j}",) + (degrade(crop, dpi, r)[0],) for j in range(2)]
                for suffix, im in variants:
                    im.save(out / f"{stem}_{suffix}.png")
                    (out / f"{stem}_{suffix}.gt.txt").write_text(text + "\n", encoding="utf-8")
                texts.append(text)
                n += 1
            print(f"  {pdf.name} trang {i + 1}: {len(good)} dong", flush=True)
    print(f"Dong that: {n} (x3 ban) -> {out}")
    return texts


# ----------------------------------------------------------------------------
# Dòng vẽ bằng phông chữ
# ----------------------------------------------------------------------------
def name_line(r: random.Random) -> str:
    name = " ".join([r.choice(SURNAMES)] + [r.choice(MIDDLES) for _ in range(r.choice([1, 1, 2]))] + [r.choice(GIVENS)])
    style = r.random()
    if style < 0.45:
        return f"{r.randint(1, 99)}. {name}"
    if style < 0.6:
        return f"{r.randint(1, 99):02d} {name}"
    if style < 0.75:
        return f"- {r.choice(['Ông', 'Bà', 'Đồng chí'])} {name}: {r.choice(['Trưởng đoàn', 'Thành viên', 'Ủy viên BCH', 'Phó Bí thư'])}"
    if style < 0.88:
        other = " ".join([r.choice(SURNAMES), r.choice(MIDDLES), r.choice(GIVENS)])
        return f"{r.randint(1, 40)}. {name} {r.randint(41, 90)}. {other}"
    return name


def render(text: str, font_file: str, px: int) -> Image.Image:
    font = ImageFont.truetype(font_file, px)
    left, top, right, bottom = font.getbbox(text)
    asc, desc = font.getmetrics()
    pad_x, pad_y = px // 3, px // 4
    img = Image.new("L", (right - left + 2 * pad_x, asc + desc + 2 * pad_y), 255)
    ImageDraw.Draw(img).text((pad_x - left, pad_y), text, font=font, fill=0)
    return img


def make_synth(texts: list[str], count: int, out: Path, r: random.Random, known: set[str]) -> None:
    out.mkdir(parents=True, exist_ok=True)
    fonts = [f for f, w in FONTS.items() for _ in range(w)]
    kinds = {}
    for k in range(count):
        roll = r.random()
        if roll < 0.35:
            text = name_line(r)
        elif roll < 0.45:
            text = r.choice(HEADINGS)
        elif texts:
            text = r.choice(texts)
            if r.random() < 0.15:
                text = text.upper()
        else:
            text = name_line(r)
        text = ft.clean_text(text)
        if ft.unknown_chars(text, known):
            continue
        size_pt = r.uniform(11.5, 14.5)
        img = render(text, r.choice(fonts), round(size_pt / 72 * 300))
        if r.random() < 0.15:
            im, kind = img, "src"                  # bản nét 300 dpi: để model không quên
        else:
            im, kind = degrade(img, 300, r)
        kinds[kind] = kinds.get(kind, 0) + 1
        im.save(out / f"s{k:05d}_{kind}.png")
        (out / f"s{k:05d}_{kind}.gt.txt").write_text(text + "\n", encoding="utf-8")
    print(f"Dong tong hop: {sum(kinds.values())} {kinds} -> {out}")


# ----------------------------------------------------------------------------
# Bộ tập trung: chữ có dấu mũ (â ê ô) KHÔNG dấu thanh và dạng có dấu thanh của chúng.
# Ở 150 dpi đen trắng, model hay đọc thừa dấu thanh: Quyên→Quyền, quân→quần, đông→đồng, chuyên→chuyển,
# Trâm→Trầm, tôi→tối, Rông→Rồng (đo trên 300 dòng vẽ: ~7% từ sai, gần hết là kiểu này).
# ----------------------------------------------------------------------------
CIRCUMFLEX = set("âêôÂÊÔ")
TONED = set("ấầẩẫậếềểễệốồổỗộẤẦẨẪẬẾỀỂỄỆỐỒỔỖỘ")


GIVENS_PLAIN = [g for g in GIVENS if set(g) & CIRCUMFLEX] + ["Đông", "Công", "Thông", "Ngân"]
GIVENS_TONED = [g for g in GIVENS if set(g) & TONED] + ["Đồng", "Hồng", "Tiến", "Hiếu", "Tuấn", "Kiều", "Huyền"]


def focus_syllables(vocab: set[str]) -> tuple[list[str], list[str]]:
    plain = sorted(w for w in vocab if set(w) & CIRCUMFLEX and len(w) <= 7)
    toned = sorted(w for w in vocab if set(w) & TONED and len(w) <= 7)
    return plain, toned


def focus_line(r: random.Random, texts: list[str], plain: list[str], toned: list[str]) -> str:
    roll = r.random()
    if roll < 0.4 and texts:          # câu thật có nhiều chữ mũ
        cands = [r.choice(texts) for _ in range(6)]
        return max(cands, key=lambda t: sum(ch in CIRCUMFLEX or ch in TONED for ch in t))
    if roll < 0.75:                    # họ tên: tên có chữ mũ KHÔNG dấu thanh và CÓ dấu thanh, ngang nhau
        pool = GIVENS_PLAIN if r.random() < 0.5 else GIVENS_TONED
        name = " ".join([r.choice(SURNAMES), r.choice(MIDDLES), r.choice(pool)])
        return f"{r.randint(1, 99)}. {name}" if r.random() < 0.6 else name
    # Ngang nhau giữa hai loại: bản đầu nghiêng về chữ không dấu thanh (6:4) khiến model bỏ nhầm dấu thanh
    # của chữ đúng (Đồng→Đông, Hiếu→Hiêu)
    words = [r.choice(plain if r.random() < 0.5 else toned) for _ in range(r.randint(3, 6))]
    if r.random() < 0.5:
        words[0] = words[0].capitalize()
    return " ".join(words)


def sharp300(img: Image.Image, r: random.Random) -> tuple[Image.Image, str]:
    """Bản quét NÉT 300 dpi như app thấy (để model chung không quên chữ lớn, nét đậm): đen trắng 1 bit hoặc xám."""
    g = img.convert("L")
    if r.random() < 0.3:
        g = g.rotate(r.uniform(-0.6, 0.6), resample=Image.BICUBIC, expand=False, fillcolor=255)
    if r.random() < 0.25:
        g = g.filter(ImageFilter.MinFilter(3))
    if r.random() < 0.6:
        g = g.filter(ImageFilter.GaussianBlur(r.uniform(0.4, 1.0)))
        t = r.randint(120, 190)
        return g.point(lambda v: 255 if v > t else 0), "bw300"
    return g.filter(ImageFilter.GaussianBlur(r.uniform(0.0, 0.8))), "gray300"


def make_focus(texts: list[str], count: int, out: Path, r: random.Random, known: set[str],
               sharp: bool = False) -> None:
    out.mkdir(parents=True, exist_ok=True)
    plain, toned = focus_syllables(known_syllables())
    fonts = ["times.ttf"] * 6 + ["timesbd.ttf"] * 2 + ["timesi.ttf", "arial.ttf"]
    n = 0
    for k in range(count):
        text = ft.clean_text(focus_line(r, texts, plain, toned))
        if ft.unknown_chars(text, known):
            continue
        img = render(text, r.choice(fonts), round(r.uniform(11.5, 14.5) / 72 * 300))
        im, kind = sharp300(img, r) if sharp else degrade(img, 300, r)
        im.save(out / f"m{k:05d}_{kind}.png")
        (out / f"m{k:05d}_{kind}.gt.txt").write_text(text + "\n", encoding="utf-8")
        n += 1
    print(f"Dong tap trung chu mu{' (net 300 dpi)' if sharp else ''}: {n} -> {out}")


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("pdfs", nargs="*", help="PDF quét nét (>= 200 dpi) để cắt dòng thật")
    ap.add_argument("--synth", type=int, default=5000)
    ap.add_argument("--seed", type=int, default=5)
    ap.add_argument("--model", default="vie_agri", help="model đọc nhãn cho dòng thật")
    ap.add_argument("--focus", type=int, default=6000, help="số dòng bộ tập trung chữ có dấu mũ")
    ap.add_argument("--sharp", type=int, default=0,
                    help="số dòng tập trung chữ mũ ở 300 dpi NÉT (cho model chung cả bản quét thô lẫn nét)")
    ap.add_argument("--only-focus", action="store_true",
                    help="chỉ sinh bộ tập trung, lấy câu từ scan150_real đã cắt trước đó")
    a = ap.parse_args()
    r = random.Random(a.seed)
    if a.only_focus:
        texts = sorted({p.read_text(encoding="utf-8").strip() for p in (DATA / "scan150_real").glob("*_src.gt.txt")})
    else:
        texts = cut_real([Path(p) for p in a.pdfs], a.model, DATA / "scan150_real", r)
        make_synth(texts, a.synth, DATA / "scan150_synth", r, ft.charset())
    make_focus(texts, a.focus, DATA / "scan150_mu", random.Random(a.seed + 1000), ft.charset())
    if a.sharp:   # model chung cho cả bản quét thô lẫn nét: thêm cùng loại dòng ở 300 dpi nét
        make_focus(texts, a.sharp, DATA / "scan300_mu", random.Random(a.seed + 2000), ft.charset(), sharp=True)


if __name__ == "__main__":
    main()
