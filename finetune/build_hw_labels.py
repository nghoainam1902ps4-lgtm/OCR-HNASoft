"""Biến các ảnh cắt của cut_hw_fields.py (data/hw_that) thành dữ liệu huấn luyện có nhãn.

  build_hw_labels.py prep            loại ảnh trùng, tách dòng "Số" khỏi phần ngày bên phải, TỰ gán nhãn số văn bản
                                     (số lấy từ TÊN FILE, hậu tố đối chiếu với OCR), chia tập kiểm tra THEO VĂN BẢN,
                                     sinh danh sách ngày cần xem (work/hw_review/todo.tsv + sheet_NN.png)
  build_hw_labels.py apply FILE.tsv  ghi nhãn ngày đã xem (id <TAB> nhãn, nhãn rỗng/BO = bỏ) -> .gt.txt

Không ghi .gt.txt cho dòng chưa có nhãn chắc chắn (ft.py lstmf bỏ qua ảnh không có .gt.txt).
"""
import hashlib
import re
import sys
import unicodedata
from pathlib import Path

from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(ROOT))
import tesseract_engine as te  # noqa: E402
from cut_hw_fields import name_number  # noqa: E402

import os
D = Path(os.environ.get("HW_DIR", HERE / "data" / "hw_that"))
REVIEW = Path(os.environ.get("HW_REVIEW", HERE / "work" / "hw_review"))
TEST_RATIO = 0.2


def fold(s: str) -> str:
    s = unicodedata.normalize("NFD", s.replace("Đ", "D").replace("đ", "d"))
    return re.sub(r"[^0-9a-z]+", "", "".join(c for c in s if unicodedata.category(c) != "Mn").lower())


def lev(a: str, b: str) -> int:
    prev = list(range(len(b) + 1))
    for i, x in enumerate(a, 1):
        cur = [i]
        for j, y in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[-1] + 1, prev[j - 1] + (x != y)))
        prev = cur
    return prev[-1]


def doc_key(pdf: str) -> str:
    """Các bản sao của một văn bản ('X (1).pdf', 'X_1.pdf') về cùng một khoá — để không rơi vào cả train lẫn test."""
    stem = re.sub(r"\(\d+\)|\s+|_\d+$", "", Path(pdf).stem)
    return fold(stem)


def is_test(key: str) -> bool:
    return int(hashlib.md5(key.encode()).hexdigest(), 16) % 100 < TEST_RATIO * 100


def split_left(img: Image.Image, k: float = 3.2) -> tuple[Image.Image, Image.Image | None]:
    """Tách ảnh một dòng thành (mảnh trái, mảnh phải) tại khoảng trắng dọc lớn đầu tiên (>= k lần cao chữ)."""
    g = img.convert("L")
    ink = g.point(lambda v: 255 if v < 150 else 0)
    bb = ink.getbbox()
    if not bb:
        return img, None
    hh = bb[3] - bb[1]
    cols = ink.resize((ink.width, 1), Image.BOX).point(lambda v: 255 if v > 0 else 0).tobytes()
    gap, start = 0, bb[0]
    for x in range(bb[0], bb[2]):
        if cols[x]:
            if gap >= k * hh and start > 0.12 * img.width:
                return (img.crop((0, 0, min(img.width, start + int(0.4 * hh)), img.height)),
                        img.crop((max(0, x - int(0.4 * hh)), 0, img.width, img.height)))
            gap, start = 0, x + 1
        else:
            gap += 1
    return img, None


def trim_stamp(img: Image.Image) -> Image.Image:
    """Nếu dòng nằm trong khung (có cạnh dọc dài ở nửa phải) thì cắt ngay sau cạnh đó."""
    ink = img.convert("L").point(lambda v: 255 if v < 150 else 0)
    cols = ink.resize((ink.width, 1), Image.BOX).tobytes()          # trung bình = tỉ lệ mực / 255 của cột
    need = 0.55 * 255
    xs = [x for x in range(int(0.5 * img.width), img.width) if cols[x] >= need]
    if not xs:
        return img
    x = max(xs)
    return img.crop((0, 0, min(img.width, x + 6), img.height))


def label_so(ocr: str, pdf: str) -> str | None:
    """Nhãn 'Số: <số từ tên file> /<hậu tố>' nếu OCR khớp tên file; ngược lại None (cần xem)."""
    num, suf = name_number(Path(pdf))
    if not num or "/" not in ocr:
        return None
    left, right = ocr.split("/", 1)
    m = re.search(r"S\S?\s*[:;.]\s*(.*)$", left.strip() if False else left, re.I)
    if not m:
        return None
    ocr_num = re.sub(r"\s+", "", m.group(1))
    if lev(fold(ocr_num), fold(num)) > max(2, len(num) - 1):
        return None
    right = right.strip()
    if suf:
        if lev(fold(right), fold(suf)) > 2:
            return None
        alnum = r"[0-9A-Za-zÀ-ỹĐđ]"
        f_chars, o_chars = re.findall(alnum, suf), re.findall(alnum, right)
        seps = lambda s: re.sub(alnum, "", s)  # noqa: E731
        if len(f_chars) == len(o_chars) and seps(suf) == seps(right):
            # ưu tiên chữ OCR đọc (tên file hay bỏ dấu: HDTV vs HĐTV), chỉ thay chữ khác hẳn bằng chữ trong tên file
            it = iter(f_chars)
            right = "".join((lambda f: ch if fold(ch) == fold(f) else f)(next(it)) if re.match(alnum, ch) else ch
                            for ch in right)
        else:
            right = suf                      # OCR chèn/bỏ ký hiệu: dùng đúng hậu tố trong tên file
    sp1 = "" if re.search(r"[:;.]\S", left) else " "
    sp2 = " " if re.search(r"\s$", left) else ""
    return f"Số:{sp1}{num}{sp2}/{right}"


def trim_v(img: Image.Image, only_main: bool = False, lowest: bool = False) -> Image.Image:
    """Giữ dải mực chứa hàng giữa ảnh (dòng cần đọc); bỏ mảnh dòng trên/dưới bị cắt dính vào (chạm mép) và gạch ngang mảnh."""
    ink = img.convert("L").point(lambda v: 255 if v < 150 else 0)
    H = ink.height
    cols = ink.resize((ink.width, 1), Image.BOX).tobytes()
    border = [x for x in range(ink.width) if cols[x] >= 0.6 * 255]      # cạnh dọc của khung dấu "Công văn đến"
    framed = H >= 36 and any(x < 0.15 * ink.width for x in border) and any(x > 0.85 * ink.width for x in border)
    if framed:                                                           # bỏ cạnh khung để các dòng chữ tách dải
        dr = ImageDraw.Draw(ink)
        for x in border:
            dr.line([(x - 2, 0), (x + 2, 0), (x + 2, H), (x - 2, H)], fill=0, width=5)
            dr.rectangle((x - 2, 0, x + 2, H), fill=0)
    rows = ink.resize((1, H), Image.BOX).tobytes()
    bands, s0, gap, last = [], None, 0, 0
    for y in range(H):
        if rows[y] > 0:
            s0 = y if s0 is None else s0
            gap, last = 0, y
        elif s0 is not None:
            gap += 1
            if gap > max(2, H // 40):
                bands.append((s0, last))
                s0 = None
    if s0 is not None:
        bands.append((s0, last))
    if len(bands) <= 1:
        return img
    mid = H // 2
    main = min(bands, key=lambda b: 0 if b[0] <= mid <= b[1] else min(abs(b[0] - mid), abs(b[1] - mid)))
    if lowest:          # dấu "Công văn đến": dòng ngày là dải chữ THẤP NHẤT (không mảnh), phía trên là tiêu đề
        maxh = max(b[1] - b[0] + 1 for b in bands)
        main = [b for b in bands if (b[1] - b[0] + 1) >= 0.25 * maxh][-1]
    mh = main[1] - main[0] + 1
    keep = [main]
    for b in bands:
        if b is main or framed or only_main:      # trong khung chỉ lấy đúng dòng ngày (bỏ tiêu đề "CÔNG VĂN ĐẾN")
            continue
        touches = b[0] <= 1 or b[1] >= H - 2
        thin = (b[1] - b[0] + 1) <= max(3, 0.12 * mh)
        near = min(abs(b[0] - main[1]), abs(main[0] - b[1])) <= 0.5 * mh
        if not touches and not thin and near:
            keep.append(b)
    y0, y1 = min(b[0] for b in keep), max(b[1] for b in keep)
    return img.crop((0, max(0, y0 - 3), img.width, min(H, y1 + 4)))


def read_line(img: Image.Image) -> str:
    return te.ocr(img.convert("RGB"), psm=13, join_lines=False, lang=te.AGRI_LANG)


def prep() -> None:
    REVIEW.mkdir(parents=True, exist_ok=True)
    rows =[l.rstrip("\n").split("\t") for l in (D / "candidates.tsv").read_text(encoding="utf-8").splitlines()[1:]]
    seen, keep = set(), []
    for r in rows:                      # bỏ ảnh trùng (cùng văn bản chép nhiều lần)
        p = D / f"{r[0]}.png"
        if not p.is_file():
            continue
        h = hashlib.md5(Image.open(p).convert("L").tobytes()).hexdigest()
        if h in seen:
            continue
        seen.add(h)
        keep.append(r)
    print(f"{len(rows)} dong -> {len(keep)} sau khi bo trung")
    todo, test_stems, n_so = [], [], 0
    for r in keep:
        rid, pdf, kind, ocr = r[0], r[1], r[3], r[8]
        test = is_test(doc_key(pdf))
        img = Image.open(D / f"{rid}.png")
        gt, rp = D / f"{rid}.gt.txt", D / f"{rid}_r.png"
        if kind != "so" and re.search(r"^\W*S[ốôoóò6]\s*[:;.]", ocr, re.I):
            kind = "so"                  # dòng Số bị xếp nhầm vào nhóm ngày
        if kind == "so":
            if gt.is_file():             # đã gán nhãn ở lần chạy trước
                n_so += 1
                test_stems += [rid] if test else []
            else:
                cands = [(img, None)] if rp.is_file() else [split_left(trim_v(img, only_main=True), k) for k in (3.2, 2.4, 1.8, 1.4)] + [(img, None)]
                lab, text = None, ""
                for left, right in cands:
                    left = trim_v(left, only_main=True)
                    text = read_line(left)
                    lab = label_so(text, pdf)
                    if lab:
                        left.save(D / f"{rid}.png")
                        gt.write_text(lab + "\n", encoding="utf-8")
                        n_so += 1
                        test_stems += [rid] if test else []
                        if right is not None and right.width > 60:
                            right.save(rp)
                        break
                else:
                    todo.append((rid, pdf, text, test))      # không khớp tên file: xem ảnh
                    print(f"  [can xem] {rid}: OCR='{text}' ten file={name_number(Path(pdf))}")
            if rp.is_file():
                ri = trim_v(Image.open(rp), only_main=True)
                ri.save(rp)
                todo.append((f"{rid}_r", pdf, read_line(ri), test))
        else:
            img = trim_v(trim_stamp(img), only_main=True, lowest=bool(re.match(r"^\W{0,3}ng", ocr, re.I)))
            img.save(D / f"{rid}.png")
            if len(ocr.split()) <= 12:
                todo.append((rid, pdf, read_line(img), test))
    for rid, _, _, t in todo:
        if t:
            test_stems.append(rid)
    done = {l.split("|")[0].split("\t")[0] for f in REVIEW.glob("labels_*.txt")
            for l in f.read_text(encoding="utf-8").splitlines() if l.strip()}
    todo = [t for t in todo if t[0] not in done]          # tờ ảnh chỉ gồm dòng chưa gán nhãn
    # Dòng "Địa danh, ngày D tháng M năm Y": hai model KHÁC NHAU (vie_agri và vie gốc) cùng đọc y hệt nhau -> nhận luôn
    place_date = re.compile(r"^[^\d,]{2,30}, ngày \d{1,2} tháng \d{1,2} năm \d{4}$")
    rest, auto = [], []
    for rid, pdf, text, t in todo:
        other = te.ocr(Image.open(D / f"{rid}.png").convert("RGB"), psm=13, join_lines=False, lang="vie")
        if place_date.match(text.strip()) and fold(text) == fold(other):
            auto.append(f"{rid}|{text.strip()}")
        else:
            rest.append((rid, pdf, text, t))
    if auto:
        with open(REVIEW / "labels_auto.txt", "a", encoding="utf-8", newline="") as fh:
            fh.write("\n".join(auto) + "\n")
    print(f"tu nhan {len(auto)} dong dia danh-ngay thang (hai model doc giong nhau)")
    todo = rest
    (D / "eval_list.txt").write_text("\n".join(sorted(set(test_stems))) + "\n", encoding="utf-8")
    REVIEW.mkdir(parents=True, exist_ok=True)
    for old in REVIEW.glob("sheet_*.png"):
        old.unlink()
    with open(REVIEW / "todo.tsv", "w", encoding="utf-8", newline="") as fh:
        for rid, pdf, ocr, t in todo:
            fh.write(f"{rid}\t{pdf}\t{ocr}\n")
    per = 12
    for s0 in range(0, len(todo), per):
        ims = []
        for rid, _, ocr, _ in todo[s0:s0 + per]:
            im = Image.open(D / f"{rid}.png").convert("L")
            if im.width > 1280:
                im = im.resize((1280, max(1, int(im.height * 1280 / im.width))))
            c = Image.new("L", (1300, im.height + 22), 255)
            c.paste(im, (10, 20))
            ImageDraw.Draw(c).text((10, 2), f"{rid}   OCR: {ocr}", fill=70)
            ims.append(c)
        sheet = Image.new("L", (1300, sum(i.height for i in ims)), 255)
        y = 0
        for i in ims:
            sheet.paste(i, (0, y))
            y += i.height
        sheet.save(REVIEW / f"sheet_{s0 // per:03d}.png")
    print(f"so tu dong: {n_so}; can xem: {len(todo)} dong, {(len(todo) + per - 1) // per} to anh trong {REVIEW}; "
          f"tap kiem tra: {len(set(test_stems))} dong")


def bottom_line(im: Image.Image) -> Image.Image:
    """Dòng chữ THẤP NHẤT trong ảnh dấu "Công văn đến" (tiêu đề ở trên, hai dòng thường dính nhau, không có hàng trắng
    ở giữa): bỏ cạnh khung, lấy chỗ mật độ mực THẤP NHẤT ở phần giữa làm ranh giới, bỏ gạch viền đáy."""
    ink = im.convert("L").point(lambda v: 255 if v < 150 else 0)
    W, H = ink.size
    cols = ink.resize((W, 1), Image.BOX).tobytes()
    dr = ImageDraw.Draw(ink)
    for x in range(W):
        if cols[x] >= 0.5 * 255 or x < 0.03 * W or x > 0.97 * W:
            dr.rectangle((x - 1, 0, x + 1, H), fill=0)
    rows = ink.resize((1, H), Image.BOX).tobytes()
    d = [r / 255.0 for r in rows]
    sm = [sum(d[max(0, y - 1):y + 2]) / len(d[max(0, y - 1):y + 2]) for y in range(H)]
    lo, hi = int(0.2 * H), max(int(0.2 * H) + 2, int(0.7 * H))
    cut = min(range(lo, hi), key=lambda y: sm[y])
    end = H
    while end > cut + 4 and d[end - 1] >= 0.45:      # gạch viền đáy khung
        end -= 1
    while end > cut + 4 and d[end - 1] == 0:
        end -= 1
    return im.crop((0, max(0, cut - 1), W, min(H, end + 2)))


def apply(paths: list[Path]) -> None:
    """Mỗi dòng: id <TAB hoặc |> nhãn [<TAB hoặc |> b]. 'b' = chỉ lấy dòng chữ THẤP NHẤT (dấu có tiêu đề ở trên).
    Dòng đánh máy giống hệt nhau (địa danh, ngày…) chỉ giữ tối đa CAP dòng để không lấn át chữ viết tay."""
    cap, seen, n, skipped = 6, {}, 0, 0
    for path in paths:
        for line in path.read_text(encoding="utf-8").splitlines():
            c = line.split("\t" if "\t" in line else "|")
            if len(c) < 2 or not c[1].strip() or c[1].strip().upper() == "BO" or not (D / f"{c[0]}.png").is_file():
                continue
            label = c[1].strip()
            if not label.startswith(("Ngày", "Số")):
                seen[label] = seen.get(label, 0) + 1
                if seen[label] > cap:
                    skipped += 1
                    continue
            if len(c) > 2 and c[2].strip() == "b":
                full = D / f"{c[0]}.full.png"
                if not full.is_file():
                    Image.open(D / f"{c[0]}.png").save(full)
                bottom_line(Image.open(full)).save(D / f"{c[0]}.png")
            (D / f"{c[0]}.gt.txt").write_text(label + "\n", encoding="utf-8")
            n += 1
    # tập kiểm tra theo VĂN BẢN: mọi ảnh có nhãn của văn bản thuộc nhóm kiểm tra
    pdf_of = {l.split("\t")[0]: l.split("\t")[1]
              for l in (D / "candidates.tsv").read_text(encoding="utf-8").splitlines()[1:]}
    test = sorted(p.name[:-len(".gt.txt")] for p in D.glob("*.gt.txt")
                  if re.sub(r"_[sr]$", "", p.name[:-len(".gt.txt")]) in pdf_of
                  and is_test(doc_key(pdf_of[re.sub(r"_[sr]$", "", p.name[:-len(".gt.txt")])])))
    (D / "eval_list.txt").write_text("\n".join(test) + "\n", encoding="utf-8")
    total = len(list(D.glob("*.gt.txt")))
    print(f"Da ghi {n} nhan tu file ({skipped} dong danh may trung bi bo bot). Tong {total} dong co nhan, "
          f"{len(test)} dong thuoc van ban kiem tra.")


if __name__ == "__main__":
    if len(sys.argv) >= 2 and sys.argv[1] == "prep":
        prep()
    elif len(sys.argv) >= 3 and sys.argv[1] == "apply":
        apply([Path(a) for a in sys.argv[2:]])
    else:
        sys.exit(__doc__)
