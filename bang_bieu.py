"""Tìm bảng KẺ KHUNG trên ảnh trang và dựng lại thành bảng (bản Python của OcrCore/BangBieu.cs).

Tesseract chỉ đọc chữ: bảng ra thành các dòng chữ trộn cột. Ở đây:
1. Tìm đường kẻ: các đoạn đen liền dài (ngang và dọc) trên ảnh, vẽ lên một ảnh mặt nạ thu nhỏ.
2. Mỗi cụm đường kẻ liền nhau là một bảng ứng viên; các vùng trắng được đường kẻ bao kín (không chạm mép cụm) là
   các ô. Ô gộp (gộp cột, gộp hàng) tự ra đúng vì là một vùng trắng lớn. Cần ít nhất 2 ô.
3. Đường biên cột / hàng = gom mép trái-phải / trên-dưới của các ô (gom liên kết đơn, chịu được trang hơi nghiêng);
   mỗi ô biết hàng, cột, số cột / hàng nó chiếm.
4. Tesseract đọc cả trang như khi không dựng bảng (KHÔNG xoá kẻ: đã thử, bố cục trang đổi làm Tesseract đọc sai
   chữ khác, độ tin cậy đổi theo), rồi gán từng từ vào ô theo vị trí (tâm từ). Chữ rác do kẻ sinh ra ("|", "1", "]"
   nằm trên đường kẻ) bị bỏ; ô trống được đọc lại riêng (fill_empty).
5. Bảng thiếu kẻ hàng (kẻ hàng quá mờ, cả cột nhiều bản ghi dồn vào một ô – nhận ra khi một ô có từ 3 dòng chỉ
   toàn số) bị bỏ: trang ra dòng chữ như cũ.

Bảng ghi vào văn bản trang dạng markdown, mỗi hàng một dòng "| ô | ô |":
- dòng phân cách "|---|------|" mang độ rộng cột (số gạch ~ độ rộng / 2 mm). Đứng SAU hàng đầu = hàng đầu là tiêu đề
  (in đậm, như markdown); đứng TRƯỚC hàng đầu = chỉ mang độ rộng cột.
- ô bị gộp vào ô bên trái ghi "<<", gộp vào ô phía trên ghi "^^" (docx_export dựng lại ô gộp trong Word).
Bảng không kẻ khung (chỉ thẳng hàng bằng khoảng trắng) không nhận ra – vẫn ra dòng chữ như trước.

Chỉ dùng Pillow (bản cài đặt không kèm numpy).
"""
from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from typing import Optional

from PIL import Image, ImageChops, ImageFilter

MERGE_LEFT, MERGE_UP = "<<", "^^"
_ON = re.compile(rb"[^\x00]+")
_OFF = re.compile(rb"\x00+")
_NUMERIC = re.compile(r"^[\d\s.,%()/+\-–:]*$")
_ITEM = re.compile(r"^([-–+•]\s|\d{1,2}[.)]\s|[a-zđ][.)]\s)")
_LINE_JUNK = re.compile(r"^[|\[\]!lI1/\\]{1,3}$")       # chữ Tesseract đọc ra từ đường kẻ


@dataclass
class Cell:
    r: int
    c: int
    rs: int
    cs: int
    box: tuple[int, int, int, int]          # vùng trong ô (điểm ảnh của trang): trái, trên, phải, dưới


@dataclass
class Table:
    box: tuple[int, int, int, int]          # khung bảng
    cols: list[int]                         # vị trí các đường biên cột (điểm ảnh, ncols + 1 giá trị)
    rows: list[int]                         # vị trí các đường biên hàng (nrows + 1 giá trị)
    cells: list[Cell] = field(default_factory=list)
    dpi: float = 300                        # để đổi độ rộng cột ra mm

    @property
    def nrows(self) -> int:
        return len(self.rows) - 1

    @property
    def ncols(self) -> int:
        return len(self.cols) - 1

    def scaled(self, f: float) -> "Table":
        s = lambda v: int(round(v * f))  # noqa: E731
        sb = lambda b: tuple(s(v) for v in b)  # noqa: E731
        return Table(sb(self.box), [s(v) for v in self.cols], [s(v) for v in self.rows],
                     [Cell(c.r, c.c, c.rs, c.cs, sb(c.box)) for c in self.cells], self.dpi * f)


# ----------------------------------------------------------------------------
# Tìm bảng
# ----------------------------------------------------------------------------
def _long_runs(data: bytes, w: int, h: int, min_len: int, gap: int):
    """(dòng, đầu, cuối) các đoạn kẻ theo từng hàng của ảnh: đoạn đen (255) dài từ min_len điểm ảnh, cho phép khe
    hở trắng tới gap điểm ảnh (kẻ in mờ / quét đứt nét) nếu nét đen chiếm từ 75% trở lên – hàng dấu chấm «……»,
    dòng chữ thì không đạt."""
    pat = re.compile(rb"\xff+(?:\x00{1,%d}\xff+)*" % gap)
    probe = b"\xff" * max(min_len // 6, 3)
    for y in range(h):
        row = data[y * w:(y + 1) * w]
        if row.find(probe) < 0:
            continue
        for m in pat.finditer(row):
            a, b = m.start(), m.end()
            if b - a >= min_len and row.count(b"\xff", a, b) >= 0.75 * (b - a):
                yield y, a, b


def _bridge(img: Image.Image, gap: int, seg: int) -> Image.Image:
    """Nối các đoạn kẻ cùng hàng (ảnh mặt nạ) cách nhau không quá gap điểm ảnh – kẻ quét đứt quãng dài."""
    w, h = img.size
    data = bytearray(img.tobytes())
    pat = re.compile(rb"\xff{%d,}" % seg)
    for y in range(h):
        row = bytes(data[y * w:(y + 1) * w])
        prev_end = None
        for m in pat.finditer(row):
            if prev_end is not None and 0 < m.start() - prev_end <= gap:
                data[y * w + prev_end:y * w + m.start()] = b"\xff" * (m.start() - prev_end)
            prev_end = m.end()
    return Image.frombytes("L", (w, h), bytes(data))


def _snap(img: Image.Image, other: Image.Image, d: int) -> Image.Image:
    """Kéo dài hai đầu mỗi đoạn kẻ (theo hàng) tới điểm kẻ của ảnh other (cùng chiều, kẻ vuông góc) gần nhất trong
    khoảng d điểm ảnh, xét hàng đó và hai hàng kề."""
    w, h = img.size
    data = bytearray(img.tobytes())
    oth = other.tobytes()
    pat = re.compile(rb"\xff+")
    for y in range(h):
        row = bytes(data[y * w:(y + 1) * w])
        for m in pat.finditer(row):
            a, b = m.start(), m.end()
            if b - a < 2 * d:
                continue
            for yy in (y, y - 1, y + 1):
                if not 0 <= yy < h:
                    continue
                seg = oth[yy * w + b:yy * w + min(b + d, w)]
                k = seg.find(b"\xff")
                if k > 0:
                    data[y * w + b:y * w + b + k + 1] = b"\xff" * (k + 1)
                    break
            for yy in (y, y - 1, y + 1):
                if not 0 <= yy < h:
                    continue
                seg = oth[yy * w + max(a - d, 0):yy * w + a]
                k = seg.rfind(b"\xff")
                if 0 <= k < len(seg) - 1:
                    start = max(a - d, 0) + k
                    data[y * w + start:y * w + a] = b"\xff" * (a - start)
                    break
    return Image.frombytes("L", (w, h), bytes(data))


def _components(mask: bytes, w: int, box: tuple[int, int, int, int], on: bool):
    """Thành phần liên thông (4 hướng) của điểm bật (on) hoặc tắt trong vùng box của mặt nạ, ghép theo đoạn liền
    từng hàng. Trả về [(trái, trên, phải, dưới, số điểm)], phải/dưới không tính."""
    x0, y0, x1, y1 = box
    pat = _ON if on else _OFF
    parent: list[int] = []
    runs: list[tuple[int, int, int]] = []

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    prev: list[int] = []
    for y in range(y0, y1):
        row = mask[y * w + x0:y * w + x1]
        cur = []
        j = 0
        for m in pat.finditer(row):
            a, b = m.start() + x0, m.end() + x0
            i = len(runs)
            runs.append((y, a, b))
            parent.append(i)
            while j < len(prev) and runs[prev[j]][2] <= a:
                j += 1
            k = j
            while k < len(prev) and runs[prev[k]][1] < b:
                ra, rb_ = find(i), find(prev[k])
                if ra != rb_:
                    parent[max(ra, rb_)] = min(ra, rb_)
                k += 1
            cur.append(i)
        prev = cur
    comps: dict[int, list[int]] = {}
    for i, (y, a, b) in enumerate(runs):
        r = find(i)
        c = comps.get(r)
        if c is None:
            comps[r] = [a, y, b, y + 1, b - a]
        else:
            c[0], c[1], c[2], c[3] = min(c[0], a), min(c[1], y), max(c[2], b), max(c[3], y + 1)
            c[4] += b - a
    return [tuple(c) for c in comps.values()]


def _cluster(values: list[float], tol: float) -> list[list[float]]:
    """Gom liên kết đơn các giá trị gần nhau (cách nhau không quá tol)."""
    out: list[list[float]] = []
    for v in sorted(values):
        if out and v - out[-1][-1] <= tol:
            out[-1].append(v)
        else:
            out.append([v])
    return out


def _index(groups: list[list[float]], v: float) -> int:
    for i, g in enumerate(groups):
        if g[0] <= v <= g[-1]:
            return i
    return min(range(len(groups)), key=lambda i: min(abs(v - g) for g in groups[i]))


def detect(image: Image.Image, dpi: Optional[float] = None) -> list[Table]:
    """Các bảng kẻ khung trên ảnh trang (ảnh xám đã làm sạch hoặc ảnh gốc), theo thứ tự trên xuống."""
    gray = image.convert("L")
    W, H = gray.size
    dpi = dpi or 300
    f = max(1, int(round(dpi / 100)))              # mặt nạ thu nhỏ f lần (~100 điểm/inch)
    w, h = (W + f - 1) // f, (H + f - 1) // f
    black = gray.point(lambda v: 255 if v < 150 else 0)
    min_len = max(int(dpi * 0.3), 30)              # kẻ ngang: dài hơn nét ngang của mọi cỡ chữ thường dùng
    min_len_v = max(int(dpi * 0.25), 20)           # kẻ dọc: dài hơn nét đứng chữ in đậm cỡ lớn («T», «1»); nét chữ
    gap = max(int(dpi * 0.04), 2)                  # ~1/3 mm
    hmask = bytearray(w * h)                       # lẻ loi không chạm kẻ ngang thì không tạo thành ô
    for y, a, b in _long_runs(black.tobytes(), W, H, min_len, gap):      # kẻ ngang
        hmask[(y // f) * w + a // f:(y // f) * w + (b - 1) // f + 1] = b"\xff" * ((b - 1) // f - a // f + 1)
    vmask = bytearray(w * h)                       # kẻ dọc, lưu theo ảnh đã xoay (hàng = cột của trang)
    for x, a, b in _long_runs(black.transpose(Image.Transpose.TRANSPOSE).tobytes(), H, W, min_len_v, gap):
        vmask[(x // f) * h + a // f:(x // f) * h + (b - 1) // f + 1] = b"\xff" * ((b - 1) // f - a // f + 1)
    if not any(hmask) or not any(vmask):
        return []
    T = Image.Transpose.TRANSPOSE
    bridge, snap = max(int(dpi * 0.5 / f), 4), max(int(dpi * 0.1 / f), 3)
    hl = _bridge(Image.frombytes("L", (w, h), bytes(hmask)), bridge, max(int(dpi * 0.3 / f), 4))   # kẻ đứt quãng
    vl = _bridge(Image.frombytes("L", (h, w), bytes(vmask)), bridge, max(int(dpi * 0.2 / f), 4))   # (nét chữ ngắn:
    hl2 = _snap(hl, vl.transpose(T), snap)                                                         #  không nối)
    vl = _snap(vl, hl.transpose(T), snap)          # đầu kẻ dừng sát kẻ vuông góc: kéo cho chạm (ô khép kín)
    lines = ImageChops.lighter(hl2, vl.transpose(T))
    closed = lines.filter(ImageFilter.MaxFilter(5)).tobytes()           # nối chỗ kẻ đứt, góc hở
    tol = max(3.0, dpi * 0.08 / f)                                      # ~2 mm
    tables: list[Table] = []
    for (bx0, by0, bx1, by1, _n) in _components(closed, w, (0, 0, w, h), on=True):
        if bx1 - bx0 < dpi * 0.8 / f or by1 - by0 < dpi * 0.25 / f:
            continue
        cells = []
        for (cx0, cy0, cx1, cy1, area) in _components(closed, w, (bx0, by0, bx1, by1), on=False):
            if cx0 == bx0 or cy0 == by0 or cx1 == bx1 or cy1 == by1:      # chạm mép cụm: ngoài bảng
                continue
            if cx1 - cx0 < 3 or cy1 - cy0 < 3:
                continue
            cells.append((cx0, cy0, cx1, cy1))
        if len(cells) < 2:
            continue
        if any((c[3] - c[1]) * f > 0.5 * H for c in cells):             # khung viền cả trang, không phải bảng
            continue
        colg = _cluster([v for c in cells for v in (c[0], c[2])], tol)
        rowg = _cluster([v for c in cells for v in (c[1], c[3])], tol)
        if len(colg) < 2 or len(rowg) < 2:
            continue
        ncols, nrows = len(colg) - 1, len(rowg) - 1
        if ncols < 2:                                  # khung một cột: con dấu «CÔNG VĂN ĐẾN», ô ghi chú
            continue
        # khung bảng = hợp các ô (cụm kẻ còn dính nét chữ dòng trên / dưới)
        ux0, uy0 = min(c[0] for c in cells), min(c[1] for c in cells)
        ux1, uy1 = max(c[2] for c in cells), max(c[3] for c in cells)
        area = sum((c[2] - c[0]) * (c[3] - c[1]) for c in cells)
        if area < 0.6 * (ux1 - ux0) * (uy1 - uy0):    # nhiều ô không khép kín (kẻ đứt): để nguyên dòng chữ
            continue
        if (ux1 - ux0) * f < 2.5 * dpi and nrows <= 3:  # khung nhỏ: con dấu đến có chữ viết tay vắt qua
            continue
        cols = [int(round(sum(g) / len(g) * f)) for g in colg]
        rows = [int(round(sum(g) / len(g) * f)) for g in rowg]
        taken = [[False] * ncols for _ in range(nrows)]
        out = []
        for (cx0, cy0, cx1, cy1) in sorted(cells, key=lambda c: (c[1], c[0])):
            c0, c1 = _index(colg, cx0), _index(colg, cx1)
            r0, r1 = _index(rowg, cy0), _index(rowg, cy1)
            if c1 <= c0 or r1 <= r0 or any(taken[r][c] for r in range(r0, r1) for c in range(c0, c1)):
                continue
            for r in range(r0, r1):
                for c in range(c0, c1):
                    taken[r][c] = True
            out.append(Cell(r0, c0, r1 - r0, c1 - c0, (cx0 * f, cy0 * f, cx1 * f, cy1 * f)))
        if sum(map(sum, taken)) < 0.7 * nrows * ncols:  # lưới phần lớn không khớp ô thật: kẻ quá mờ / quá dày
            continue
        for r in range(nrows):                         # ô không nhận ra (kẻ đứt quá nhiều): ô trống
            for c in range(ncols):
                if not taken[r][c]:
                    out.append(Cell(r, c, 1, 1, (cols[c], rows[r], cols[c + 1], rows[r + 1])))
        out.sort(key=lambda c: (c.r, c.c))
        pad = 3
        box = (max(ux0 - pad, 0) * f, max(uy0 - pad, 0) * f, min((ux1 + pad) * f, W), min((uy1 + pad) * f, H))
        tables.append(Table(box, cols, rows, out, dpi))
    tables.sort(key=lambda t: (t.box[1], t.box[0]))
    return tables


# ----------------------------------------------------------------------------
# Gán chữ vào ô, viết bảng dạng markdown
# ----------------------------------------------------------------------------
def _cell_of(t: Table, cx: float, cy: float) -> Optional[Cell]:
    best, dist = None, None
    for c in t.cells:
        x0, y0, x1, y1 = c.box
        d = max(x0 - cx, 0, cx - x1) + max(y0 - cy, 0, cy - y1)
        if dist is None or d < dist:
            best, dist = c, d
    return best


def _inside(box, cx, cy, pad=0) -> bool:
    return box[0] - pad <= cx <= box[2] + pad and box[1] - pad <= cy <= box[3] + pad


def page_text_parts(tables: list[Table], words: list[tuple], image: Optional[Image.Image] = None,
                    ocr_strip=None) -> tuple[dict, list[list[str]]]:
    """(từ nào thuộc bảng nào: {chỉ số từ: chỉ số bảng}, các dòng markdown của từng bảng).
    ocr_strip(ảnh) -> các từ: đọc lại các ô còn trống (xem fill_empty)."""
    tables = [copy.deepcopy(t) for t in tables]       # split_rows sửa ô: không đụng bảng dùng chung (đọc kỹ chạy song song)
    owner = assign(tables, words)
    for ti, t in enumerate(tables):
        split_rows(t, ti, words, owner)
    texts, lines = cell_texts(tables, words, owner)
    bad = {ti for ti in range(len(tables)) if any(n >= 3 for n in lines[ti].values())}
    if bad:                                           # bảng thiếu kẻ hàng: các từ của nó ra dòng chữ như cũ
        owner = {i: v for i, v in owner.items() if v[0] not in bad}
        keep = [ti for ti in range(len(tables)) if ti not in bad]
        tables = [tables[ti] for ti in keep]
        texts = [texts[ti] for ti in keep]
        renum = {old: new for new, old in enumerate(keep)}
        owner = {i: (renum[ti], c) for i, (ti, c) in owner.items()}
    if image is not None and ocr_strip is not None:
        fill_empty(tables, texts, image, ocr_strip)
    return {i: ti for i, (ti, _c) in owner.items()}, [markdown(t, texts[i]) for i, t in enumerate(tables)]


def fill_empty(tables: list[Table], texts: list[dict], image: Image.Image, ocr_strip) -> None:
    """Đọc lại các ô trống. Khi đọc cả trang, Tesseract hay bỏ chữ đứng một mình trong ô (số thứ tự "2", "3" sau khi
    xoá kẻ trông như vết bẩn). Các ô trống được cắt ra, xếp chồng thành một dải ảnh (cách nhau một khoảng trắng)
    rồi đọc MỘT lần theo chế độ khối chữ; từ nào nằm trong khoảng của ô nào thì là chữ của ô đó."""
    gray = image.convert("L")
    crops = []
    for ti, t in enumerate(tables):
        for c in t.cells:
            if texts[ti].get(id(c)):
                continue
            x0, y0, x1, y1 = c.box
            if x1 - x0 < 8 or y1 - y0 < 8:
                continue
            crop = gray.crop((x0 + 2, y0 + 2, x1 - 2, y1 - 2))
            if crop.point(lambda v: 255 if v < 128 else 0).getbbox() is None:      # ô trắng thật
                continue
            crops.append((ti, c, crop))
    if not crops:
        return
    gap = max(cr.height for _, _, cr in crops) // 2 + 20
    width = max(cr.width for _, _, cr in crops) + 40
    height = sum(cr.height + gap for _, _, cr in crops) + gap
    strip = Image.new("L", (width, height), 255)
    spans = []
    y = gap
    for ti, c, cr in crops:
        strip.paste(cr, (20, y))
        spans.append((y, y + cr.height, ti, c))
        y += cr.height + gap
    found: dict = {}
    for (l, tp, r, b, txt, key) in ocr_strip(strip):
        cy = (tp + b) / 2
        for (a, z, ti, c) in spans:
            if a - gap / 2 <= cy <= z + gap / 2:
                found.setdefault((ti, id(c)), []).append((tp, l, txt))
                break
    for (ti, cid), ws in found.items():
        texts[ti][cid] = " ".join(w[2] for w in sorted(ws)).replace("|", "/").strip()


def split_rows(t: Table, ti: int, words: list[tuple], owner: dict) -> None:
    """Tách ô gộp nhiều hàng mà thật ra là kẻ hàng in mờ / mất (cột STT "04 05" dồn một ô): tách ở đường biên hàng
    nếu chữ hai bên là hai khối rời (cách nhau từ một chiều cao từ trở lên) và không từ nào vắt qua biên. Ô gộp thật
    (chữ ở giữa ô, hay nhiều dòng sát nhau) giữ nguyên."""
    new_cells = []
    for c in t.cells:
        if c.rs < 2:
            new_cells.append(c)
            continue
        ids = [i for i, (tj, cc) in owner.items() if tj == ti and cc is c]
        ws = [words[i] for i in ids]
        cuts = []
        if ws:
            hgt = sorted(w[3] - w[1] for w in ws)[len(ws) // 2]
            for r in range(c.r + 1, c.r + c.rs):
                b = t.rows[r]
                above = [w for w in ws if (w[1] + w[3]) / 2 < b]
                below = [w for w in ws if (w[1] + w[3]) / 2 >= b]
                if above and below and not any(w[1] < b < w[3] for w in ws) \
                        and min(w[1] for w in below) - max(w[3] for w in above) >= hgt:
                    cuts.append(r)
        if not cuts:
            new_cells.append(c)
            continue
        bounds = [c.r] + cuts + [c.r + c.rs]
        pieces = []
        for k in range(len(bounds) - 1):
            r0, r1 = bounds[k], bounds[k + 1]
            y0 = c.box[1] if r0 == c.r else t.rows[r0]
            y1 = c.box[3] if r1 == c.r + c.rs else t.rows[r1]
            pieces.append(Cell(r0, c.c, r1 - r0, c.cs, (c.box[0], y0, c.box[2], y1)))
        for i in ids:
            cy = (words[i][1] + words[i][3]) / 2
            owner[i] = (ti, next((p for p in pieces if cy < t.rows[p.r + p.rs] or p is pieces[-1]), pieces[-1]))
        new_cells.extend(pieces)
    t.cells = sorted(new_cells, key=lambda c: (c.r, c.c))


def assign(tables: list[Table], words: list[tuple]) -> dict:
    """words: [(trái, trên, phải, dưới, chữ, khoá dòng)] theo thứ tự Tesseract. Trả về {id(từ): (bảng, ô)}
    cho các từ nằm trong bảng; chữ của ô ghép theo dòng (trên xuống), trong dòng theo trái sang phải."""
    owner = {}
    for i, (l, tp, r, b, _txt, _key) in enumerate(words):
        cx, cy = (l + r) / 2, (tp + b) / 2
        for ti, t in enumerate(tables):
            if _inside(t.box, cx, cy, pad=4):
                owner[i] = (ti, _cell_of(t, cx, cy))
                break
    return owner


def cell_texts(tables: list[Table], words: list[tuple], owner: dict) -> tuple[list[dict], list[dict]]:
    """(chữ của từng ô, số dòng chỉ toàn số của từng ô) – theo id(ô). Chữ rác do đường kẻ sinh ra bị bỏ."""
    texts = [dict() for _ in tables]
    numeric = [dict() for _ in tables]
    groups: dict = {}
    for i, (ti, cell) in owner.items():
        groups.setdefault((ti, id(cell)), (cell, []))[1].append(words[i])
    for (ti, _), (cell, ws) in groups.items():
        x0, y0, x1, y1 = cell.box
        ws = [w for w in ws if not (_LINE_JUNK.match(w[4]) and not (x0 <= (w[0] + w[2]) / 2 <= x1))]
        lines: dict = {}
        for w in ws:
            lines.setdefault(w[5], []).append(w)
        ordered = sorted(lines.values(), key=lambda ln: min(w[1] for w in ln))
        # dòng Tesseract nối ngang qua ô cũng được tách theo ô nhờ gán từng từ; trong ô xếp trái sang phải
        texts_ln = [" ".join(w[4] for w in sorted(ln, key=lambda w: w[0])) for ln in ordered]
        # dòng gạch đầu dòng / đánh số trong ô giữ xuống dòng (<br>), các dòng khác nối thành một đoạn
        text = "".join((("<br>" if _ITEM.match(t) else " ") if k else "") + t for k, t in enumerate(texts_ln))
        texts[ti][id(cell)] = text.replace("|", "/").strip()
        numeric[ti][id(cell)] = sum(1 for t in texts_ln if re.search(r"\d", t) and _NUMERIC.match(t))
    return texts, numeric


def markdown(t: Table, texts: dict) -> list[str]:
    grid = [[""] * t.ncols for _ in range(t.nrows)]
    for c in t.cells:
        for r in range(c.r, c.r + c.rs):
            for k in range(c.c, c.c + c.cs):
                grid[r][k] = MERGE_UP if r > c.r else MERGE_LEFT if k > c.c else ""
        grid[c.r][c.c] = texts.get(id(c), "")
    mm = [(t.cols[k + 1] - t.cols[k]) / t.dpi * 25.4 for k in range(t.ncols)]
    sep = "|" + "|".join("-" * max(3, int(round(v / 2))) for v in mm) + "|"
    rows = ["| " + " | ".join(row) + " |" for row in grid]
    first = [x for x in grid[0] if x not in (MERGE_LEFT, MERGE_UP)]
    filled = [x for x in first if x]
    header = t.nrows >= 2 and len(filled) * 2 >= len(first) and not any(_NUMERIC.match(x) for x in filled)
    return [rows[0], sep] + rows[1:] if header else [sep] + rows
