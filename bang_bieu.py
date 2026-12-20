"""Tìm bảng KẺ KHUNG trên ảnh trang và dựng lại thành bảng (bản Python của OcrCore/BangBieu.cs).

Tesseract chỉ đọc chữ: bảng ra thành các dòng chữ trộn cột. Ở đây:
1. Tìm đường kẻ: các đoạn đen liền dài (ngang và dọc) trên ảnh, vẽ lên một ảnh mặt nạ thu nhỏ. Hai lượt: điểm ảnh
   tối (< LINE_DARK) và – cho kẻ mảnh in xám / quét nhạt – điểm ảnh xám (< LINE_GRAY), lượt này chỉ nhận nét mảnh,
   gần liền, dài từ GRAY_LEN hoặc nối liền kẻ đã có (_mark, _thin). Đoạn ngang ngắn đứng riêng (nét ngang chữ đậm
   «STT») không tính là kẻ.
2. Mỗi cụm đường kẻ liền nhau là một bảng ứng viên; các vùng trắng được đường kẻ bao kín (không chạm mép cụm) là
   các ô. Ô gộp (gộp cột, gộp hàng) tự ra đúng vì là một vùng trắng lớn. Cần ít nhất 2 ô. Bảng con nằm trọn trong
   ô bảng ngoài được ghép vào bảng ngoài; ô bao quanh bảng con tách thành các dải chữ trên / giữa / dưới (_bands).
3. Đường biên cột / hàng = gom mép trái-phải / trên-dưới của các ô (gom liên kết đơn, chịu được trang hơi nghiêng);
   mỗi ô biết hàng, cột, số cột / hàng nó chiếm. Nhóm chứa cả hai mép của một ô bị tách (_split_groups); cột / hàng
   không có ô thật nào bắt đầu (khe hẹp cạnh bảng con) bị bỏ (_drop_empty_lines).
4. Tesseract đọc cả trang như khi không dựng bảng (KHÔNG xoá kẻ: đã thử, bố cục trang đổi làm Tesseract đọc sai
   chữ khác, độ tin cậy đổi theo), rồi gán từng từ vào ô theo vị trí (tâm từ). Chữ rác do kẻ sinh ra ("|", "1", "]"
   nằm trên đường kẻ) bị bỏ; ô trống được đọc lại riêng (fill_empty).
5. Bảng thiếu kẻ hàng (kẻ hàng quá mờ, cả cột nhiều bản ghi dồn vào một ô – nhận ra khi một ô có từ 3 dòng chỉ
   toàn số) bị bỏ: trang ra dòng chữ như cũ.

Bảng ghi vào văn bản trang dạng markdown, mỗi hàng một dòng "| ô | ô |":
- dòng phân cách "|---|------|" mang độ rộng cột (số gạch ~ độ rộng / 2 mm). Đứng SAU hàng đầu = hàng đầu là tiêu đề
  (in đậm, như markdown); đứng TRƯỚC hàng đầu = chỉ mang độ rộng cột.
- ô bị gộp vào ô bên trái ghi "<<", gộp vào ô phía trên ghi "^^" (docx_export dựng lại ô gộp trong Word).
- ô ngoài có bảng con (_inner_frames, _mark_nested): các hàng, cột của bảng con nằm ngay trong lưới, hàng đầu của ô ngoài
  kẹp giữa hai dấu "▣"; ô ngoài kéo xuống bằng ô bên cạnh nó (docx_export.nest_regions). Word dựng thành bảng trong ô,
  Excel không có bảng trong ô nên giữ lưới chung.
Bảng không kẻ khung (chỉ thẳng hàng bằng khoảng trắng) không nhận ra – vẫn ra dòng chữ như trước.

Chỉ dùng Pillow (bản cài đặt không kèm numpy).
"""
from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from typing import Optional

from PIL import Image, ImageChops, ImageFilter

from docx_export import MERGE_LEFT, MERGE_UP, NEST, nest_regions

LINE_DARK = 150                         # điểm ảnh tối hơn mức này mới tính là nét kẻ
LINE_GRAY = 210                         # kẻ mảnh in xám / quét nhạt (tối 120-190): tính thêm, nhưng chỉ đoạn dài –
FAINT = 230                             # vết mực mờ nhất còn tính ở chỗ kẻ dọc bị đứt
GRAY_LEN = 0.6                          # (inch) ở ngưỡng này nét chữ đậm («STT») liền thành đoạn ngắn như kẻ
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
    nest: int = 0                           # > 0: thuộc ô ngoài có bảng con (bảng con và chữ trên, dưới nó), số thứ tự ô ngoài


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
                     [Cell(c.r, c.c, c.rs, c.cs, sb(c.box), c.nest) for c in self.cells], self.dpi * f)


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


def _thin(data: bytes, w: int, h: int, runs, t: int):
    """Chỉ giữ đoạn mảnh: hai hàng cách t điểm ảnh trên và dưới đều trắng quá nửa – kẻ mảnh thì vậy; dòng chữ in đậm
    (đoạn chạy giữa thân chữ) thì không."""
    for y, a, b in runs:
        if y - t >= 0 and y + t < h and data.count(b"\xff", (y - t) * w + a, (y - t) * w + b) < 0.5 * (b - a) \
                and data.count(b"\xff", (y + t) * w + a, (y + t) * w + b) < 0.5 * (b - a):
            yield y, a, b


def _touch(mask: bytearray, w: int, h: int, r: int, x0: int, x1: int, other: Optional[bytearray], ow: int,
           reach: int) -> bool:
    """Đoạn (hàng r, x0..x1 của mặt nạ w×h) nối liền kẻ cùng chiều (hàng kề, đầu cách không quá reach) hoặc cả hai
    đầu chạm kẻ vuông góc (other lưu theo ảnh xoay: other[x * ow + y]) – cạnh ô hẹp giữa hai kẻ dọc."""
    lo, hi = max(x0 - reach, 0), min(x1 + reach, w)
    if any(0 <= rr < h and mask.find(b"\xff", rr * w + lo, rr * w + hi) >= 0 for rr in (r - 1, r, r + 1)):
        return True
    if other is None:
        return False
    ys = range(max(r - 1, 0), min(r + 2, ow))

    def hit(xa, xb):
        return any(other[x * ow + y] for x in range(max(xa, 0), min(xb, w)) for y in ys)
    return hit(x0 - 2, x0 + 2) and hit(x1 - 2, x1 + 2)


def _mark(masks: list, dims: list, f: int, runs: list, alones: list, reach: int, perp: bool) -> None:
    """Ghi các đoạn kẻ (dòng, đầu, cuối – tọa độ ảnh gốc) vào hai mặt nạ thu nhỏ f lần: masks[0] kẻ ngang (w×h),
    masks[1] kẻ dọc theo ảnh xoay (h×w). Đoạn ngắn hơn alones[k] chỉ ghi khi nối liền kẻ đã có (_touch): kẻ quét
    nghiêng thành bậc thang nhiều đoạn ngắn, cạnh ô hẹp (perp: hai đầu chạm kẻ vuông góc) – vẫn nhận; nét ngang chữ
    đậm («STT») đứng riêng thì không."""
    pending = []
    for k in (0, 1):
        mw = dims[k][0]
        for y, a, b in runs[k]:
            r, x0, x1 = y // f, a // f, (b - 1) // f + 1
            if b - a >= alones[k]:
                masks[k][r * mw + x0:r * mw + x1] = b"\xff" * (x1 - x0)
            else:
                pending.append((k, r, x0, x1))
    while pending:
        rest = []
        for k, r, x0, x1 in pending:
            (mw, mh), o = dims[k], 1 - k
            if _touch(masks[k], mw, mh, r, x0, x1, masks[o] if perp else None, dims[o][0], reach):
                masks[k][r * mw + x0:r * mw + x1] = b"\xff" * (x1 - x0)
            else:
                rest.append((k, r, x0, x1))
        if len(rest) == len(pending):
            break
        pending = rest


def _thicken(img: Image.Image) -> Image.Image:
    """Mặt nạ kẻ (theo hàng) dày thêm một hàng mỗi bên: kẻ quét nghiêng lệch một hàng hai bên chỗ hở vẫn nối được
    (_bridge nối theo từng hàng). Chỉ dùng để tìm chỗ nối – mặt nạ chỉ nhận thêm các đoạn nối."""
    w, h = img.size
    up, down = Image.new("L", (w, h)), Image.new("L", (w, h))
    up.paste(img.crop((0, 1, w, h)), (0, 0))
    down.paste(img.crop((0, 0, w, h - 1)), (0, 1))
    return ImageChops.lighter(img, ImageChops.lighter(up, down))


def _bridge(img: Image.Image, gap: int, seg: int, ok=None) -> Image.Image:
    """Nối các đoạn kẻ cùng hàng (ảnh mặt nạ) cách nhau không quá gap điểm ảnh – kẻ quét đứt quãng dài; ok(hàng, đầu,
    cuối) (nếu có) xét thêm chỗ hở."""
    w, h = img.size
    data = bytearray(img.tobytes())
    pat = re.compile(rb"\xff{%d,}" % seg)
    for y in range(h):
        row = bytes(data[y * w:(y + 1) * w])
        prev_end = None
        for m in pat.finditer(row):
            if prev_end is not None and 0 < m.start() - prev_end <= gap and (ok is None or ok(y, prev_end, m.start())):
                data[y * w + prev_end:y * w + m.start()] = b"\xff" * (m.start() - prev_end)
            prev_end = m.end()
    return Image.frombytes("L", (w, h), bytes(data))


def _snap(img: Image.Image, other: Image.Image, d: int, far: int = 0, ok=None) -> Image.Image:
    """Kéo dài hai đầu mỗi đoạn kẻ (theo hàng) tới điểm kẻ của ảnh other (cùng chiều, kẻ vuông góc) gần nhất trong
    khoảng d điểm ảnh, xét hàng đó và hai hàng kề. Không tới: thử xa tới far nếu ok(hàng, đầu, cuối) – chỗ hở còn vết
    mực (kẻ quét nhạt dần trước khi chạm kẻ vuông góc, hay gặp ở góc bảng)."""
    w, h = img.size
    data = bytearray(img.tobytes())
    oth = other.tobytes()
    pat = re.compile(rb"\xff+")
    tries = [(d, None)] + ([(far, ok)] if far > d and ok else [])
    for y in range(h):
        row = bytes(data[y * w:(y + 1) * w])
        for m in pat.finditer(row):
            a, b = m.start(), m.end()
            if b - a < 2 * d:
                continue
            done = False
            for dist, check in tries:
                for yy in (y, y - 1, y + 1):
                    if done or not 0 <= yy < h:
                        continue
                    seg = oth[yy * w + b:yy * w + min(b + dist, w)]
                    k = seg.find(b"\xff")
                    if k > 0 and (check is None or check(y, b, b + k)):
                        data[y * w + b:y * w + b + k + 1] = b"\xff" * (k + 1)
                        done = True
            done = False
            for dist, check in tries:
                for yy in (y, y - 1, y + 1):
                    if done or not 0 <= yy < h:
                        continue
                    seg = oth[yy * w + max(a - dist, 0):yy * w + a]
                    k = seg.rfind(b"\xff")
                    if 0 <= k < len(seg) - 1:
                        start = max(a - dist, 0) + k
                        if check is None or check(y, start + 1, a):
                            data[y * w + start:y * w + a] = b"\xff" * (a - start)
                            done = True
    return Image.frombytes("L", (w, h), bytes(data))


def _components(mask: bytes, w: int, box: tuple[int, int, int, int], on: bool, profile: bool = False):
    """Thành phần liên thông (4 hướng) của điểm bật (on) hoặc tắt trong vùng box của mặt nạ, ghép theo đoạn liền
    từng hàng. Trả về [(trái, trên, phải, dưới, số điểm)], phải/dưới không tính; profile: thêm {hàng: đoạn dài nhất}."""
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
            c = comps[r] = [a, y, b, y + 1, b - a, {}]
        else:
            c[0], c[1], c[2], c[3] = min(c[0], a), min(c[1], y), max(c[2], b), max(c[3], y + 1)
            c[4] += b - a
        if profile:
            c[5][y] = max(c[5].get(y, 0), b - a)
    return [tuple(c) if profile else tuple(c[:5]) for c in comps.values()]


def _cluster(values: list[float], tol: float) -> list[list[float]]:
    """Gom liên kết đơn các giá trị gần nhau (cách nhau không quá tol)."""
    out: list[list[float]] = []
    for v in sorted(values):
        if out and v - out[-1][-1] <= tol:
            out[-1].append(v)
        else:
            out.append([v])
    return out


def _split_groups(groups: list[list[float]], spans: list[tuple]) -> list[list[float]]:
    """Gom đơn liên kết có thể nối chuỗi qua cả một hàng thấp (dòng trống ~3 mm ở 150 dpi): nhóm chứa cả đầu lẫn cuối
    của cùng một ô thì tách ở khe lớn nhất trong nhóm, tới khi không còn."""
    out = []
    todo = list(groups)
    while todo:
        g = todo.pop(0)
        if len(g) > 1 and any(g[0] <= a and b <= g[-1] for a, b in spans):
            k = max(range(1, len(g)), key=lambda i: g[i] - g[i - 1])
            todo[:0] = [g[:k], g[k:]]
        else:
            out.append(g)
    return out


def _index(groups: list[list[float]], v: float) -> int:
    for i, g in enumerate(groups):
        if g[0] <= v <= g[-1]:
            return i
    return min(range(len(groups)), key=lambda i: min(abs(v - g) for g in groups[i]))


def _bands(cx0: int, cy0: int, cx1: int, cy1: int, area: int, prof: dict) -> list[tuple]:
    """Ô có bảng con nằm trong (vùng trắng vòng qua khe hẹp giữa bảng con và kẻ ô ngoài)
    thì khung bao trùm cả bảng con, làm lệch lưới: tách thành các dải hàng trắng chạy hết bề ngang ô (đoạn chữ trên,
    giữa, dưới bảng con – hàng trắng liền một đoạn, không bị kẻ dọc chia), bỏ khe hẹp hai bên bảng con."""
    if area >= 0.9 * (cx1 - cx0) * (cy1 - cy0):
        return [(cx0, cy0, cx1, cy1)]
    full = 0.8 * (cx1 - cx0)
    out, start = [], None
    for y in range(cy0, cy1 + 1):
        if y < cy1 and prof.get(y, 0) >= full:
            if start is None:
                start = y
        elif start is not None:
            if y - start >= 3:
                out.append((cx0, start, cx1, y))
            start = None
    return out or [(cx0, cy0, cx1, cy1)]


def _drop_empty_lines(out: list[Cell], cols: list[int], rows: list[int]) -> tuple[list[Cell], list[int], list[int]]:
    """Bỏ cột (hàng) không có ô thật nào bắt đầu ở đó – khe hẹp giữa bảng con và kẻ ô ngoài, chỉ có ô gộp đi qua và
    ô trống: gộp vào cột (hàng) bên trái (trên)."""
    cols, rows = list(cols), list(rows)
    for k in range(len(cols) - 2, 0, -1):
        if not any(c.c == k for c in out):
            cols.pop(k)
            out = [Cell(c.r, c.c if c.c < k else c.c - 1, c.rs, c.cs - (1 if c.c < k < c.c + c.cs else 0), c.box, c.nest)
                   for c in out]
    for k in range(len(rows) - 2, 0, -1):
        if not any(c.r == k for c in out):
            rows.pop(k)
            out = [Cell(c.r if c.r < k else c.r - 1, c.c, c.rs - (1 if c.r < k < c.r + c.rs else 0), c.cs, c.box, c.nest)
                   for c in out]
    return out, cols, rows


def _inner_frames(v: bytes, hb: bytes, w: int, h: int, u: float, ink) -> list[tuple]:
    """Khung các bảng con nằm trong ô: hai kẻ dọc cùng đầu cùng cuối, mỗi kẻ cách kẻ dọc của bảng ngoài một khe hẹp (tới
    10 mm) không có kẻ ngang nào đi qua, kẻ ngang trên và dưới nối hai kẻ. v: kẻ dọc theo ảnh xoay (chưa kéo cho chạm kẻ
    ngang, nếu không kẻ bảng con dính vào bảng ngoài), hb: kẻ ngang; u: số điểm mỗi mm;
    ink(x, y0, y1): số nét mực cột x của ảnh gốc đi qua.
    Trả về (trái, trên, phải, dưới, kẻ ngoài bên trái, kẻ ngoài bên phải)."""
    far = int(10 * u)
    sides: dict = {-1: [], 1: []}
    for (y0, x0, y1, x1, _n) in _components(v, h, (0, 0, h, w), on=True):
        if y1 - y0 < 5 * u:
            continue
        for side in (-1, 1):
            gaps = []
            for i in range(1, 10):
                y = y0 + (y1 - y0) * i // 10
                own = [x for x in range(x0, x1) if v[x * h + y]]
                if not own:
                    continue
                x = min(own) if side < 0 else max(own)
                for d in range(1, far + 1):
                    if not 0 <= x + side * d < w:
                        break
                    if v[(x + side * d) * h + y]:
                        gaps.append((x + side * d, x))
                        break
            if len(gaps) < 5:                                                # kẻ ngoài có thể đứt quãng
                continue
            outer, own = sorted(g[0] for g in gaps)[len(gaps) // 2], sorted(g[1] for g in gaps)[len(gaps) // 2]
            mid, trim = (outer + own) / 2, int(1.5 * u)                  # hai đầu có thể chạm kẻ ngang của ô ngoài
            if ink(mid, y0, y1) <= 1 or ink(mid, y0 + trim, y1 - trim) == 0:
                sides[side].append((own, y0, y1, outer))
    out = []
    for side in (-1, 1):                              # một kẻ liền, kẻ bên kia có thể đứt thành vài đoạn
        for (x, y0, y1, o) in sides[side]:
            near = [q for q in sides[-side] if (q[0] - x) * side < -25 * u and q[1] >= y0 - 6 * u and q[2] <= y1 + 6 * u]
            if not near:
                continue
            base = max(near, key=lambda q: (q[2] - q[1], -q[1]))                # đoạn dài nhất và các đoạn thẳng hàng với nó
            near = [q for q in near if abs(q[0] - base[0]) <= 4]
            a, b = min(q[1] for q in near), max(q[2] for q in near)
            if abs(a - y0) > 6 * u or abs(b - y1) > 6 * u or sum(q[2] - q[1] for q in near) < 0.5 * (y1 - y0):
                continue
            (xa, oa), (xb, ob) = ((x, o), (base[0], base[3])) if side < 0 else ((base[0], base[3]), (x, o))
            ya, yb = min(y0, a), max(y1, b)
            across = [sum(1 for x in range(xa, xb) if any(hb[y * w + x] for y in range(max(m - 5, 0), min(m + 5, h)))) for m in (ya, yb - 1)]
            if min(across) >= 0.6 * (xb - xa) and (xa, ya, xb, yb, oa, ob) not in out:
                out.append((xa, ya, xb, yb, oa, ob))
    return out


def _mark_nested(cells: list[tuple], frames: list[tuple], u: float) -> list[tuple]:
    """Ô ngoài có bảng con: đánh số các ô bên trong nó, đưa mép bảng con ra sát mép ô ngoài để hai bảng chung lưới, bỏ các
    khe trắng. Hàng của ô ngoài lấy theo ô bên cạnh. cells: (trái, trên, phải, dưới) -> thêm (vùng trong ô, số ô ngoài)."""
    out = [(*c, c, 0) for c in cells]
    regions: dict = {}
    for fr in frames:
        xa, ya, xb, yb, oa, ob = fr
        mid = (ya + yb) / 2
        beside = [c for c in cells if (c[2] <= oa + 3 or c[0] >= ob - 3) and c[1] <= mid <= c[3] and c[1] <= ya + 2.5 * u and c[3] >= yb - 2.5 * u]
        if beside:
            near = min(beside, key=lambda c: (c[3] - c[1], c[0]))
            key = next((k for k in regions if k[:2] == (near[1], near[3]) and abs(k[2] - oa) <= 10), (near[1], near[3], oa))
            regions.setdefault(key, []).append(fr)
    for n, ((top, bottom, _), frs) in enumerate(regions.items(), 1):
        left, right = min(fr[4] for fr in frs), max(fr[5] for fr in frs)
        new, inner = [], 0
        for c in out:
            x0, y0, x1, y1 = c[4]
            cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
            if not (left < cx < right and top <= cy <= bottom):
                new.append(c)
                continue
            fr = next((fr for fr in frs if fr[0] <= cx <= fr[2] and fr[1] <= cy <= fr[3]), None)
            if fr:
                inner += 1
                new.append((left + 2 if abs(x0 - fr[0]) <= 4 else x0, y0, right - 2 if abs(x1 - fr[2]) <= 4 else x1, y1, c[4], n))
            elif x1 - x0 >= 0.5 * (right - left) and y1 - y0 >= 2.5 * u:
                new.append((left + 2, y0, right - 2, y1, c[4], n))
        if inner < 2:
            continue
        mine = [c for c in new if c[5] == n]
        lo, hi = min(c[1] for c in mine), max(c[3] for c in mine)
        out = [(c[0], top if c[5] == n and c[1] <= lo + 4 else c[1], c[2], bottom if c[5] == n and c[3] >= hi - 4 else c[3], c[4], c[5]) for c in new]
    return out


def detect(image: Image.Image, dpi: Optional[float] = None) -> list[Table]:
    """Các bảng kẻ khung trên ảnh trang (ảnh xám đã làm sạch hoặc ảnh gốc), theo thứ tự trên xuống."""
    gray = image.convert("L")
    W, H = gray.size
    dpi = dpi or 300
    f = max(1, int(round(dpi / 100)))              # mặt nạ thu nhỏ f lần (~100 điểm/inch)
    w, h = (W + f - 1) // f, (H + f - 1) // f
    min_len = max(int(dpi * 0.3), 30)              # kẻ ngang: dài hơn nét ngang của mọi cỡ chữ thường dùng
    min_len_v = max(int(dpi * 0.25), 20)           # kẻ dọc: dài hơn nét đứng chữ in đậm cỡ lớn («T», «1»); nét chữ
    gap = max(int(dpi * 0.04), 2)                  # ~1/3 mm
    long_len = max(int(dpi * GRAY_LEN), min_len)
    hmask = bytearray(w * h)                       # lẻ loi không chạm kẻ ngang thì không tạo thành ô
    vmask = bytearray(w * h)                       # kẻ dọc, lưu theo ảnh đã xoay (hàng = cột của trang)
    alone_h = max(int(dpi * 0.4), min_len)         # đoạn ngang đứng riêng phải dài hơn: «STT» in đậm ~0,32 inch
    thin = max(int(dpi * 0.02), 2)                 # ~0,5 mm
    for level in (LINE_DARK, LINE_GRAY):
        black = gray.point(lambda v: 255 if v < level else 0)
        hd, vd = black.tobytes(), black.transpose(Image.Transpose.TRANSPOSE).tobytes()
        g = gap if level == LINE_DARK else 2       # ngưỡng xám: kẻ mờ đã gần liền nét – khe rộng thì nét chữ nối kẻ
        runs = [list(_long_runs(hd, W, H, min_len, g)), list(_long_runs(vd, H, W, min_len_v, g))]
        if level == LINE_GRAY:                     # ngưỡng xám: chữ đậm dày đặc – chỉ nhận nét mảnh
            runs = [list(_thin(hd, W, H, runs[0], thin)), list(_thin(vd, H, W, runs[1], thin))]
        _mark([hmask, vmask], [(w, h), (h, w)], f, runs,
              [long_len, long_len] if level == LINE_GRAY else [alone_h, min_len_v], gap // f + 1, level != LINE_GRAY)
    if not any(hmask) or not any(vmask):
        return []
    T = Image.Transpose.TRANSPOSE
    bridge, snap = max(int(dpi * 0.5 / f), 4), max(int(dpi * 0.1 / f), 3)
    hl = _bridge(Image.frombytes("L", (w, h), bytes(hmask)), bridge, max(int(dpi * 0.3 / f), 4))   # kẻ đứt quãng
    gt = gray.transpose(Image.Transpose.TRANSPOSE).tobytes()
    gr = gray.tobytes()

    def faint(xr, a, b):                           # chỗ hở kẻ dọc còn vết mực (kẻ mờ) – không phải khoảng trắng giữa
        rows = range(a * f, min(b * f, H))         # hai bảng con có dòng chữ chạy ngang qua
        cols = range(max(xr * f - 1, 0), min(xr * f + f + 1, W))
        inked = sum(1 for y in rows if any(gt[x * H + y] < FAINT for x in cols))
        return inked >= 0.6 * len(rows)

    hb = hl.tobytes()

    def gap_ok(xr, a, b):                          # nối kẻ dọc: chỗ hở còn vết mực, hoặc trắng hẳn (máy quét làm rơi
        if faint(xr, a, b):                        # nét giữa một kẻ liền) – không nối khi có chữ chạy ngang qua, hay
            return True                            # chỗ hở nằm giữa hai kẻ ngang (khe giữa hai khung xếp chồng)
        for yy in (a, b - 1):
            if any(0 <= y < h and 0 <= x < w and hb[y * w + x] for y in range(yy - 2, yy + 3)
                   for x in range(xr - 2, xr + 3)):
                return False
        rows = range(a * f, min(b * f, H))
        cols = range(max(xr * f - 1, 0), min(xr * f + f + 1, W))
        return sum(1 for y in rows if any(gt[x * H + y] < LINE_DARK for x in cols)) <= 0.05 * len(rows)

    def hfaint(yr, a, b):                          # như faint, cho kẻ ngang
        cols = range(a * f, min(b * f, W))
        rows = range(max(yr * f - 1, 0), min(yr * f + f + 1, H))
        inked = sum(1 for x in cols if any(gr[y * W + x] < FAINT for y in rows))
        return inked >= 0.6 * len(cols)
    # kẻ dọc: tìm chỗ nối trên kẻ dày thêm (kẻ nghiêng lệch một hàng hai bên chỗ hở), chỉ thêm đoạn nối
    v0 = Image.frombytes("L", (h, w), bytes(vmask))
    tv = _thicken(v0)
    vl = ImageChops.lighter(v0, ImageChops.subtract(_bridge(tv, bridge, max(int(dpi * 0.2 / f), 4), gap_ok), tv))

    def ink(x, y0, y1):                            # số nét mực (đoạn tối liền) trên cột x của ảnh gốc
        col = bytes(1 if gt[min(int((x + 0.5) * f), W - 1) * H + y] < LINE_DARK else 0 for y in range(y0 * f, min(y1 * f, H)))
        return len(_ON.findall(col))
    frames = _inner_frames(vl.tobytes(), hb, w, h, dpi / f / 25.4, ink)
    hl2 = _snap(hl, vl.transpose(T), snap, bridge, hfaint)
    vl = _snap(vl, hl.transpose(T), snap, bridge, faint)   # đầu kẻ dừng sát kẻ vuông góc: kéo cho chạm (ô khép kín)
    lines = ImageChops.lighter(hl2, vl.transpose(T))
    closed = lines.filter(ImageFilter.MaxFilter(5)).tobytes()           # nối chỗ kẻ đứt, góc hở
    tol = max(3.0, dpi * 0.08 / f)                                      # ~2 mm
    tables: list[Table] = []
    groups = []
    for (bx0, by0, bx1, by1, _n) in _components(closed, w, (0, 0, w, h), on=True):
        if bx1 - bx0 < dpi * 0.8 / f or by1 - by0 < dpi * 0.25 / f:
            continue
        cells = []
        for (cx0, cy0, cx1, cy1, area, prof) in _components(closed, w, (bx0, by0, bx1, by1), on=False, profile=True):
            if cx0 == bx0 or cy0 == by0 or cx1 == bx1 or cy1 == by1:      # chạm mép cụm: ngoài bảng
                continue
            if cx1 - cx0 < 3 or cy1 - cy0 < 3:
                continue
            cells.append((cx0, cy0, cx1, cy1, area, prof))
        groups.append(((bx0, by0, bx1, by1), cells))
    nested = set()                                  # bảng con nằm trọn trong ô bảng ngoài (không chạm kẻ ngoài):
    for i, (bi, ci) in enumerate(groups):           # ghép ô vào bảng ngoài – cột bảng con thành cột gộp của bảng
        for j, (bj, cj) in enumerate(groups):
            if i != j and j not in nested and len(cj) >= 2 and len(ci) >= 2 and \
                    bj[0] < bi[0] and bj[1] < bi[1] and bi[2] < bj[2] and bi[3] < bj[3]:
                cj.extend(ci)
                nested.add(i)
                break
    for i, ((bx0, by0, bx1, by1), raw) in enumerate(groups):
        if i in nested or len(raw) < 2:
            continue
        cells = []
        for c in raw:                               # ô bao quanh bảng con: tách dải
            if any(d is not c and c[0] <= d[0] and d[2] <= c[2] and c[1] <= d[1] and d[3] <= c[3] for d in raw):
                cells.extend(_bands(*c))
            else:
                cells.append(c[:4])
        if len(cells) <= 2 and any((c[3] - c[1]) * f > 0.5 * H for c in cells):   # khung viền cả trang, không phải bảng
            continue                                       # (bảng thật cả trang có nhiều ô: ô «Nội dung» cao vẫn giữ)
        cells = _mark_nested(cells, [fr for fr in frames if bx0 <= fr[0] and fr[2] <= bx1 and by0 <= fr[1] and fr[3] <= by1], dpi / f / 25.4)
        colg = _split_groups(_cluster([v for c in cells for v in (c[0], c[2])], tol),
                             [(c[0], c[2]) for c in cells if c[2] - c[0] > tol])       # khe hẹp cạnh bảng con: bỏ qua
        rowg = _split_groups(_cluster([v for c in cells for v in (c[1], c[3])], tol),
                             [(c[1], c[3]) for c in cells if c[3] - c[1] > tol])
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
        for (cx0, cy0, cx1, cy1, inside, nest) in sorted(cells, key=lambda c: (c[1], c[0])):
            c0, c1 = _index(colg, cx0), _index(colg, cx1)
            r0, r1 = _index(rowg, cy0), _index(rowg, cy1)
            if c1 <= c0 or r1 <= r0 or any(taken[r][c] for r in range(r0, r1) for c in range(c0, c1)):
                continue
            for r in range(r0, r1):
                for c in range(c0, c1):
                    taken[r][c] = True
            out.append(Cell(r0, c0, r1 - r0, c1 - c0, tuple(v * f for v in inside), nest))
        if sum(map(sum, taken)) < 0.7 * nrows * ncols:  # lưới phần lớn không khớp ô thật: kẻ quá mờ / quá dày
            continue
        out, cols, rows = _drop_empty_lines(out, cols, rows)
        nrows, ncols = len(rows) - 1, len(cols) - 1
        taken = [[False] * ncols for _ in range(nrows)]
        for c in out:
            for r in range(c.r, c.r + c.rs):
                for k in range(c.c, c.c + c.cs):
                    taken[r][k] = True
        for r in range(nrows):                         # ô không nhận ra (kẻ đứt quá nhiều): ô trống
            for c in range(ncols):
                if not taken[r][c]:
                    out.append(Cell(r, c, 1, 1, (cols[c], rows[r], cols[c + 1], rows[r + 1])))
        out.sort(key=lambda c: (c.r, c.c))
        for n, (r0, k0, r1, k1) in _nest_boxes(out).items():       # ô trống nằm trong ô ngoài có bảng con
            for c in out:
                if r0 <= c.r <= r1 and k0 <= c.c <= k1:
                    c.nest = n
        pad = 3
        box = (max(ux0 - pad, 0) * f, max(uy0 - pad, 0) * f, min((ux1 + pad) * f, W), min((uy1 + pad) * f, H))
        tables.append(Table(box, cols, rows, out, dpi))
    tables.sort(key=lambda t: (t.box[1], t.box[0]))
    return tables


def _nest_boxes(cells: list[Cell]) -> dict:
    """{số ô ngoài có bảng con: (hàng đầu, cột đầu, hàng cuối, cột cuối)}."""
    out: dict = {}
    for c in cells:
        if c.nest:
            b = out.get(c.nest, (c.r, c.c, c.r, c.c))
            out[c.nest] = (min(b[0], c.r), min(b[1], c.c), max(b[2], c.r + c.rs - 1), max(b[3], c.c + c.cs - 1))
    return out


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
    nests = _nest_boxes(t.cells).values()             # kẻ hàng của bảng con không chia các ô bên ngoài nó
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
                if not c.nest and any(b[0] < r <= b[2] for b in nests):
                    continue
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
            pieces.append(Cell(r0, c.c, r1 - r0, c.cs, (c.box[0], y0, c.box[2], y1), c.nest))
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
    """(chữ của từng ô, số dòng chỉ toàn số của từng ô) – theo id(ô). Chữ rác do đường kẻ sinh ra bị bỏ, cả «từ» 1-2
    ký tự thấp chưa tới nửa chiều cao chữ thường (dấu thanh đọc thành chữ)."""
    texts = [dict() for _ in tables]
    numeric = [dict() for _ in tables]
    groups: dict = {}
    for i, (ti, cell) in owner.items():
        groups.setdefault((ti, id(cell)), (cell, []))[1].append(words[i])
    hs = sorted(w[3] - w[1] for w in words)
    small = 0.5 * hs[len(hs) // 2] if hs else 0     # dấu thanh của dòng chữ đậm Tesseract đọc thành «Á», «2», «1»
    for (ti, _), (cell, ws) in groups.items():
        x0, y0, x1, y1 = cell.box
        ws = [w for w in ws if not (_LINE_JUNK.match(w[4]) and not (x0 <= (w[0] + w[2]) / 2 <= x1))]
        ws = [w for w in ws if not (len(w[4]) <= 2 and any(ch.isalnum() for ch in w[4]) and w[3] - w[1] < small)]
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
    marked = False
    for (r0, k0, r1, k1) in _nest_boxes(t.cells).values():          # ô có bảng con: đánh dấu hai đầu hàng đầu của nó
        last = max(k for k in range(k0, k1 + 1) if k == k0 or grid[r0][k] not in (MERGE_LEFT, MERGE_UP))
        save = grid[r0][k0], grid[r0][last]
        grid[r0][k0] = f"{NEST} {grid[r0][k0]}".rstrip()
        grid[r0][last] = f"{grid[r0][last]} {NEST}".lstrip()
        if (r0, k0, r1, k1) in nest_regions(grid):
            marked = True
        else:
            grid[r0][last] = save[1]
            grid[r0][k0] = save[0]
    if marked:
        rows = ["| " + " | ".join(row) + " |" for row in grid]
    return [rows[0], sep] + rows[1:] if header else [sep] + rows
