"""Chuyển file Word vừa dựng (nd30_docx.py, docx_export.py) thành file Excel .xlsx – bản C#: dotnet/OcrCore/XlsxExport.cs.

Cả văn bản nằm trên MỘT trang tính, đúng thứ tự và vị trí như trang giấy: khối tiêu đề hai cột, đoạn văn, bảng kẻ khung,
nơi nhận | chữ ký. Đọc từ chính file Word nên Excel luôn giống Word (kiểu văn bản, phông, cỡ chữ, căn lề).

Hai bản phải ghi ra XML giống hệt nhau từ cùng một file Word (kiem_tra_dong_bo.py so từng phần), nên không dùng thư viện Excel
và chỉ tính bằng số nguyên. Đơn vị: twip (1/20 pt), cỡ chữ tính bằng nửa pt như trong Word.

- Lưới cột chung: mép các bảng gần nhau thì chung một cột, đoạn văn gộp ô ngang cả bề rộng phần chữ, ô bảng gộp khi cần.
- Excel không tự giãn hàng có ô gộp, nên chiều cao hàng tính từ bề rộng chữ Times New Roman.
- Trong bảng kẻ khung, ô là số / phần trăm / ngày kiểu Việt Nam thì thành giá trị thật (value_of). Chỗ nào có thể hiểu hai
  cách, số thứ tự mục (1.1), mã số, số tài khoản thì giữ nguyên là chữ: thà để chữ còn hơn đổi sai số.
- Chữ đã sửa chính tả màu xanh lá, chữ cần xem lại màu cam; trong bảng kẻ khung thì tô nền xanh, vàng cả ô.
"""
from __future__ import annotations

import datetime
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import NamedTuple, Optional
from xml.sax.saxutils import escape

SHEET = "Văn bản"
MAX_TEXT = 32767                          # số ký tự tối đa của một ô Excel
MAX_ROW = 8000                            # chiều cao một hàng (Excel cho tối đa 409 pt)
_GROUPED = re.compile(r"^([1-9][0-9]{0,2}(?:\.[0-9]{3})+)(?:,([0-9]{1,4}))?$")           # 17.350.000   1.234,56
_GROUPED_EN = re.compile(r"^([1-9][0-9]{0,2}(?:,[0-9]{3}){2,})(?:\.([0-9]{1,4}))?$")     # 17,350,000 (từ hai dấu phẩy trở lên)
_DECIMAL = re.compile(r"^(0|[1-9][0-9]{0,8}),([0-9]{1,2}|[0-9]{4})$")                    # 8,5 – ba số lẻ thì có thể là hàng nghìn: để chữ
_PERCENT = re.compile(r"^([0-9]{1,4})(?:[.,]([0-9]{1,4}))?\s?%$")
_INTEGER = re.compile(r"^(0|[1-9][0-9]{0,8})$")                                          # từ 10 chữ số liền: mã số, số tài khoản
_MONEY_UNIT = re.compile(r"^(.*[0-9])\s?(đồng|đ|VNĐ|VND)$")
_DATE = re.compile(r"^([0-9]{1,2})/([0-9]{1,2})/([0-9]{4})$")


def value_of(text: str) -> Optional[tuple]:
    """Chữ trong ô -> (giá trị ghi vào XML, định dạng số của Excel), None nếu là chữ."""
    s = text.strip()
    unit = ""
    m = _MONEY_UNIT.match(s)
    if m:
        s, unit = m.group(1), '" ' + m.group(2) + '"'
    neg = False
    if len(s) > 2 and s[0] == "(" and s[-1] == ")" and _GROUPED.match(s[1:-1]):
        s, neg = s[1:-1], True
    elif len(s) > 1 and s[0] in "-–−":
        s, neg = s[1:], True
    m = _GROUPED.match(s) or _GROUPED_EN.match(s)
    if m:
        whole, frac = re.sub("[.,]", "", m.group(1)), m.group(2) or ""
        if len(whole) + len(frac) > 15:                   # Excel chỉ giữ 15 chữ số
            return None
        return ("-" if neg else "") + whole + ("." + frac if frac else ""), "#,##0" + ("." + "0" * len(frac) if frac else "") + unit
    if unit:
        return None
    m = _DECIMAL.match(s)
    if m:
        return ("-" if neg else "") + m.group(1) + "." + m.group(2), "0." + "0" * len(m.group(2))
    m = _PERCENT.match(s)
    if m:
        whole, frac = m.group(1), m.group(2) or ""
        digits = (whole + frac).rjust(len(frac) + 3, "0")
        cut = len(digits) - len(frac) - 2
        return ("-" if neg else "") + (digits[:cut].lstrip("0") or "0") + "." + digits[cut:], "0" + ("." + "0" * len(frac) if frac else "") + "%"
    m = _INTEGER.match(s)
    if m and not (neg and s == "0"):
        return ("-" if neg else "") + s, "0"
    m = None if neg else _DATE.match(s)
    if m:
        try:
            day = datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
        if 1901 <= day.year <= 2199:
            return str((day - datetime.date(1899, 12, 30)).days), "dd/mm/yyyy"
    return None


# -------------------------------------------------------------------------------------------------- đọc file Word
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_HEADING_SIZES = {"1": 32, "2": 30, "3": 28}


class Font(NamedTuple):
    name: str
    size: int                 # nửa pt
    bold: bool
    italic: bool
    underline: bool
    color: str                # "" | "green" | "yellow"


class Para(NamedTuple):
    runs: list                # [(chữ, Font)]
    align: str                # "left" | "center" | "right" | "justify"
    left: int                 # lề trái, lề phải
    right: int
    space: int                # cách trước + sau đoạn
    rule: bool                # đường kẻ ngang ngắn
    size: int                 # cỡ chữ của đoạn (đoạn rỗng: của dấu đoạn)


class Cell(NamedTuple):
    col: int
    span: int
    merge: str                # "" | "restart" | "continue"
    paras: list


class Table(NamedTuple):
    framed: bool              # kẻ khung; không thì là khối tiêu đề, chữ ký
    center: bool
    fixed: bool
    indent: int
    widths: list
    rows: list                # [(là hàng tiêu đề, [Cell])]


class Section(NamedTuple):
    page_w: int
    page_h: int
    top: int
    bottom: int
    left: int
    right: int
    text_w: int
    blocks: list              # Para | Table | "page"


def _get(el, path: str, attr: str = "val") -> Optional[str]:
    for tag in path.split("/"):
        el = el.find(_W + tag) if el is not None else None
    return el.get(_W + attr) if el is not None else None


def _on(rpr, tag: str) -> bool:
    el = rpr.find(_W + tag) if rpr is not None else None
    return el is not None and el.get(_W + "val") not in ("0", "false", "none")


def _para(p, base: Font) -> tuple:
    """-> (Para, có ngắt trang, sectPr hoặc None)."""
    ppr = p.find(_W + "pPr")
    style = _get(ppr, "pStyle") or ""
    if style.startswith("Heading"):
        base = base._replace(size=_HEADING_SIZES.get(style[7:], 26), bold=True)
    runs, page = [("• ", base)] if style == "ListBullet" else [], False
    for r in p.findall(_W + "r"):
        rpr = r.find(_W + "rPr")
        mark = _get(rpr, "highlight")
        font = Font(_get(rpr, "rFonts", "ascii") or base.name, int(_get(rpr, "sz") or base.size), base.bold or _on(rpr, "b"), _on(rpr, "i"),
                    _on(rpr, "u"), mark if mark in ("green", "yellow") else "")
        text = ""
        for el in r:
            if el.tag == _W + "t":
                text += el.text or ""
            elif el.tag == _W + "tab":
                text += "    "
            elif el.tag == _W + "br":
                if el.get(_W + "type") == "page":
                    page = True
                else:
                    text += "\n"
        if text and runs and runs[-1][1] == font:
            runs[-1] = (runs[-1][0] + text, font)
        elif text:
            runs.append((text, font))
    num = lambda path, attr: int(_get(ppr, path, attr) or 0)  # noqa: E731
    align = {"both": "justify", "center": "center", "right": "right", "end": "right"}.get(_get(ppr, "jc") or "", "left")
    size = max(f.size for _, f in runs) if runs else int(_get(ppr, "rPr/sz") or base.size)
    first = num("ind", "firstLine")
    if first > 0 and runs:                                                      # thụt dòng đầu: Excel không có, thay bằng dấu cách
        unit = _char(" ", runs[0][1])
        runs[0] = (" " * ((first * 10 + unit // 2) // unit) + runs[0][0], runs[0][1])
    return (Para(runs, align, max(num("ind", "left"), 0), max(num("ind", "right"), 0),
                 min(num("spacing", "before"), 160) + min(num("spacing", "after"), 160), ppr is not None and ppr.find(_W + "pBdr") is not None, size),
            page, ppr.find(_W + "sectPr") if ppr is not None else None)


def _table(t, base: Font) -> Table:
    pr = t.find(_W + "tblPr")
    rows = []
    for tr in t.findall(_W + "tr"):
        cells, col = [], 0
        for tc in tr.findall(_W + "tc"):
            tcpr = tc.find(_W + "tcPr")
            span = int(_get(tcpr, "gridSpan") or 1)
            el = tcpr.find(_W + "vMerge") if tcpr is not None else None
            merge = "" if el is None else "restart" if el.get(_W + "val") == "restart" else "continue"
            cells.append(Cell(col, span, merge, [_para(p, base)[0] for p in tc.findall(_W + "p")]))
            col += span
        trpr = tr.find(_W + "trPr")
        rows.append((trpr is not None and trpr.find(_W + "tblHeader") is not None, cells))
    return Table(pr.find(_W + "tblBorders") is None, _get(pr, "jc") == "center", _get(pr, "tblLayout", "type") == "fixed",
                 int(_get(pr, "tblInd", "w") or 0), [int(c.get(_W + "w") or 0) for c in t.find(_W + "tblGrid")], rows)


def read_docx(path: Path) -> list:
    """Các phần (Section) của file Word do app dựng."""
    with zipfile.ZipFile(path) as z:
        body = ET.fromstring(z.read("word/document.xml")).find(_W + "body")
        styles = ET.fromstring(z.read("word/styles.xml"))
    normal = next((s for s in styles.findall(_W + "style") if s.get(_W + "styleId") == "Normal"), None)
    base = Font(_get(normal, "rPr/rFonts", "ascii") or _get(styles, "docDefaults/rPrDefault/rPr/rFonts", "ascii") or "Times New Roman",
                int(_get(normal, "rPr/sz") or _get(styles, "docDefaults/rPrDefault/rPr/sz") or 26), False, False, False, "")
    sections, blocks = [], []

    def end(sect):
        num = lambda tag, attr: int(_get(sect, tag, attr) or 0)  # noqa: E731
        w, left, right = num("pgSz", "w"), num("pgMar", "left") + num("pgMar", "gutter"), num("pgMar", "right")
        sections.append(Section(w, num("pgSz", "h"), num("pgMar", "top"), num("pgMar", "bottom"), left, right, w - left - right, list(blocks)))
        blocks.clear()

    for el in body:
        if el.tag == _W + "tbl":
            blocks.append(_table(el, base))
        elif el.tag == _W + "sectPr":
            end(el)
        elif el.tag == _W + "p":
            para, page, sect = _para(el, base)
            if sect is not None:
                end(sect)
            else:
                blocks.append("page" if page else para)
    return sections


# -------------------------------------------------------------------------------------------------- đo chữ
# bề rộng ký tự 32–126 của Times New Roman thường, đậm (phần trăm cỡ chữ)
_REGULAR = (25, 33, 41, 50, 50, 83, 78, 18, 33, 33, 50, 56, 25, 33, 25, 28, 50, 50, 50, 50, 50, 50, 50, 50, 50, 50, 28, 28, 56, 56, 56, 44, 92, 72, 67, 67,
            72, 61, 56, 72, 72, 33, 39, 72, 61, 89, 72, 72, 56, 72, 67, 56, 61, 72, 72, 94, 72, 72, 61, 33, 28, 33, 47, 50, 33, 44, 50, 44, 50, 44, 33, 50,
            50, 28, 28, 50, 28, 78, 50, 50, 50, 50, 33, 39, 28, 50, 50, 72, 50, 50, 44, 48, 20, 48, 54)
_BOLD = (25, 33, 56, 50, 50, 100, 83, 28, 33, 33, 50, 57, 25, 33, 25, 28, 50, 50, 50, 50, 50, 50, 50, 50, 50, 50, 33, 33, 57, 57, 57, 50, 93, 72, 67, 72,
         72, 67, 61, 78, 78, 39, 50, 78, 67, 94, 72, 78, 61, 78, 72, 56, 67, 72, 72, 100, 72, 72, 67, 33, 28, 33, 58, 50, 33, 50, 56, 44, 56, 44, 33, 50,
         56, 28, 33, 56, 28, 83, 56, 50, 56, 56, 44, 39, 33, 56, 50, 72, 50, 50, 44, 39, 22, 39, 52)


def _char(ch: str, font: Font) -> int:
    """Bề rộng một ký tự, đơn vị 1/10 twip."""
    n = ord(ch)
    if n > 126:
        n = {"đ": 100, "Đ": 68, "ư": 119, "Ư": 87, "…": 87, "—": 87}.get(ch) or ord(unicodedata.normalize("NFD", ch)[0])
    return (_BOLD if font.bold else _REGULAR)[n - 32 if 32 <= n <= 126 else 16] * font.size


def _width(runs: list) -> int:
    """Bề rộng (twip) của dòng dài nhất."""
    best = x = 0
    for text, font in runs:
        for ch in text:
            x = 0 if ch == "\n" else x + _char(ch, font)
            best = max(best, x)
    return best // 10


def _lines(runs: list, width: int) -> int:
    """Số dòng khi xuống dòng theo từ trong ô rộng width (trừ lề trong ô, và 6% cho sai số khi Excel vẽ chữ)."""
    avail = max(width - 90, 100) * 94 // 10
    lines, x, word = 1, 0, 0
    for text, font in runs:
        for ch in text:
            if ch == "\n":
                lines, x, word = lines + 1, 0, 0
            elif ch == " ":
                x, word = x + word + _char(ch, font), 0
            else:
                word += _char(ch, font)
                if x + word > avail and x > 0:
                    lines, x = lines + 1, 0
                while word > avail:
                    lines, word = lines + 1, word - avail
    return lines


def _fits(p: Para, width: int) -> bool:
    """Dòng trong khối tiêu đề, chữ ký dài hơn cột chút ít (tới 15%): thu chữ cho vừa một dòng thay vì xuống dòng."""
    return _width(p.runs) * 100 <= (width - p.left - 90) * 115 and not any("\n" in t for t, _ in p.runs)


def _height(p: Para, width: int, side=False) -> int:
    """side: đoạn trong khối hai cột (tiêu đề, chữ ký)."""
    return 160 if p.rule else (1 if side and _fits(p, width) else _lines(p.runs, width - p.left)) * p.size * 133 // 10 + p.space


# -------------------------------------------------------------------------------------------------- lưới cột chung
def _flat(paras: list) -> list:
    """Các đoạn trong một ô bảng kẻ khung thành một chuỗi run, cách nhau bằng xuống dòng."""
    out: list = []
    for p in paras:
        if out and p.runs:
            out.append(("\n", p.runs[0][1]))
        out += p.runs
    return out


def _number(cell: Cell) -> Optional[tuple]:
    text = "".join(t for t, _ in _flat(cell.paras)).strip()
    return value_of(text) if text else None


def _edges(t: Table, text_w: int) -> list:
    """Mép các cột của bảng, tính từ lề trái phần chữ."""
    widths = t.widths
    if not t.fixed:                                                             # bảng không mang độ rộng cột: theo chữ dài nhất
        widths = [567] * len(widths)
        for _, cells in t.rows:
            for c in cells:
                if c.span == 1:
                    widths[c.col] = min(max(widths[c.col], _width(_flat(c.paras)) * 21 // 20 + 200), 5000)
        total = sum(widths)
        if total > text_w:
            widths = [max(w * text_w // total, 200) for w in widths]
    x = max((text_w - sum(widths)) // 2, 0) if t.center else t.indent
    out = [max(x, 0)]
    for w in widths:
        x += w
        out.append(max(x, out[-1] + 100))
    return out


def _snap(grid: list, x: int, after: int, near: int, ok=None) -> int:
    """Mép x của một bảng -> mép có sẵn trên lưới nếu cách không quá near, không thì thêm mép mới."""
    for g in sorted((g for g in grid if g > after and abs(g - x) <= near), key=lambda g: (abs(g - x), g)):
        if ok is None or ok(g):
            return g
    x = max(x, after + 100)
    if x not in grid:
        grid.append(x)
    return x


def _layout(sections: list) -> tuple:
    """-> (mép lưới, {id bảng: mép từng cột trên lưới}, {bề rộng phần chữ: mép phải})."""
    grid, places = [0], {}
    tables = [(t, s.text_w) for s in sections for t in s.blocks if isinstance(t, Table)]
    tables.sort(key=lambda x: (0, -len(x[0].rows)) if x[0].framed else (1, 0))  # bảng nhiều hàng trước: ít bị gộp ô nhất
    for t, text_w in tables:
        if t.framed:
            at, old = [], 0
            for x in _edges(t, text_w):
                if at:                                                          # dời mép mà cột hẹp đi quá 1/5 thì thôi
                    at.append(_snap(grid, x, at[-1], 200, lambda g: (g - at[-1]) * 5 >= (x - old) * 4))  # noqa: B023
                else:
                    at.append(_snap(grid, x, -1, 300))
                old = x
            places[id(t)] = at
    right = {}
    for s in sections:
        if s.text_w not in right:
            right[s.text_w] = _snap(grid, s.text_w, 0, 300)
    for t, text_w in tables:
        if not t.framed:                                                        # hai cột không viền: dời mép giữa nếu chữ không phải xuống thêm dòng
            end = right[text_w]
            need = lambda x: sum(_height(p, x if c.col == 0 else end - x, True) for _, cells in t.rows for c in cells for p in c.paras)  # noqa: E731, B023
            mid = min(_edges(t, text_w)[1], end - 100)
            if t.indent < 0:                                                    # Word kéo bảng ra lề trái cho vừa tên cơ quan: ở đây chia theo chữ hai bên
                a, b = (max([_width(p.runs) for p in c.paras if not p.rule] + [1]) for c in t.rows[0][1][:2])
                mid = end * a // (a + b)
            limit = need(mid)
            places[id(t)] = [0, _snap(grid, mid, 0, 900, lambda g: g < end and need(g) <= limit), end]  # noqa: B023
    return sorted(grid), places, right


# -------------------------------------------------------------------------------------------------- ghi .xlsx
_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
_COLORS = {"": "FF000000", "green": "FF00803C", "yellow": "FFC55A11"}


def _attr(s: str) -> str:
    return escape(s, {'"': "&quot;"})


def _hundredths(n: int) -> str:
    return f"{n // 100}.{n % 100:02d}"


def _col(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _font_xml(f: Font, name_tag: str) -> str:
    return (("<b/>" if f.bold else "") + ("<i/>" if f.italic else "") + ("<u/>" if f.underline else "")
            + f'<sz val="{f.size // 2}{".5" if f.size % 2 else ""}"/><color rgb="{_COLORS[f.color]}"/><{name_tag} val="{_attr(f.name)}"/><family val="1"/>')


class _Sheet:
    """Trang tính đang dựng: hàng, ô gộp, kiểu ô (đánh số theo thứ tự gặp)."""

    def __init__(self, grid: list):
        self.grid = grid
        self.widths = [b - a for a, b in zip(grid, grid[1:])]
        self.heights: list = []
        self.cells: list = []                         # mỗi hàng: {cột: XML của ô}
        self.merges: list = []
        self.breaks: list = []
        self.fonts = [Font("Times New Roman", 22, False, False, False, "")]
        self.styles = [("General", 0, "", False, "", "", 0)]       # định dạng số, phông, màu nền, kẻ khung, ngang, dọc, thụt

    def span(self, a: int, b: int) -> tuple:
        """Hai mép -> (cột đầu, cột sau cột cuối, bề rộng)."""
        i, j = self.grid.index(a), self.grid.index(b)
        return i, j, sum(self.widths[i:j])

    def row(self, height: int) -> int:
        self.heights.append(min(height, MAX_ROW))
        self.cells.append({})
        return len(self.heights) - 1

    def style(self, font: Font, fmt="General", fill="", border=False, h="", v="center", indent=0) -> int:
        if font not in self.fonts:
            self.fonts.append(font)
        key = (fmt, self.fonts.index(font), fill, border, h, v, indent)
        if key not in self.styles:
            self.styles.append(key)
        return self.styles.index(key)

    def put(self, r: int, rows: int, i: int, j: int, runs: list, number: Optional[str] = None, **look):
        """Ghi ô gộp rows hàng x (j - i) cột, từ hàng r, cột i."""
        sid, left = self.style(runs[0][1] if runs else self.fonts[0], **look), MAX_TEXT
        cut = []
        for text, font in runs:                       # ô Excel chứa tối đa MAX_TEXT ký tự
            if left > 0:
                cut.append((text[:left], font))
            left -= len(text)
        runs = cut
        ref = f"{_col(i)}{r + 1}"
        if number is not None:
            xml = f'<c r="{ref}" s="{sid}"><v>{number}</v></c>'
        elif not runs:
            xml = f'<c r="{ref}" s="{sid}"/>'
        elif len(runs) == 1:
            xml = f'<c r="{ref}" s="{sid}" t="inlineStr"><is><t xml:space="preserve">{escape(runs[0][0])}</t></is></c>'
        else:
            xml = f'<c r="{ref}" s="{sid}" t="inlineStr"><is>' + "".join(
                f'<r><rPr>{_font_xml(f, "rFont")}</rPr><t xml:space="preserve">{escape(t)}</t></r>' for t, f in runs) + "</is></c>"
        if look.get("border"):
            for rr in range(r, r + rows):
                for cc in range(i, j):
                    self.cells[rr][cc] = f'<c r="{_col(cc)}{rr + 1}" s="{sid}"/>'
        self.cells[r][i] = xml
        if rows > 1 or j - i > 1:
            self.merges.append(f"{ref}:{_col(j - 1)}{r + rows}")

    def styles_xml(self) -> str:
        fmts = []
        for k in self.styles:
            if k[0] != "General" and k[0] not in fmts:
                fmts.append(k[0])
        fills = {"": 0, "green": 2, "yellow": 3}
        o = [_HEAD, f"<styleSheet {_NS}>"]
        if fmts:
            o.append(f'<numFmts count="{len(fmts)}">' + "".join(f'<numFmt numFmtId="{164 + i}" formatCode="{_attr(f)}"/>' for i, f in enumerate(fmts)) + "</numFmts>")
        o.append(f'<fonts count="{len(self.fonts)}">' + "".join(f'<font>{_font_xml(f, "name")}</font>' for f in self.fonts) + "</fonts>")
        o.append('<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' + "".join(
            f'<fill><patternFill patternType="solid"><fgColor rgb="{c}"/><bgColor indexed="64"/></patternFill></fill>' for c in ("FFC6EFCE", "FFFFF2AB")) + "</fills>")
        side = "".join(f'<{s} style="thin"><color rgb="FF000000"/></{s}>' for s in ("left", "right", "top", "bottom"))
        o.append(f'<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>{side}<diagonal/></border></borders>')
        o.append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
        o.append(f'<cellXfs count="{len(self.styles)}">')
        for fmt, font, fill, border, h, v, indent in self.styles:
            fid = 0 if fmt == "General" else 164 + fmts.index(fmt)
            fit = h.endswith("-fit")                                            # một dòng: thu chữ cho vừa, không xuống dòng
            align = (f' horizontal="{h.replace("-fit", "")}"' if h else "") + (f' vertical="{v}"' if v else "")
            align += (' shrinkToFit="1"' if fit else ' wrapText="1"') + (f' indent="{indent}"' if indent else "")
            o.append(f'<xf numFmtId="{fid}" fontId="{font}" fillId="{fills[fill]}" borderId="{int(border)}" xfId="0" applyNumberFormat="1" applyFont="1" '
                     f'applyFill="1" applyBorder="1" applyAlignment="1"><alignment{align}/></xf>')
        o.append('</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
        return "".join(o)

    def xml(self, page: Section) -> str:
        while self.cells and not self.cells[-1]:                                # đoạn rỗng sau bảng cuối
            self.cells.pop()
        cols = "".join(f'<col min="{i + 1}" max="{i + 1}" width="{_hundredths(w * 100 // 105)}" customWidth="1"/>' for i, w in enumerate(self.widths))
        rows = "".join(f'<row r="{r + 1}" ht="{_hundredths(self.heights[r] * 5)}" customHeight="1">' + "".join(c[i] for i in sorted(c)) + "</row>"
                       for r, c in enumerate(self.cells))
        breaks = sorted({b for b in self.breaks if 0 < b < len(self.cells)})
        short = min(page.page_w, page.page_h)
        margins = " ".join(f'{n}="{_hundredths(v * 100 // 1440)}"' for n, v in (("left", page.left), ("right", page.right), ("top", page.top), ("bottom", page.bottom)))
        return (f'{_HEAD}<worksheet {_NS}><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"/></sheetViews>'
                f'<sheetFormatPr defaultRowHeight="15"/><cols>{cols}</cols><sheetData>{rows}</sheetData>'
                + (f'<mergeCells count="{len(self.merges)}">' + "".join(f'<mergeCell ref="{m}"/>' for m in self.merges) + "</mergeCells>" if self.merges else "")
                + f'<pageMargins {margins} header="0.3" footer="0.3"/><pageSetup paperSize="{8 if short > 14000 else 11 if short < 10000 else 9}" '
                  f'fitToWidth="1" fitToHeight="0" orientation="{"landscape" if page.page_w > page.page_h else "portrait"}"/>'
                + (f'<rowBreaks count="{len(breaks)}" manualBreakCount="{len(breaks)}">' + "".join(f'<brk id="{b}" max="16383" man="1"/>' for b in breaks) + "</rowBreaks>" if breaks else "")
                + "</worksheet>")


def _put_para(sh: _Sheet, p: Para, r: int, rows: int, i: int, j: int, width: int, side=False):
    v = "top" if side else "center"
    if p.rule:                                                                  # đường kẻ ngắn: dãy gạch dưới cỡ 6 ở giữa
        font = sh.fonts[0]._replace(size=12)
        sh.put(r, 1, i, j, [("_" * max((width - p.left - p.right) * 10 // _char("_", font), 1), font)], h="center-fit", v=v)
        return
    if not p.runs:
        return
    one = p.align != "justify" and (side and _fits(p, width) or _lines(p.runs, width - p.left) == 1)
    sh.put(r, rows, i, j, p.runs, h=p.align + ("-fit" if one else ""), v=v, indent=(p.left + 67) // 135 if p.align in ("left", "justify") else 0)


def _put_table(sh: _Sheet, t: Table, at: list):
    """Bảng kẻ khung: mỗi hàng của bảng là một hàng Excel (nhiều hàng gộp lại nếu cao quá mức Excel cho)."""
    places = [{c.col: c for c in cells} for _, cells in t.rows]
    need, spans = [], {}
    for r, (_, cells) in enumerate(t.rows):
        need.append(379)
        for c in cells:
            if c.merge == "continue":
                continue
            n = 1
            while c.merge and r + n < len(t.rows) and c.col in places[r + n] and places[r + n][c.col].merge == "continue":
                n += 1
            runs = _flat(c.paras)
            spans[r, c.col] = (n, runs, _lines(runs, sh.span(at[c.col], at[c.col + c.span])[2]) * max([f.size for _, f in runs] + [24]) * 133 // 10 + 60)
            if n == 1:
                need[r] = max(need[r], spans[r, c.col][2])
    for (r, _), (n, _, h) in spans.items():                                     # ô gộp xuống nhiều hàng: thiếu chỗ thì hàng cuối cao thêm
        need[r + n - 1] += max(h - sum(need[r:r + n]), 0)
    start = []
    for h in need:
        k = (h + MAX_ROW - 1) // MAX_ROW
        start.append(len(sh.heights))
        for _ in range(k):
            sh.row((h + k - 1) // k)
    start.append(len(sh.heights))
    for r, (is_head, cells) in enumerate(t.rows):
        for c in cells:
            if (r, c.col) not in spans:
                if not any(q < r < q + spans[q, c.col][0] for q in range(r) if (q, c.col) in spans):       # «^^» lẻ: ô trống
                    spans[r, c.col] = (1, [], 0)
                else:
                    continue
            n, runs, _ = spans[r, c.col]
            i, j, _ = sh.span(at[c.col], at[c.col + c.span])
            marks = {f.color for _, f in runs}
            runs = [(text, f._replace(color="")) for text, f in runs]
            runs = [(("".join(text for text, _ in runs)), runs[0][1])] if len({f for _, f in runs}) == 1 else runs
            val = _number(c)
            head = is_head or (r == 0 and runs and all(f.bold for _, f in runs))
            align = c.paras[0].align if c.paras else "left"
            sh.put(start[r], start[r + n] - start[r], i, j, runs, val[0] if val else None, fmt=val[1] if val else "General",
                   fill="yellow" if "yellow" in marks else "green" if "green" in marks else "", border=True,
                   v="top" if start[r + n] - start[r] > n else "center",            # ô dài quá một hàng Excel: chữ bắt đầu từ trên
                   h="center" if head or (val and c.col == 0 and val[1] == "0") else align if align != "left" else "" if val else "left")      # cột đầu: số thứ tự


def build_xlsx(docx_path: Path, out_path: Path) -> int:
    """docx_path: file Word vừa dựng (Word căn chỉnh; bản không có vị trí chữ thì Word thường). Trả về số bảng kẻ khung."""
    sections = read_docx(docx_path)
    grid, places, right = _layout(sections)
    sh = _Sheet(grid)
    tables = [t for s in sections for t in s.blocks if isinstance(t, Table) and t.framed]
    for t in tables:                                                            # số, ngày không xuống dòng được: cột hẹp thì Excel hiện ####
        for _, cells in t.rows:
            for c in cells:
                if c.merge != "continue" and _number(c):
                    _, j, have = sh.span(places[id(t)][c.col], places[id(t)][c.col + c.span])
                    sh.widths[j - 1] += max(_width(_flat(c.paras)) * 21 // 20 + 200 - have, 0)
    for n, s in enumerate(sections):
        if n:
            sh.breaks.append(len(sh.heights))
        for b in s.blocks:
            if b == "page":
                sh.breaks.append(len(sh.heights))
            elif isinstance(b, Para):
                i, j, width = sh.span(0, right[s.text_w])
                h = _height(b, width)
                k = (h + MAX_ROW - 1) // MAX_ROW
                r = [sh.row((h + k - 1) // k) for _ in range(k)][0]
                _put_para(sh, b, r, k, i, j, width)
            elif b.framed:
                _put_table(sh, b, places[id(b)])
            else:                                                               # khối tiêu đề, chữ ký: mỗi đoạn một hàng, hai cột song song
                at = places[id(b)]
                for _, cells in b.rows:
                    for k in range(max(len(c.paras) for c in cells)):
                        todo = [(c.paras[k], *sh.span(at[c.col], at[c.col + c.span])) for c in cells if k < len(c.paras)]
                        r = sh.row(max(_height(p, w, True) for p, _, _, w in todo))
                        for p, i, j, w in todo:
                            _put_para(sh, p, r, 1, i, j, w, True)
    sheet = sh.xml(sections[0])
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ct = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    rels = f'{_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", f'{_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" '
                   'ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
                   f'<Override PartName="/xl/workbook.xml" ContentType="{ct}sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="{ct}styles+xml"/>'
                   f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{ct}worksheet+xml"/></Types>')
        z.writestr("_rels/.rels", f'{rels}<Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", f'{_HEAD}<workbook {_NS} xmlns:r="{rel}"><bookViews><workbookView/></bookViews><sheets><sheet name="{SHEET}" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", f'{rels}<Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/>'
                   f'<Relationship Id="rId2" Type="{rel}/styles" Target="styles.xml"/></Relationships>')
        z.writestr("xl/styles.xml", sh.styles_xml())
        z.writestr("xl/worksheets/sheet1.xml", sheet)
    return len(tables)
