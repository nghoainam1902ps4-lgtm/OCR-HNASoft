"""Chuyển kết quả OCR (markdown đơn giản, như docx_export.py) thành file Excel .xlsx – bản C#: dotnet/OcrCore/XlsxExport.cs.

Hai bản phải ghi ra XML giống hệt nhau (kiem_tra_dong_bo.py so từng phần), nên không dùng thư viện Excel và không tính
bằng số thực: số trong ô được ghi thẳng từ chữ số đọc được.

- Mỗi bảng một trang tính, bắt đầu từ ô A1 để lọc / PivotTable được ngay; bảng kéo sang trang giấy sau (cuối trang này và
  đầu trang kế, cùng số cột, độ rộng cột gần giống) được nối lại, bỏ hàng tiêu đề lặp.
- Chữ ngoài bảng ở trang tính đầu «Văn bản»: số trang giấy, nội dung; chỗ có bảng là liên kết tới trang tính của bảng.
- Ô là số / phần trăm / ngày kiểu Việt Nam thì thành giá trị thật (value_of). Chỗ nào có thể hiểu hai cách, số thứ tự mục
  (1.1), mã số, số tài khoản thì giữ nguyên là chữ: thà để chữ còn hơn đổi sai số.
- Ô có chỗ đã sửa chính tả tô xanh lá, có chỗ cần xem lại tô vàng.
"""
from __future__ import annotations

import datetime
import re
import zipfile
from pathlib import Path
from typing import Iterable, NamedTuple, Optional
from xml.sax.saxutils import escape

from docx_export import (_BULLET_RE, _FENCE_RE, _HEADING_RE, _HR_RE, _INLINE_RE, MERGE_LEFT, MERGE_UP, _clean, _header_rows,
                         _is_table_sep, _split_row, _starts_table)

TEXT_SHEET = "Văn bản"
MAX_TEXT = 32767                          # số ký tự tối đa của một ô Excel
_MARK_RE = re.compile("[\ue000-\ue003]")
_GROUPED = re.compile(r"^([1-9][0-9]{0,2}(?:\.[0-9]{3})+)(?:,([0-9]{1,4}))?$")           # 17.350.000   1.234,56
_GROUPED_EN = re.compile(r"^([1-9][0-9]{0,2}(?:,[0-9]{3}){2,})(?:\.([0-9]{1,4}))?$")     # 17,350,000 (từ hai dấu phẩy trở lên)
_DECIMAL = re.compile(r"^(0|[1-9][0-9]{0,8}),([0-9]{1,2}|[0-9]{4})$")                    # 8,5 – ba số lẻ thì có thể là hàng nghìn: để chữ
_PERCENT = re.compile(r"^([0-9]{1,4})(?:[.,]([0-9]{1,4}))?\s?%$")
_INTEGER = re.compile(r"^(0|[1-9][0-9]{0,8})$")                                          # từ 10 chữ số liền: mã số, số tài khoản
_MONEY_UNIT = re.compile(r"^(.*[0-9])\s?(đồng|đ|VNĐ|VND)$")
_DATE = re.compile(r"^([0-9]{1,2})/([0-9]{1,2})/([0-9]{4})$")
_PAGE_NO = re.compile(r"^[-–\s]*[0-9]{1,4}[-–\s]*$")


class Table(NamedTuple):
    rows: list            # list[list[str]], đủ cột, còn "<<" / "^^"
    dashes: list          # độ rộng cột của bảng dựng từ ảnh (số gạch, 2 mm một gạch); [] nếu không có
    header: int           # số hàng tiêu đề
    first: int            # trang giấy đầu, cuối (từ 1)
    last: int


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


def plain(text: str) -> tuple:
    """Bỏ dấu markdown và ký tự đánh dấu chính tả -> (chữ, đậm cả ô, màu: "green" | "yellow" | None)."""
    color = "yellow" if "\ue002" in text else "green" if "\ue000" in text else None
    text = _MARK_RE.sub("", re.sub(r"<br\s*/?>", "\n", text, flags=re.I))
    out, bold_all, any_text = [], True, False
    for part in _INLINE_RE.split(text):
        if not part:
            continue
        bold = False
        if len(part) > 6 and part.startswith("***") and part.endswith("***"):
            part, bold = part[3:-3], True
        elif len(part) > 4 and ((part.startswith("**") and part.endswith("**")) or (part.startswith("__") and part.endswith("__"))):
            part, bold = part[2:-2], True
        elif len(part) > 2 and part.startswith("*") and part.endswith("*"):
            part = part[1:-1]
        elif len(part) > 2 and part.startswith("`") and part.endswith("`"):
            part = part[1:-1]
        if part.strip():
            any_text = True
            bold_all = bold_all and bold
        out.append(part)
    return "".join(out).strip()[:MAX_TEXT], bold_all and any_text, color


def _table(lines: list, page: int) -> Optional[Table]:
    has_header = len(lines) > 1 and _is_table_sep(lines[1])
    seps = [l for l in lines[:2] if _is_table_sep(l)]
    rows = [["" if re.fullmatch(r"[*_\s]*", c) else c for c in _split_row(l)] for l in lines if not _is_table_sep(l)]
    rows = [r for r in rows if any(c and c not in (MERGE_LEFT, MERGE_UP) for c in r)]
    if not rows:
        return None
    n = max(len(r) for r in rows)
    rows = [r + [""] * (n - len(r)) for r in rows]
    dashes = [c.count("-") for c in _split_row(seps[0])] if seps else []
    if len(dashes) != n or max(dashes) < 4:
        dashes = []
    return Table(rows, dashes, _header_rows(rows) if has_header and len(rows) > 1 else 0, page, page)


def parse(pages: Iterable[str]) -> list:
    """Các phần theo thứ tự: (trang, chữ) hoặc Table."""
    items: list = []
    for no, text in enumerate(pages, 1):
        lines = _clean(text or "").split("\n")
        i = 0
        while i < len(lines):
            line, stripped = lines[i], lines[i].strip()
            if not stripped or _FENCE_RE.match(line) or _HR_RE.match(line):
                i += 1
                continue
            if _starts_table(lines, i):
                block = []
                while i < len(lines) and lines[i].strip() and "|" in lines[i]:
                    block.append(lines[i])
                    i += 1
                t = _table(block, no)
                if t:
                    items.append(t)
                continue
            m = _HEADING_RE.match(stripped)
            if m:
                stripped = "**" + m.group(2).replace("**", "") + "**" if m.group(2) else ""
            else:
                m = _BULLET_RE.match(line)
                if m:
                    stripped = "• " + m.group(2)
            if stripped:
                items.append((no, stripped))
            i += 1
    return items


def _norm_row(row: list) -> str:
    return "|".join(re.sub(r"\s+", "", plain(c)[0]).lower() for c in row)


def _continues(a: Table, b: Table) -> bool:
    """b là phần sau của a ở trang giấy kế tiếp: cùng số cột, độ rộng từng cột gần giống."""
    if b.first != a.last + 1 or len(a.rows[0]) != len(b.rows[0]):
        return False
    if a.dashes and b.dashes:
        return sum(abs(x - y) for x, y in zip(a.dashes, b.dashes)) * 100 <= 12 * max(sum(a.dashes), sum(b.dashes))
    return a.header > 0 and _norm_row(a.rows[0]) == _norm_row(b.rows[0])


def join(items: list) -> list:
    """Nối bảng bị ngắt sang trang giấy sau (giữa hai phần chỉ có số trang)."""
    out: list = []
    for it in items:
        if isinstance(it, Table):
            k = len(out) - 1
            while k >= 0 and not isinstance(out[k], Table) and out[k][0] >= it.first - 1 and _PAGE_NO.match(plain(out[k][1])[0]):
                k -= 1
            if k >= 0 and isinstance(out[k], Table) and _continues(out[k], it):
                a, rows = out[k], it.rows
                head = [_norm_row(r) for r in a.rows[:max(a.header, 1)]]
                if [_norm_row(r) for r in rows[:len(head)]] == head:          # tiêu đề lặp lại ở trang sau
                    rows = rows[len(head):]
                out[k] = a._replace(rows=a.rows + rows, last=it.last)
                continue
        out.append(it)
    return out


# -------------------------------------------------------------------------------------------------- ghi .xlsx
_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


class _Styles:
    """Các kiểu ô đã dùng, đánh số theo thứ tự gặp."""

    def __init__(self):
        self.keys = [("General", False, None, False, "")]          # định dạng số, đậm, màu nền, kẻ khung, căn ngang

    def id(self, fmt="General", bold=False, fill=None, border=False, align="") -> int:
        key = (fmt, bold, fill, border, align)
        if key not in self.keys:
            self.keys.append(key)
        return self.keys.index(key)

    def xml(self) -> str:
        fmts = []
        for k in self.keys:
            if k[0] != "General" and k[0] not in fmts:
                fmts.append(k[0])
        fills = {None: 0, "head": 2, "green": 3, "yellow": 4}
        o = [_HEAD, f"<styleSheet {_NS}>"]
        if fmts:
            o.append(f'<numFmts count="{len(fmts)}">' + "".join(f'<numFmt numFmtId="{164 + i}" formatCode="{_attr(f)}"/>' for i, f in enumerate(fmts)) + "</numFmts>")
        font = '<sz val="11"/><color rgb="FF000000"/><name val="Times New Roman"/><family val="1"/>'
        o.append(f'<fonts count="3"><font>{font}</font><font><b/>{font}</font>'
                 '<font><u/><sz val="11"/><color rgb="FF0563C1"/><name val="Times New Roman"/><family val="1"/></font></fonts>')
        o.append('<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' + "".join(
            f'<fill><patternFill patternType="solid"><fgColor rgb="{c}"/><bgColor indexed="64"/></patternFill></fill>' for c in ("FFF1F3F5", "FFC6EFCE", "FFFFF2AB")) + "</fills>")
        side = "".join(f'<{s} style="thin"><color rgb="FF8A94A6"/></{s}>' for s in ("left", "right", "top", "bottom"))
        o.append(f'<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>{side}<diagonal/></border></borders>')
        o.append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
        o.append(f'<cellXfs count="{len(self.keys)}">')
        for fmt, bold, fill, border, align in self.keys:
            fid = 0 if fmt == "General" else 164 + fmts.index(fmt)
            fontid = 2 if align == "link" else 1 if bold else 0
            h = f' horizontal="{align}"' if align and align != "link" else ""
            o.append(f'<xf numFmtId="{fid}" fontId="{fontid}" fillId="{fills[fill]}" borderId="{int(border)}" xfId="0" applyNumberFormat="1" applyFont="1" '
                     f'applyFill="1" applyBorder="1" applyAlignment="1"><alignment{h} vertical="center" wrapText="1"/></xf>')
        o.append('</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
        return "".join(o)


def _attr(s: str) -> str:
    return escape(s, {'"': "&quot;"})


def _col(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _cell(ref: str, style: int, text: str = "", number: Optional[str] = None) -> str:
    if number is not None:
        return f'<c r="{ref}" s="{style}"><v>{number}</v></c>'
    if not text:
        return f'<c r="{ref}" s="{style}"/>'
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is></c>'


def _spans(rows: list) -> tuple:
    """Vùng gộp: origin[r][c] = (hàng, cột) của ô gốc, span[(r, c)] = (số hàng, số cột); ô «<<» / «^^» lẻ là ô trống."""
    n_cols = len(rows[0])
    origin = [[None] * n_cols for _ in rows]
    span = {}
    for r, row in enumerate(rows):
        for c in range(n_cols):
            if row[c] in (MERGE_LEFT, MERGE_UP) or origin[r][c] is not None:
                continue
            c_end = c
            while c_end + 1 < n_cols and row[c_end + 1] == MERGE_LEFT:
                c_end += 1
            r_end = r
            while r_end + 1 < len(rows) and rows[r_end + 1][c] == MERGE_UP:
                r_end += 1
            if any(origin[rr][cc] is not None for rr in range(r, r_end + 1) for cc in range(c, c_end + 1)):
                c_end, r_end = c, r
            span[(r, c)] = (r_end - r + 1, c_end - c + 1)
            for rr in range(r, r_end + 1):
                for cc in range(c, c_end + 1):
                    origin[rr][cc] = (r, c)
    return origin, span


def _lines_needed(text: str, width: int) -> int:
    return sum(max(1, (len(p) + width - 1) // width) for p in text.split("\n"))


def _table_sheet(t: Table, st: _Styles, active: bool) -> str:
    n_cols = len(t.rows[0])
    origin, span = _spans(t.rows)
    cells = [[plain(c) if c not in (MERGE_LEFT, MERGE_UP) else ("", False, None) for c in r] for r in t.rows]
    if t.dashes:
        widths = [min(70, max(7, d * 21 // 20 + 1)) for d in t.dashes]          # 2 mm ~ 1,05 ký tự
    else:
        widths = [min(60, max([7] + [len(p) + 2 for r in range(len(t.rows)) for p in cells[r][c][0].split("\n") if span.get((r, c), (1, 1))[1] == 1]))
                  for c in range(n_cols)]
    for c in range(n_cols):                                                     # số, ngày không xuống dòng được: cột hẹp thì Excel hiện ####
        widths[c] = max([widths[c]] + [len(cells[r][c][0]) + 3 for r in range(len(t.rows))
                                       if span.get((r, c), (1, 1))[1] == 1 and value_of(cells[r][c][0])])
    body, merges = [], []
    for r, row in enumerate(cells):
        out, need = [], 1
        for c in range(n_cols):
            o = origin[r][c] or (r, c)
            text, bold, color = cells[o[0]][o[1]] if origin[r][c] else ("", False, None)
            head = o[0] < t.header
            val = value_of(text)
            fill = color or ("head" if head else None)
            sid = st.id(val[1] if val else "General", bold or head, fill, True, "center" if head else "")
            if o == (r, c):
                rs, cs = span.get(o, (1, 1))
                if rs > 1 or cs > 1:
                    merges.append(f"{_col(c)}{r + 1}:{_col(c + cs - 1)}{r + rs}")
                if rs == 1:
                    need = max(need, _lines_needed(text, sum(widths[c:c + cs])))
                out.append(_cell(f"{_col(c)}{r + 1}", sid, text, val[0] if val else None))
            else:
                out.append(_cell(f"{_col(c)}{r + 1}", sid))
        body.append(f'<row r="{r + 1}" ht="{min(400, need * 15 + 3)}" customHeight="1">' + "".join(out) + "</row>")
    view = f'<sheetView{" tabSelected=" + chr(34) + "1" + chr(34) if active else ""} workbookViewId="0">'
    if 0 < t.header < len(t.rows):
        view += f'<pane ySplit="{t.header}" topLeftCell="A{t.header + 1}" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/>'
    cols = "".join(f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths))
    merge = f'<mergeCells count="{len(merges)}">' + "".join(f'<mergeCell ref="{m}"/>' for m in merges) + "</mergeCells>" if merges else ""
    return (f'{_HEAD}<worksheet {_NS}><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews>{view}</sheetView></sheetViews>'
            f'<sheetFormatPr defaultRowHeight="18"/><cols>{cols}</cols><sheetData>{"".join(body)}</sheetData>{merge}'
            f'<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>'
            f'<pageSetup paperSize="9" orientation="{"landscape" if sum(widths) > 95 else "portrait"}" fitToWidth="1" fitToHeight="0"/></worksheet>')


def _text_sheet(items: list, names: dict, numbers: list, st: _Styles, active: bool) -> str:
    head = st.id(bold=True, fill="head", border=True, align="center")
    body = [f'<row r="1" ht="18" customHeight="1">{_cell("A1", head, "Trang")}{_cell("B1", head, "Nội dung")}</row>']
    links = []
    for it in items:
        r = len(body) + 1
        if isinstance(it, Table):
            page, text, sid = it.first, "→ " + names[id(it)], st.id(align="link")
            links.append(f'<hyperlink ref="B{r}" location="{_attr(chr(39) + names[id(it)] + chr(39) + "!A1")}"/>')
        else:
            page = it[0]
            text, bold, color = plain(it[1])
            sid = st.id(bold=bold, fill=color)
        body.append(f'<row r="{r}" ht="{min(400, _lines_needed(text, 100) * 15 + 3)}" customHeight="1">{_cell(f"A{r}", st.id(align="center"), number=str(numbers[page - 1]))}{_cell(f"B{r}", sid, text)}</row>')
    link = "<hyperlinks>" + "".join(links) + "</hyperlinks>" if links else ""
    return (f'{_HEAD}<worksheet {_NS}><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView{" tabSelected=" + chr(34) + "1" + chr(34) if active else ""} workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/></sheetView></sheetViews>'
            f'<sheetFormatPr defaultRowHeight="18"/><cols><col min="1" max="1" width="7" customWidth="1"/><col min="2" max="2" width="105" customWidth="1"/></cols>'
            f'<sheetData>{"".join(body)}</sheetData>{link}<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>'
            '<pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/></worksheet>')


def build_xlsx(pages: Iterable[str], out_path: Path, sources: Optional[list] = None) -> int:
    """pages: văn bản từng trang (đã chèn ký tự đánh dấu chính tả nếu có); sources: (tên file, số trang trong file) của từng
    trang, để ghi đúng số trang khi chỉ OCR vài trang hoặc nhiều file (mỗi file có dòng tên riêng). Trả về số bảng."""
    pages = [p or "" for p in pages]
    numbers = [n for _, n in sources] if sources else list(range(1, len(pages) + 1))
    if sources and len({f for f, _ in sources}) > 1:
        pages = [f"**{f}**\n{p}" if i == 0 or sources[i - 1][0] != f else p for i, (p, (f, _)) in enumerate(zip(pages, sources))]
    items = join(parse(pages))
    tables = [it for it in items if isinstance(it, Table)]
    names = {id(t): f"Bảng {i} - tr {numbers[t.first - 1]}" + (f"-{numbers[t.last - 1]}" if t.last > t.first else "") for i, t in enumerate(tables, 1)}
    st = _Styles()
    active = 1 if len(tables) == 1 else 0                   # một bảng: mở ngay bảng đó; nhiều bảng: mở «Văn bản», mục lục có liên kết
    sheets = [(TEXT_SHEET, _text_sheet(items, names, numbers, st, active == 0))]
    sheets += [(names[id(t)], _table_sheet(t, st, active == 1)) for t in tables]
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    book = (f'{_HEAD}<workbook {_NS} xmlns:r="{rel}"><bookViews><workbookView activeTab="{active}"/></bookViews><sheets>' + "".join(
        f'<sheet name="{_attr(n)}" sheetId="{i}" r:id="rId{i}"/>' for i, (n, _) in enumerate(sheets, 1)) + "</sheets></workbook>")
    ct = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    types = (f'{_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" '
             'ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
             f'<Override PartName="/xl/workbook.xml" ContentType="{ct}sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="{ct}styles+xml"/>' + "".join(
                 f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="{ct}worksheet+xml"/>' for i in range(1, len(sheets) + 1)) + "</Types>")
    rels = f'{_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    book_rels = rels + "".join(f'<Relationship Id="rId{i}" Type="{rel}/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, len(sheets) + 1)) \
        + f'<Relationship Id="rId{len(sheets) + 1}" Type="{rel}/styles" Target="styles.xml"/></Relationships>'
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", types)
        z.writestr("_rels/.rels", f'{rels}<Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", book)
        z.writestr("xl/_rels/workbook.xml.rels", book_rels)
        z.writestr("xl/styles.xml", st.xml())
        for i, (_, xml) in enumerate(sheets, 1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", xml)
    return len(tables)
