"""Chuyển kết quả OCR (markdown đơn giản) thành file Word .docx."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Iterable, Optional

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_BREAK, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor

FONT_NAME = "Times New Roman"
FONT_SIZE = 13

_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
_INLINE_RE = re.compile(
    r"(\*\*\*[^*\n]+?\*\*\*|\*\*[^*\n]+?\*\*|__[^_\n]+?__|(?<![\w*])\*[^*\s][^*\n]*?\*(?![\w*])|`[^`\n]+`)"
)
_HEADING_RE = re.compile(r"^(#{1,6})\s+(.*?)\s*#*\s*$")
_BULLET_RE = re.compile(r"^(\s*)[*+•]\s+(.*)$")  # dòng "- ..." giữ nguyên gạch đầu dòng như văn bản gốc
_HR_RE = re.compile(r"^\s*([-*_])\s*(\1\s*){2,}$")
_FENCE_RE = re.compile(r"^\s*```")
# Ký tự đánh dấu do spell_correct.mark() chèn: chữ đã tự sửa (xanh lá) và chữ cần xem lại (vàng)
_MARKS = {"\ue000": WD_COLOR_INDEX.BRIGHT_GREEN, "\ue002": WD_COLOR_INDEX.YELLOW, "\ue001": None, "\ue003": None}
_MARK_SPLIT = re.compile("([\ue000-\ue003])")


def _clean(text: str) -> str:
    return _CTRL_RE.sub("", text.replace("\r\n", "\n").replace("\r", "\n"))


def _set_font(style_or_run, size=None, bold=None, color=None):
    font = style_or_run.font
    font.name = FONT_NAME
    if size:
        font.size = Pt(size)
    if bold is not None:
        font.bold = bold
    if color is not None:
        font.color.rgb = color
    rpr = style_or_run.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), FONT_NAME)


def _new_document() -> Document:
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin, section.right_margin = Cm(3), Cm(2)
    section.top_margin, section.bottom_margin = Cm(2), Cm(2)

    _set_font(doc.styles["Normal"], size=FONT_SIZE)
    doc.styles["Normal"].paragraph_format.space_after = Pt(6)
    black = RGBColor(0, 0, 0)
    for level, size in ((1, 16), (2, 15), (3, 14), (4, 13), (5, 13), (6, 13)):
        st = doc.styles[f"Heading {level}"]
        _set_font(st, size=size, bold=True, color=black)
        st.font.italic = False
        st.paragraph_format.space_before = Pt(8)
        st.paragraph_format.space_after = Pt(6)
    return doc


def _add_runs(paragraph, text: str, bold: bool, italic: bool, state: dict):
    """Thêm run, tô nền theo ký tự đánh dấu của spell_correct (state giữ màu đang mở giữa các phần)."""
    for piece in _MARK_SPLIT.split(text):
        if piece in _MARKS:
            state["color"] = _MARKS[piece]
            continue
        if not piece:
            continue
        run = paragraph.add_run(piece)
        if bold:
            run.bold = True
        if italic:
            run.italic = True
        if state.get("color") is not None:
            run.font.highlight_color = state["color"]


def _add_inline(paragraph, text: str, bold: bool = False):
    """Thêm văn bản có **đậm**, *nghiêng*, `code`, <br> vào đoạn."""
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.I)
    state: dict = {}
    for part in _INLINE_RE.split(text):
        if not part:
            continue
        b, i = bold, False
        if len(part) > 6 and part.startswith("***") and part.endswith("***"):
            part, b, i = part[3:-3], True, True
        elif len(part) > 4 and (
            (part.startswith("**") and part.endswith("**")) or (part.startswith("__") and part.endswith("__"))
        ):
            part, b = part[2:-2], True
        elif len(part) > 2 and part.startswith("*") and part.endswith("*"):
            part, i = part[1:-1], True
        elif len(part) > 2 and part.startswith("`") and part.endswith("`"):
            part = part[1:-1]
        _add_runs(paragraph, part, b, i, state)


def _split_row(line: str) -> list[str]:
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|"):
        line = line[:-1]
    return [c.strip() for c in line.split("|")]


def _is_table_sep(line: str) -> bool:
    """Dòng phân cách tiêu đề bảng markdown, vd '|---|:---:|' hoặc '---|---'."""
    s = line.strip()
    return "|" in s and "--" in s and re.fullmatch(r"[\s|:\-]+", s) is not None


MERGE_LEFT, MERGE_UP = "<<", "^^"   # ô gộp vào ô bên trái / phía trên (bảng kẻ khung dựng lại từ ảnh, bang_bieu.py)


def _table_text_width_mm(doc) -> float:
    sec = doc.sections[-1]
    try:
        return (sec.page_width - sec.left_margin - sec.right_margin) / 36000
    except TypeError:
        return 165.0


def _fit_widths(mm: list[float], limit: float, least=10.0) -> list[float]:
    """Độ rộng cột (mm): mỗi cột ít nhất least (một số, hay danh sách theo từng cột); bảng rộng hơn limit thì co phần
    vượt least của các cột."""
    leasts = least if isinstance(least, list) else [least] * len(mm)
    mm = [max(v, lo) for v, lo in zip(mm, leasts)]
    total = sum(mm)
    if total <= limit:
        return mm
    extra = sum(v - lo for v, lo in zip(mm, leasts))
    if extra > total - limit:
        k = 1 - (total - limit) / extra
        return [lo + (v - lo) * k for v, lo in zip(mm, leasts)]
    return [v * limit / total for v in mm]


def _least_widths(rows: list[list[str]], font_pt: float) -> list[float]:
    """Độ rộng tối thiểu từng cột (mm): từ dài nhất trong các ô một cột (chữ cỡ font_pt, ~0,65 em một ký tự, cộng lề
    ô ~4,2 mm) – «STT» in đậm không bị ngắt «ST / T»; trong khoảng 10-15 mm (mã dài thì cứ xuống dòng như cũ)."""
    out = []
    for k in range(len(rows[0])):
        longest = 0
        for r in rows:
            c = r[k]
            if c in (MERGE_LEFT, MERGE_UP) or (k + 1 < len(r) and r[k + 1] == MERGE_LEFT):
                continue
            words = re.split(r"\s+|<br>", re.sub(r"[*_]", "", c))
            longest = max([longest] + [len(w) for w in words])
        out.append(min(15.0, max(10.0, longest * 0.65 * font_pt * 0.3528 + 4.2)))
    return out


def _header_rows(rows: list[list[str]]) -> int:
    n = 1
    while n < len(rows) - 1 and MERGE_UP in rows[n]:
        n += 1
    return n


def _add_table(doc, lines: list[str], widths_mm: Optional[float] = None, font_pt: Optional[float] = None,
               center: bool = False, repeat_header: bool = False):
    """Bảng markdown -> bảng Word. Dòng phân cách sau hàng đầu: hàng đầu là tiêu đề (in đậm); dòng phân cách đứng
    TRƯỚC hàng đầu: chỉ mang độ rộng cột. Số gạch của dòng phân cách = độ rộng cột / 2 mm khi có từ 4 gạch trở
    lên ở cột nào đó (bảng dựng từ ảnh; mỗi cột ít nhất 10-15 mm theo từ dài nhất rồi co cả bảng cho vừa khổ giấy, chữ trong bảng cỡ 12
    hoặc font_pt); ô "<<" / "^^" gộp vào ô bên trái / phía trên. center: bảng ở giữa trang; repeat_header: hàng đầu lặp
    lại ở mỗi trang."""
    has_header = len(lines) > 1 and _is_table_sep(lines[1])
    seps = [l for l in lines[:2] if _is_table_sep(l)]
    rows = [_split_row(l) for l in lines if not _is_table_sep(l)]
    # ô chỉ toàn dấu * hoặc _ là lỗi sinh chữ của model -> để trống
    rows = [["" if re.fullmatch(r"[*_\s]*", c) else c for c in r] for r in rows]
    rows = [r for r in rows if any(c and c not in (MERGE_LEFT, MERGE_UP) for c in r)]
    if not rows:
        return
    n_cols = max(len(r) for r in rows)
    rows = [r + [""] * (n_cols - len(r)) for r in rows]
    table = doc.add_table(rows=len(rows), cols=n_cols)
    table.style = "Table Grid"
    if center:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
    if repeat_header and len(rows) > 1:                # tiêu đề gộp xuống hàng dưới thì lặp cả các hàng đó
        for i in range(_header_rows(rows)):
            table.rows[i]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    dashes = [c.count("-") for c in _split_row(seps[0])] if seps else []
    from_image = len(dashes) == n_cols and max(dashes) >= 4
    if from_image:
        mm = _fit_widths([d * 2.0 for d in dashes], widths_mm or _table_text_width_mm(doc),
                         _least_widths(rows, font_pt or 12))
        table.autofit = False
        for col, w in zip(table.columns, mm):
            col.width = Mm(w)
        for row in table.rows:
            for cell, w in zip(row.cells, mm):
                cell.width = Mm(w)
    for r_idx, row in enumerate(rows):
        for c_idx in range(n_cols):
            text = row[c_idx]
            if text in (MERGE_LEFT, MERGE_UP):
                continue
            cell = table.cell(r_idx, c_idx)
            par = cell.paragraphs[0]
            par.paragraph_format.space_after = Pt(0)
            _add_inline(par, text, bold=has_header and r_idx == 0)
            if from_image or font_pt:
                for run in par.runs:
                    run.font.size = Pt(font_pt or 12)
    # ô gộp: từ ô gốc kéo sang phải qua các "<<", xuống dưới qua các "^^"
    for r_idx, row in enumerate(rows):
        for c_idx in range(n_cols):
            if row[c_idx] in (MERGE_LEFT, MERGE_UP):
                continue
            c_end = c_idx
            while c_end + 1 < n_cols and row[c_end + 1] == MERGE_LEFT:
                c_end += 1
            r_end = r_idx
            while r_end + 1 < len(rows) and rows[r_end + 1][c_idx] == MERGE_UP:
                r_end += 1
            if c_end > c_idx or r_end > r_idx:
                try:
                    table.cell(r_idx, c_idx).merge(table.cell(r_end, c_end))
                except Exception:  # noqa: BLE001 – vùng gộp không chữ nhật (bảng sửa tay): bỏ qua
                    pass
    doc.add_paragraph()


def _is_table_line(line: str) -> bool:
    s = line.strip()
    return s.startswith("|") and s.count("|") >= 2


def _starts_table(lines: list[str], i: int) -> bool:
    """Bảng bắt đầu bằng dòng '| a | b |', hoặc dòng 'a | b' ngay trên dòng phân cách '---|---'."""
    if _is_table_line(lines[i]):
        return True
    return "|" in lines[i] and i + 1 < len(lines) and _is_table_sep(lines[i + 1])


def add_markdown(doc, text: str):
    lines = _clean(text).split("\n")
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if not stripped or _FENCE_RE.match(line) or _HR_RE.match(line):
            i += 1
            continue
        if _starts_table(lines, i):
            block = []
            while i < len(lines) and lines[i].strip() and "|" in lines[i]:
                block.append(lines[i])
                i += 1
            _add_table(doc, block)
            continue
        m = _HEADING_RE.match(stripped)
        if m:
            level = min(len(m.group(1)), 6)
            par = doc.add_heading(level=level)
            _add_inline(par, m.group(2).replace("**", ""))
            i += 1
            continue
        m = _BULLET_RE.match(line)
        if m:
            par = doc.add_paragraph(style="List Bullet")
            if len(m.group(1)) >= 2:
                par.paragraph_format.left_indent = Cm(1.5)
            _add_inline(par, m.group(2))
            i += 1
            continue
        # Dòng thường (kể cả "1. ...", "a) ..."): giữ nguyên số thứ tự gốc của văn bản
        par = doc.add_paragraph()
        _add_inline(par, stripped)
        i += 1


def build_docx(pages: Iterable[str], out_path: Path, page_break: bool = True) -> Path:
    """pages: danh sách văn bản của từng trang (theo thứ tự)."""
    doc = _new_document()
    first = True
    for text in pages:
        if not first and page_break:
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        add_markdown(doc, text or "")
        first = False
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path
