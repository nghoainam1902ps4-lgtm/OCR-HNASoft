"""Xuất Word theo thể thức văn bản hành chính (Nghị định 30/2020/NĐ-CP) từ kết quả OCR.

Thông số lấy theo Nghị định 30 (cùng giá trị add-in Word VBTM dùng khi «Chuẩn hoá toàn văn bản»):
A4, lề trên/dưới 20 mm, trái 30 mm, phải 15 mm; Times New Roman; nội dung cỡ 14, căn đều hai bên, thụt đầu
dòng 10 mm, cách đoạn sau 6 pt, giãn dòng 1,15; quốc hiệu 13 in hoa đậm, tiêu ngữ 13 đậm gạch chân; tên cơ
quan 13 in hoa; tên loại văn bản 14 in hoa đậm; địa danh, ngày tháng 14 nghiêng; căn cứ 14 nghiêng;
«Nơi nhận» 12 đậm nghiêng, các dòng nơi nhận 11; chức vụ và họ tên người ký 14 đậm; số trang giữa đầu
trang, bỏ ở trang đầu.

Chỉ ĐỊNH DẠNG, không sửa chữ của bản OCR. Khối tiêu đề (cơ quan | quốc hiệu, số | ngày tháng) và khối chữ
ký (nơi nhận | người ký) được dựng lại thành bảng không viền, tách cột theo VỊ TRÍ chữ trên trang mà
Tesseract trả về (``Page.layout``) – văn bản OCR đã nối dòng thì hai cột trộn vào nhau. Không có vị trí
(Vintern) thì giữ các dòng đó như đoạn văn thường. Chữ trong hai khối này lấy từ lần đọc OCR, chưa qua bước
sửa chính tả.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable, Optional

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from docx_export import FONT_NAME, _add_inline, _add_table, _clean, _is_table_line, _set_font

# ----------------------------------------------------------------------------
# Thông số thể thức
# ----------------------------------------------------------------------------
PAGE_W, PAGE_H = 210, 297
MARGIN_TOP, MARGIN_BOTTOM, MARGIN_LEFT, MARGIN_RIGHT = 20, 20, 30, 15
TEXT_W = PAGE_W - MARGIN_LEFT - MARGIN_RIGHT   # 165 mm
BODY_PT = 14
HEADER_PT = 13
INDENT_MM = 10
LINE_SPACING = 1.15
SPACE_AFTER_PT = 6
RECIPIENT_HEAD_PT = 12
RECIPIENT_PT = 11
SIGN_LEFT_MM = 75                                 # cột «Nơi nhận» của khối chữ ký

MARKS = re.compile("[-]")              # ký tự đánh dấu của spell_correct.mark()


def norm(text: str) -> str:
    """Bỏ dấu, viết hoa, chỉ giữ chữ/số – để so khớp không phụ thuộc lỗi dấu của OCR."""
    text = unicodedata.normalize("NFD", MARKS.sub("", text))
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = text.replace("đ", "d").replace("Đ", "D").upper()
    return " ".join(re.sub(r"[^A-Z0-9/]+", " ", text).split())


# ----------------------------------------------------------------------------
# Nhận dạng thành phần (trên chuỗi đã norm())
# ----------------------------------------------------------------------------
NATIONAL = re.compile(r"CONG\s*HO\w*\s*XA\s*HOI|XA\s*HOI\s*CHU\s*NGHIA|DANG\s*CONG\s*SAN\s*VIET\s*NAM|DOAN\s*TNCS\s*HO\s*CHI\s*MINH|THANH\s*NIEN\s*CONG\s*SAN\s*HO\s*CHI")
MOTTO = re.compile(r"DOC\s*LAP\b.*\bHANH\s*PHUC|DOC\s*LAP\s*TU\s*DO|TU\s*DO\s*HANH\s*PHUC")
DOC_DATE = re.compile(r"\bNGAY\b.{0,14}THANG.{0,14}NAM\b")   # «Hà Nội, ngày … tháng … năm …»
DOC_NUMBER = re.compile(r"^SO\b")
SUBJECT = re.compile(r"^(V\s*/\s*V|VIV|VE VIEC)\b")
# Dấu «CÔNG VĂN ĐẾN» đóng khi nhận văn bản; ngày trong dấu bắt đầu bằng «Ngày», ngày văn bản có địa danh trước
STAMP = re.compile(r"VAN\s*DEN\b|BANK\s*CN\b|^DEN\s*SO\b|^NGAY\b")
DOC_TYPES = (
    "QUYET DINH", "THONG BAO", "THU CONG TAC", "KE HOACH", "BAO CAO", "TO TRINH", "DANH SACH",
    "BIEN BAN", "HUONG DAN", "QUY CHE", "QUY DINH", "CHUONG TRINH", "NGHI QUYET", "CHI THI", "GIAY MOI",
    "GIAY UY QUYEN", "GIAY DE NGHI", "GIAY GIOI THIEU", "DON ", "PHIEU", "HOP DONG", "THONG TRI", "DE AN",
    "PHUONG AN", "LICH CONG TAC", "CONG DIEN", "BAN GHI NHO", "BAN THOA THUAN", "THONG CAO", "TO TRINH",
    "BANG KE", "BANG TONG HOP",
)
TITLE = re.compile(r"^(" + "|".join(re.escape(t.strip()) for t in DOC_TYPES) + r")\b")
GREETING = re.compile(r"^KINH\s*G\w{0,3}\b")
LEGAL_BASIS = re.compile(r"^(CAN\s*CU|XET\s+DE\s+NGHI|THEO\s+DE\s+NGHI)\b")
ARTICLE = re.compile(r"^DIEU\s*\d+")
CHAPTER = re.compile(r"^(CHUONG|PHAN(\s+THU)?)\s+([IVXLC]+|\d+|[A-Z]+)\b")
SECTION = re.compile(r"^(TIEU\s+)?MUC\s+\d+")
ROMAN = re.compile(r"^[IVX]{1,4}\s")
RECIPIENTS = re.compile(r"^NOI\s*NHAN\b")
AUTHORITY = re.compile(r"^(TM|KT|TL|TUQ|Q)\s*[.\s]|^(T|K)\s*/\s*(M|T|L)\b")
SIGNER_TITLES = (
    "GIAM DOC", "PHO GIAM DOC", "TONG GIAM DOC", "PHO TONG GIAM DOC", "CHU TICH", "PHO CHU TICH", "TRUONG BAN",
    "PHO TRUONG BAN", "BI THU", "PHO BI THU", "TRUONG PHONG", "PHO TRUONG PHONG", "KE TOAN TRUONG", "LAP BANG",
    "NGUOI LAP", "TRUONG DOAN", "CHANH VAN PHONG", "THU TRUONG", "TRUONG CHI NHANH", "TRUONG DAI DIEN",
    "XAC NHAN", "PHE DUYET", "THU KY", "CHU TOA",
)
SIGNER = re.compile(r"^(" + "|".join(re.escape(t.strip()) for t in SIGNER_TITLES) + r")\b")


def upper_ratio(text: str) -> float:
    letters = [c for c in MARKS.sub("", text) if c.isalpha()]
    return sum(c.isupper() for c in letters) / len(letters) if letters else 0.0


def alnum_count(text: str) -> int:
    return sum(ch.isalnum() for ch in text)


def is_title(text: str) -> bool:
    n = norm(text)
    return bool(TITLE.match(n)) and len(n) <= 90 and upper_ratio(text) >= 0.7 and not STAMP.search(n)


def from_anchor(text: str, test, max_skip: int = 6) -> Optional[str]:
    """Phần của text bắt đầu từ từ thứ j (j <= max_skip) mà test(phần còn lại) đúng – bỏ chữ rác đứng trước
    (ghi chú tay, số đóng dấu: «V/ cê 41/ nà 2 Kính gửi: …», «7F THƯ CÔNG TÁC»)."""
    toks = list(re.finditer(r"\S+", text))
    for j, m in enumerate(toks[: max_skip + 1]):
        rest = text[m.start():]
        if test(rest):
            return rest
    return None


def body_anchor(text: str) -> Optional[str]:
    """Phần đầu nội dung văn bản (tên loại, Kính gửi, Căn cứ, Điều) trong một đoạn, nếu có."""
    return from_anchor(text, lambda t: is_title(t) or bool(GREETING.match(norm(t)) or LEGAL_BASIS.match(norm(t))
                                                         or ARTICLE.match(norm(t))))


def is_signature_anchor(text: str) -> bool:
    n = norm(text)
    if RECIPIENTS.match(n) or AUTHORITY.match(n):
        return True
    return bool(SIGNER.match(n)) and upper_ratio(text) >= 0.7 and len(n) <= 45


# ----------------------------------------------------------------------------
# Vị trí chữ trên trang: tách cột
# ----------------------------------------------------------------------------
@dataclass
class VLine:
    top: int
    bottom: int
    words: list            # [[trái, phải, chữ], ...]

    @property
    def text(self) -> str:
        return " ".join(w[2] for w in self.words)


def vlines(layout: Optional[dict]) -> list[VLine]:
    if not layout:
        return []
    out = [VLine(l["top"], l["bottom"], sorted(l["words"], key=lambda w: w[0])) for l in layout["lines"]]
    return sorted(out, key=lambda l: (l.top, l.words[0][0]))


def segments(line: VLine, width: int) -> list[tuple[float, str]]:
    """Chia một dòng thành các đoạn cách nhau xa (cột); mỗi đoạn: (tâm theo chiều ngang / chiều rộng trang, chữ)."""
    h = max(line.bottom - line.top, 1)
    groups, cur = [], [line.words[0]]
    for w in line.words[1:]:
        if w[0] - cur[-1][1] > 1.5 * h:
            groups.append(cur)
            cur = [w]
        else:
            cur.append(w)
    groups.append(cur)
    return [(((g[0][0] + g[-1][1]) / 2) / width, " ".join(w[2] for w in g)) for g in groups]


def split_columns(lines: list[VLine], width: int, with_pos: bool = False):
    """Dòng của cột trái và cột phải (theo thứ tự trên xuống). Đoạn nằm giữa trang thuộc cột trái nếu tâm < 50%.
    with_pos: mỗi dòng là (trên, dưới, chữ) thay vì chữ."""
    left, right = [], []
    for line in lines:
        for center, text in segments(line, width):
            (left if center < 0.5 else right).append((line.top, line.bottom, text) if with_pos else text)
    return left, right


def match_vline(lines: list[VLine], text: str, start: int = 0, stop: Optional[int] = None) -> Optional[int]:
    """Chỉ số dòng (trong lines[start:stop]) chứa đầu của text (3 từ đầu sau norm)."""
    key = norm(text).split()[:3]
    if not key:
        return None
    k = " ".join(key)
    for i in range(start, len(lines) if stop is None else min(stop, len(lines))):
        if k in norm(lines[i].text):
            return i
    return None


def find_in_paragraphs(paras: list[str], text: str, start: int = 0, reverse: bool = False) -> Optional[tuple[int, int]]:
    """(chỉ số đoạn, vị trí ký tự) nơi bắt đầu text trong các đoạn văn bản OCR đã nối dòng.

    So 3 từ liên tiếp (sau norm) bắt đầu từ từ thứ 0, 1, 2 hoặc 3 của text: lần đọc kỹ (bỏ phiếu) có thể đổi
    một hai từ so với lần đọc chính mà vị trí chữ lấy từ đó."""
    want = norm(text).split()
    order = list(range(len(paras) - 1, start - 1, -1) if reverse else range(start, len(paras)))
    for off in range(min(4, max(len(want) - 2, 1))):
        key = want[off:off + 3]
        if not key:
            break
        for i in order:
            toks = [(m.start(), norm(m.group())) for m in re.finditer(r"\S+", paras[i])]
            toks = [(pos, t) for pos, t in toks if t]
            flat = [t for _, t in toks]
            for j in range(len(flat)):
                if " ".join(flat[j:j + len(key) + 2]).startswith(" ".join(key)):
                    return i, toks[max(j - off, 0)][0]
    return None


# ----------------------------------------------------------------------------
# Phân tích một trang
# ----------------------------------------------------------------------------
@dataclass
class Header:
    stamp: list = field(default_factory=list)          # dấu «Công văn đến» – giữ nguyên, chữ nhỏ ở đầu trang
    agency: list = field(default_factory=list)          # ô trên trái
    number: list = field(default_factory=list)          # ô dưới trái: số, V/v
    national: list = field(default_factory=list)        # ô trên phải: quốc hiệu, tiêu ngữ
    date: list = field(default_factory=list)            # ô dưới phải: địa danh, ngày tháng


@dataclass
class Signature:
    left: list = field(default_factory=list)            # nơi nhận
    titles: list = field(default_factory=list)          # quyền hạn, chức vụ người ký
    name: str = ""                                      # họ tên người ký


@dataclass
class PageParts:
    header: Optional[Header]
    body: list                                          # các đoạn văn bản (còn ký tự đánh dấu chính tả)
    signature: Optional[Signature]


def _clean_segment(text: str) -> Optional[str]:
    text = text.strip()
    return text if alnum_count(text) >= 3 else None


def parse_header(lines: list[VLine], width: int) -> Optional[tuple[Header, int, str]]:
    """Khối tiêu đề ở đầu trang -> (Header, chỉ số dòng bắt đầu nội dung, chữ đầu nội dung) hoặc None."""
    qh = next((i for i, l in enumerate(lines[:20])
               if any(NATIONAL.search(norm(t)) for _, t in segments(l, width))), None)
    if qh is None:
        return None
    end = anchor = None
    for i in range(qh + 1, min(len(lines), qh + 20)):
        segs = segments(lines[i], width)
        anchor = next((a for a in (body_anchor(t) for _, t in segs) if a), None)
        if anchor:
            end = i
            break
        # dòng chữ dài, một cột (đoạn văn): hết khối tiêu đề
        if len(segs) == 1 and (lines[i].words[-1][1] - lines[i].words[0][0]) > 0.6 * width \
                and not DOC_DATE.search(norm(lines[i].text)):
            end, anchor = i, segs[0][1]
            break
    if end is None:
        return None
    header = Header()
    for line in lines[:qh]:                          # trên quốc hiệu: dấu «Công văn đến», ghi chú tay
        header.stamp += [t for _, t in segments(line, width) if _clean_segment(t)]
    left, right = split_columns(lines[qh:end], width)
    for text in right:
        n = norm(text)
        if not _clean_segment(text):
            continue
        if header.date or STAMP.search(n):           # sau dòng ngày tháng ở cột phải chỉ còn dấu đến
            header.stamp.append(text)
        elif DOC_DATE.search(n):
            header.date.append(text)
        else:
            header.national.append(text)
    for text in left:
        n = norm(text)
        if not _clean_segment(text):
            continue
        if STAMP.search(n):
            header.stamp.append(text)
        elif DOC_NUMBER.match(n) or SUBJECT.match(n) or header.number:
            header.number.append(text)
        elif DOC_DATE.search(n) and not header.date:
            header.date.append(text)
        else:
            header.agency.append(text)
    if not header.national or not (header.agency or header.number):
        return None
    return header, end, anchor


def parse_signature(lines: list[VLine], width: int, after: int) -> Optional[tuple[Signature, int]]:
    """Khối chữ ký ở cuối trang -> (Signature, chỉ số dòng bắt đầu khối) hoặc None."""
    start = None
    lo = max(after, len(lines) - 25)
    for i in range(lo, len(lines)):
        if any(is_signature_anchor(t) for _, t in segments(lines[i], width)):
            start = i
            break
    if start is None:
        return None
    left, right_pos = split_columns(lines[start:], width, with_pos=True)
    sig = Signature(left=[t for t in (_clean_segment(x[2]) for x in left) if t])
    right_pos = [r for r in right_pos if _clean_segment(r[2])]
    right = [r[2] for r in right_pos]
    # Quyền hạn, chức vụ: các dòng IN HOA liền nhau ở đầu cột phải; dưới đó là khoảng trống ký, con dấu
    # (chữ trong con dấu cũng IN HOA nhưng cách xa) rồi mới đến họ tên
    titles = []
    for k, (top, bottom, t) in enumerate(right_pos):
        if upper_ratio(t) < 0.7:
            break
        if k and top - right_pos[k - 1][1] > 1.2 * (bottom - top):
            break
        titles.append(t)
    # Họ tên: dòng cuối cùng của cột phải có 2–5 từ Viết Hoa Đầu Từ (giữa chức vụ và họ tên là chữ ký, con dấu)
    for t in reversed(right[len(titles):]):
        words = t.split()
        if 2 <= len(words) <= 5 and all(w[:1].isupper() and w[1:].islower() for w in words if w.isalpha()) \
                and all(w.isalpha() for w in words):
            sig.name = t
            break
    sig.titles = titles if (titles or sig.name) else right
    if not sig.left and not sig.titles:
        return None
    return sig, start


def split_page(text: str, layout: Optional[dict]) -> PageParts:
    paras = [p.strip() for p in _clean(text).split("\n") if p.strip()]
    lines = vlines(layout)
    width = (layout or {}).get("width") or 1
    header = None
    body_from = (0, 0)
    sig = None
    body_to = (len(paras), 0)
    if lines:
        hp = parse_header(lines, width)
        first_body = 0
        if hp:
            header, end, boundary = hp
            first_body = end
            pos = find_in_paragraphs(paras, boundary)
            if pos is None:
                header = None
            else:
                body_from = pos
        sp = parse_signature(lines, width, first_body)
        if sp:
            sig, start = sp
            anchor = next(t for _, t in segments(lines[start], width) if is_signature_anchor(t))
            first_seg = segments(lines[start], width)[0][1]
            pos = find_in_paragraphs(paras, first_seg, start=body_from[0], reverse=True)
            if pos is None:
                pos = find_in_paragraphs(paras, anchor, start=body_from[0], reverse=True)
            if pos is None or pos < body_from:
                sig = None
            else:
                body_to = pos
    # Chữ của khối tiêu đề / chữ ký mà Tesseract đọc lệch thứ tự (vd dòng «Số: …» đứng sau tên loại văn bản)
    # đã nằm trong bảng: bỏ khỏi phần nội dung
    placed = set()
    if header:
        placed |= {norm(t) for t in header.agency + header.number + header.national + header.date + header.stamp}
    if sig:
        placed |= {norm(t) for t in sig.left + sig.titles + [sig.name] if t}
    placed.discard("")
    body = []
    for i in range(body_from[0], body_to[0] + 1):
        if i >= len(paras):
            break
        p = paras[i]
        a = body_from[1] if i == body_from[0] else 0
        b = body_to[1] if i == body_to[0] else len(p)
        if i == body_to[0] and sig is None:
            b = len(p)
        piece = p[a:b].strip()
        if piece and alnum_count(piece) >= 2 and norm(piece) not in placed:   # bỏ dòng rác 1 ký tự (nét chữ ký)
            body.append(piece)
    return PageParts(header, body, sig)


# ----------------------------------------------------------------------------
# Vai trò từng đoạn nội dung
# ----------------------------------------------------------------------------
def classify(body: list[str]) -> list[tuple[str, str]]:
    """Vai trò từng đoạn: title (tên loại), subtitle (trích yếu), subtitle_note («(Kèm theo …)»), issuer (thẩm
    quyền ban hành: dòng IN HOA sau trích yếu của quyết định), greeting/greeting_item (Kính gửi), basis (căn cứ),
    chapter/section/article/roman (Chương, Mục, Điều, I.), heading (tên loại lặp lại, vd «QUYẾT ĐỊNH:» trước các
    Điều), page_number, body."""
    out: list[tuple[str, str]] = []
    in_title = False
    seen_title = False
    after_greeting = False
    subject_left = 0
    for i, text in enumerate(body):
        n = norm(text)
        role = "body"
        if is_title(text):
            if seen_title:
                role, in_title = "heading", False
            else:
                role, in_title, subject_left, seen_title = "title", True, 4, True
        elif in_title and subject_left > 0 and not (GREETING.match(n) or LEGAL_BASIS.match(n) or ARTICLE.match(n)
                                                   or ROMAN.match(n) or re.match(r"^\d+\s", n)) \
                and len(text) <= 160 and not text.rstrip().endswith((".", ";")):
            prev = out[-1][0] if out else ""
            if text.startswith("("):
                role, subject_left = "subtitle_note", 0          # «(Kèm theo …)» kết thúc phần tên văn bản
            elif prev == "subtitle" and upper_ratio(text) >= 0.9 and upper_ratio(out[-1][1]) < 0.9:
                role = "issuer"                                   # «BAN THƯỜNG VỤ …», «GIÁM ĐỐC …»
            elif prev == "issuer":
                role = "issuer"
            else:
                role = "subtitle"
            subject_left -= 1
        else:
            in_title = False
            if GREETING.match(n):
                role, after_greeting = "greeting", True
                out.append((role, text))
                continue
            if after_greeting and text.lstrip().startswith(("-", "+", "–")):
                out.append(("greeting_item", text))
                continue
            after_greeting = False
            if LEGAL_BASIS.match(n):
                role = "basis"
            elif CHAPTER.match(n) and len(text) <= 80:
                role = "chapter"
            elif SECTION.match(n) and len(text) <= 120:
                role = "section"
            elif ARTICLE.match(n):
                role = "article"
            elif ROMAN.match(n) and len(text) <= 160:
                role = "roman"
            elif re.fullmatch(r"[-–\s]*\d{1,3}[-–\s]*", MARKS.sub("", text)) and i == 0:
                role = "page_number"
        out.append((role, text))
    return out


# ----------------------------------------------------------------------------
# Dựng Word
# ----------------------------------------------------------------------------
def _fmt(par, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=True, before=0, after=SPACE_AFTER_PT, spacing=LINE_SPACING,
         left_mm=0):
    pf = par.paragraph_format
    pf.alignment = align
    pf.first_line_indent = Mm(INDENT_MM) if indent else Mm(0)
    pf.left_indent = Mm(left_mm)
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = spacing
    pf.widow_control = True


def _runs(par, text: str, size=BODY_PT, bold=False, italic=False, underline=False):
    _add_inline(par, text, bold=bold)
    for run in par.runs:
        run.font.size = Pt(size)
        run.font.name = FONT_NAME
        if italic:
            run.italic = True
        if underline:
            run.underline = True


def _short_rule(container, width_mm: float, total_mm: float):
    """Đường kẻ ngang ngắn ở giữa (dưới tên cơ quan, dưới trích yếu): đoạn rỗng có viền dưới."""
    par = container.add_paragraph()
    side = max((total_mm - width_mm) / 2, 0)
    pf = par.paragraph_format
    pf.left_indent, pf.right_indent = Mm(side), Mm(side)
    pf.first_line_indent = Mm(0)
    pf.space_before, pf.space_after = Pt(0), Pt(4)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    run = par.add_run()
    run.font.size = Pt(2)
    ppr = par._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    for k, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", "000000")):
        bottom.set(qn(k), v)
    bdr.append(bottom)
    ppr.append(bdr)
    return par


def _text_mm(text: str, size_pt: float, bold: bool) -> float:
    """Chiều rộng ước lượng (mm) của dòng chữ Times New Roman."""
    try:
        from PIL import ImageFont

        font = ImageFont.truetype("timesbd.ttf" if bold else "times.ttf", int(size_pt * 10))
        return font.getlength(MARKS.sub("", text)) / 10 * 25.4 / 72
    except Exception:  # noqa: BLE001
        return len(text) * size_pt * 0.6 * 25.4 / 72


def _borderless(table, widths_mm: list[float]):
    tbl = table._tbl
    tblpr = tbl.tblPr
    for tag in ("w:tblBorders",):
        old = tblpr.find(qn(tag))
        if old is not None:
            tblpr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tblpr.append(borders)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblpr.append(layout)
    mar = OxmlElement("w:tblCellMar")
    for side in ("left", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), "0")
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblpr.append(mar)
    table.autofit = False
    for row in table.rows:
        for cell, w in zip(row.cells, widths_mm):
            cell.width = Mm(w)
    for col, w in zip(table.columns, widths_mm):
        col.width = Mm(w)


def _cell_lines(cell, lines: list[str], size, bold=False, italic=False, underline_idx=(), first=True,
                before=0):
    for k, text in enumerate(lines):
        par = cell.paragraphs[0] if first and k == 0 else cell.add_paragraph()
        _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=before if k == 0 else 0, after=0, spacing=1.0)
        _runs(par, text, size=size, bold=bold, italic=italic, underline=k in underline_idx)


def add_header(doc, h: Header):
    if h.stamp:
        par = doc.add_paragraph()
        _fmt(par, WD_ALIGN_PARAGRAPH.LEFT, indent=False, after=4, spacing=1.0)
        _runs(par, " – ".join(h.stamp), size=9, italic=True)
    # Tên cơ quan: «VÀ …» (hay dòng bắt đầu chữ thường) là phần tiếp của dòng trên. Có từ 2 cơ quan trở lên thì
    # cơ quan đầu là cơ quan cấp trên (chữ thường, cỡ 12), các dòng sau là cơ quan ban hành (đậm, cỡ 13).
    agency = h.agency or [""]
    unit, units = 0, []
    for k, text in enumerate(agency):
        if k and not (norm(text).startswith("VA ") or text[:1].islower()):
            unit += 1
        units.append(unit)
    style = [(12, False) if unit and u == 0 else (HEADER_PT, True) for u in units]
    need_right = max([_text_mm(t, HEADER_PT, True) for t in h.national]
                     + [_text_mm(t, BODY_PT, False) for t in h.date] + [0]) + 3
    right_w = min(max(need_right, 95), 110)
    left_w = TEXT_W - right_w

    def need(st):
        return max([_text_mm(t, sz, b) for t, (sz, b) in zip(agency, st)]
                   + [_text_mm(t, HEADER_PT, False) for t in h.number[:1]] + [0]) + 3

    need_left = need(style)
    if need_left > left_w + 20:                 # tên cơ quan dài: cỡ 12 (Nghị định 30 cho phép 12–13)
        style = [(12, bold) for _, bold in style]
        need_left = need(style)
    shift = 0.0
    if need_left > left_w:                      # kéo bảng sang lề trái (lề trái 30 mm) cho vừa tên cơ quan
        shift = min(need_left - left_w, 20)
        left_w += shift
    table = doc.add_table(rows=2, cols=2)
    _borderless(table, [left_w, right_w])
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    if shift:
        ind = OxmlElement("w:tblInd")
        ind.set(qn("w:w"), str(int(-shift / 25.4 * 1440)))
        ind.set(qn("w:type"), "dxa")
        table._tbl.tblPr.append(ind)
    c_agency, c_nat = table.cell(0, 0), table.cell(0, 1)
    c_num, c_date = table.cell(1, 0), table.cell(1, 1)
    for k, (text, (size, bold)) in enumerate(zip(agency, style)):
        par = c_agency.paragraphs[0] if k == 0 else c_agency.add_paragraph()
        _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=0, spacing=1.0)
        _runs(par, text, size=size, bold=bold)
    if h.agency:
        _short_rule(c_agency, min(_text_mm(agency[-1], HEADER_PT, True) * 0.45, left_w * 0.5), left_w)
    motto = [k for k, t in enumerate(h.national) if MOTTO.search(norm(t))]
    for k, text in enumerate(h.national or [""]):
        par = c_nat.paragraphs[0] if k == 0 else c_nat.add_paragraph()
        _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=0, spacing=1.0)
        _runs(par, text, size=HEADER_PT, bold=True, underline=k in motto)
    # Số/ký hiệu một dòng; trích yếu công văn (V/v …) các dòng nối thành một đoạn cỡ 12 cho Word tự xuống dòng
    number = h.number or [""]
    if len(number) > 1 and not SUBJECT.match(norm(number[0])):
        number = [number[0], " ".join(number[1:])]
    elif len(number) > 1:
        number = [" ".join(number)]
    for k, text in enumerate(number):
        par = c_num.paragraphs[0] if k == 0 else c_num.add_paragraph()
        is_subject = bool(SUBJECT.match(norm(text))) or k > 0
        _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6 if k == 0 else 2, after=0, spacing=1.0)
        _runs(par, text, size=12 if is_subject else HEADER_PT)
    for k, text in enumerate(h.date or [""]):
        par = c_date.paragraphs[0] if k == 0 else c_date.add_paragraph()
        _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6 if k == 0 else 0, after=0, spacing=1.0)
        _runs(par, text, size=BODY_PT, italic=True)
    gap = doc.add_paragraph()
    _fmt(gap, indent=False, after=0, spacing=1.0)


def add_body(doc, items: list[tuple[str, str]]):
    rule_after = None
    for k, (role, text) in enumerate(items):
        if role == "page_number":
            continue
        if _is_table_line(text):
            _add_table(doc, [text])
            continue
        par = doc.add_paragraph()
        if role == "title":
            _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6, after=0)
            _runs(par, text, bold=True)
            rule_after = k
        elif role == "subtitle":
            _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=0)
            _runs(par, text, bold=True)
            rule_after = k
        elif role == "subtitle_note":
            _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=0)
            _runs(par, text, italic=True)
            rule_after = k
        elif role in ("issuer", "heading"):
            _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6)
            _runs(par, text, bold=True)
        elif role == "greeting":
            _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6)
            _runs(par, text)
        elif role == "greeting_item":
            _fmt(par, WD_ALIGN_PARAGRAPH.LEFT, indent=False, after=0, left_mm=45)
            _runs(par, text)
        elif role == "basis":
            _fmt(par)
            _runs(par, text, italic=True)
        elif role in ("chapter", "section"):
            _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6)
            _runs(par, text, bold=True)
        elif role == "article":
            _fmt(par)
            if len(text) <= 160:
                _runs(par, text, bold=True)
            else:
                m = re.match(r"\s*\S+\s+\S+?[.:]?\s", text)
                head = m.group(0) if m else ""
                _runs(par, head, bold=True)
                tail = doc.add_paragraph()   # nối phần còn lại vào cùng đoạn
                _runs(tail, text[len(head):])
                for r in tail.runs:
                    par._p.append(r._r)
                tail._p.getparent().remove(tail._p)
        elif role == "roman":
            _fmt(par)
            _runs(par, text, bold=True)
        else:
            _fmt(par)
            _runs(par, text)
        if rule_after == k and (k + 1 >= len(items) or items[k + 1][0] not in ("subtitle", "subtitle_note", "title")):
            width = min(max(_text_mm(MARKS.sub("", text), BODY_PT, True) * 0.4, 30), 60)
            _short_rule(doc, width, TEXT_W)
            rule_after = None


def add_signature(doc, sig: Signature):
    right_w = TEXT_W - SIGN_LEFT_MM
    table = doc.add_table(rows=1, cols=2)
    _borderless(table, [SIGN_LEFT_MM, right_w])
    trpr = table.rows[0]._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:cantSplit"))           # không tách khối chữ ký sang hai trang
    left, right = table.cell(0, 0), table.cell(0, 1)
    for k, text in enumerate(sig.left or [""]):
        par = left.paragraphs[0] if k == 0 else left.add_paragraph()
        _fmt(par, WD_ALIGN_PARAGRAPH.LEFT, indent=False, before=6 if k == 0 else 0, after=0, spacing=1.0)
        if RECIPIENTS.match(norm(text)):
            _runs(par, text, size=RECIPIENT_HEAD_PT, bold=True, italic=True)
        else:
            _runs(par, text, size=RECIPIENT_PT)
    lines = sig.titles or [""]
    for k, text in enumerate(lines):
        par = right.paragraphs[0] if k == 0 else right.add_paragraph()
        _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6 if k == 0 else 0, after=0, spacing=1.0)
        _runs(par, text, bold=True)
    if sig.name:
        for _ in range(3):
            blank = right.add_paragraph()
            _fmt(blank, WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=0, spacing=1.0)
        par = right.add_paragraph()
        _fmt(par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=12, after=0, spacing=1.0)
        _runs(par, sig.name, bold=True)


def _page_setup(section, first: bool):
    section.page_width, section.page_height = Mm(PAGE_W), Mm(PAGE_H)
    section.top_margin, section.bottom_margin = Mm(MARGIN_TOP), Mm(MARGIN_BOTTOM)
    section.left_margin, section.right_margin = Mm(MARGIN_LEFT), Mm(MARGIN_RIGHT)
    section.header_distance = Mm(10)
    section.different_first_page_header_footer = True     # trang đầu không đánh số
    section.header.is_linked_to_previous = False
    par = section.header.paragraphs[0]
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = par.add_run()
    for tag, attrs in (("w:fldChar", {"w:fldCharType": "begin"}), ("w:instrText", None),
                       ("w:fldChar", {"w:fldCharType": "end"})):
        el = OxmlElement(tag)
        if attrs:
            for k, v in attrs.items():
                el.set(qn(k), v)
        else:
            el.set(qn("xml:space"), "preserve")
            el.text = " PAGE "
        run._r.append(el)
    run.font.size = Pt(BODY_PT)
    run.font.name = FONT_NAME
    sect = section._sectPr
    pg = sect.find(qn("w:pgNumType"))
    if pg is None:
        pg = OxmlElement("w:pgNumType")
        sect.append(pg)
    pg.set(qn("w:start"), "1")


@dataclass
class PageInput:
    text: str                      # văn bản trang (đã sửa chính tả, có ký tự đánh dấu)
    layout: Optional[dict] = None  # Page.layout


def build_docx_nd30(pages: Iterable[PageInput], out_path: Path) -> Path:
    doc = Document()
    normal = doc.styles["Normal"]
    _set_font(normal, size=BODY_PT)
    normal.paragraph_format.space_after = Pt(SPACE_AFTER_PT)
    _page_setup(doc.sections[0], True)
    started = False
    after_signature = False
    pending: list[tuple[str, str]] = []

    def flush():
        add_body(doc, pending)
        pending.clear()

    for page in pages:
        parts = split_page(page.text or "", page.layout)
        items = classify(parts.body)
        if parts.header:
            if started:                       # văn bản mới: sang trang, đánh số lại từ 1
                flush()
                _page_setup(doc.add_section(WD_SECTION.NEW_PAGE), False)
            add_header(doc, parts.header)
        else:
            # Trang tiếp theo của cùng văn bản: nối đoạn bị ngắt giữa hai trang
            items = [it for it in items if it[0] != "page_number"]
            if after_signature:                # sau chữ ký (phụ lục, danh sách kèm theo): sang trang mới
                doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            elif pending and items and items[0][0] == "body":
                last_role, last_text = pending[-1]
                first_text = items[0][1]
                if last_role == "body" and not MARKS.sub("", last_text).rstrip().endswith((".", ":", ";", "!", "?")) \
                        and MARKS.sub("", first_text)[:1].islower():
                    pending[-1] = (last_role, last_text.rstrip() + " " + first_text.lstrip())
                    items = items[1:]
        pending.extend(items)
        if parts.signature:
            flush()
            add_signature(doc, parts.signature)
        after_signature = bool(parts.signature)
        started = True
    flush()
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path
