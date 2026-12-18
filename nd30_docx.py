"""Xuất Word căn chỉnh theo thể thức văn bản từ kết quả OCR.

Thông số (lề, phông, cỡ chữ, giãn dòng, dấu ngăn cách, khối chữ ký …) lấy từ KIỂU VĂN BẢN (kieu_van_ban.py):
Nghị định 30/2020/NĐ-CP (mặc định, cùng giá trị add-in Word VBTM dùng khi «Chuẩn hoá toàn văn bản»), văn bản
của Đảng (HD 05), Đoàn (HD 29), Công đoàn (QĐ 933), Công an (TT 26), Quân đội (TT 68) và kiểu người dùng tự tạo.
Chế độ «tự nhận biết» chọn kiểu cho từng văn bản theo phần đầu của nó.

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

import kieu_van_ban
from docx_export import _add_inline, _add_table, _clean, _is_table_line, _set_font, _split_row

# ----------------------------------------------------------------------------
# Khổ giấy (các thông số khác theo kiểu văn bản)
# ----------------------------------------------------------------------------
PAGE_W, PAGE_H = 210, 297                         # A4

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
        if piece and (alnum_count(piece) >= 2 or _is_table_line(piece)) and norm(piece) not in placed:   # bỏ dòng rác 1 ký tự (nét chữ ký); giữ dòng «|---|» của bảng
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
        if _is_table_line(text):                       # hàng của bảng (markdown): giữ nguyên, dựng thành bảng Word
            out.append(("table", text))
            continue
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
# Dựng Word (thông số lấy từ kiểu văn bản – xem kieu_van_ban.py)
# ----------------------------------------------------------------------------
ORG_HEADER = re.compile(r"DANG\s*CONG\s*SAN\s*VIET\s*NAM|DOAN\s*TNCS\s*HO\s*CHI\s*MINH|THANH\s*NIEN\s*CONG\s*SAN\s*HO\s*CHI")


def is_org_header(text: str) -> bool:
    """Dòng tiêu đề «ĐẢNG CỘNG SẢN VIỆT NAM» / «ĐOÀN TNCS HỒ CHÍ MINH» (chỉ dòng đó, không phải câu có cụm này)."""
    n = norm(text)
    m = ORG_HEADER.search(n)
    return bool(m) and len(n) - (m.end() - m.start()) <= 6


class Kieu(dict):
    """Thông số một kiểu văn bản, đọc được dạng thuộc tính (k.co_chu)."""

    def __getattr__(self, key):
        try:
            return self[key]
        except KeyError as exc:
            raise AttributeError(key) from exc

    @property
    def text_w(self) -> float:
        return PAGE_W - self.le_trai - self.le_phai


def _fmt(k: Kieu, par, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=True, before=0, after=None, spacing=None, left_mm=0):
    """spacing=None: giãn dòng của nội dung theo kiểu; số: giãn dòng theo lần (1.0 trong bảng tiêu đề, chữ ký)."""
    pf = par.paragraph_format
    pf.alignment = align
    pf.first_line_indent = Mm(k.thut_dau_dong) if indent else Mm(0)
    pf.left_indent = Mm(left_mm)
    pf.space_before = Pt(before)
    pf.space_after = Pt(k.cach_sau if after is None else after)
    if spacing is None and k.gian_dong_pt > 0:
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(k.gian_dong_pt)
    else:
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = k.gian_dong if spacing is None else spacing
    pf.widow_control = True


def _runs(k: Kieu, par, text: str, size=None, bold=False, italic=False, underline=False):
    start = len(par.runs)
    _add_inline(par, text, bold=bold)
    for run in par.runs[start:]:
        run.font.size = Pt(k.co_chu if size is None else size)
        _run_font(run, k.phong_chu)
        if italic:
            run.italic = True
        if underline:
            run.underline = True


def _run_font(run, name: str):
    run.font.name = name
    rpr = run._r.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        fonts.set(qn(attr), name)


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
    for key, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", "000000")):
        bottom.set(qn(key), v)
    bdr.append(bottom)
    ppr.append(bdr)
    return par


def _separator(k: Kieu, container, style: str, width_mm: float, total_mm: float, size: float, bold: bool):
    """Dấu ngăn cách theo kiểu: «gach» đường kẻ ngắn, «*», «***», «-----» chữ ở giữa, «khong» không có."""
    if style == "khong":
        return
    if style == "gach":
        _short_rule(container, width_mm, total_mm)
        return
    par = container.add_paragraph()
    _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=0, spacing=1.0)
    run = par.add_run(style)                     # chữ thường, không qua _add_inline («***» là cú pháp in nghiêng)
    run.font.size = Pt(size)
    run.bold = bold or None
    _run_font(run, k.phong_chu)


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


def header_text(h: Header) -> str:
    """Chữ phần đầu văn bản dùng để tự nhận biết kiểu (quốc hiệu/tiêu đề Đảng, Đoàn, tên cơ quan, số)."""
    return " ".join(h.national + h.agency + h.number)


def add_header(doc, h: Header, k: Kieu):
    if h.stamp:
        par = doc.add_paragraph()
        _fmt(k, par, WD_ALIGN_PARAGRAPH.LEFT, indent=False, after=4, spacing=1.0)
        _runs(k, par, " – ".join(h.stamp), size=9, italic=True)
    # Tên cơ quan: «VÀ …» (hay dòng bắt đầu chữ thường) là phần tiếp của dòng trên. Có từ 2 cơ quan trở lên thì
    # cơ quan đầu là cơ quan cấp trên, các dòng sau là cơ quan ban hành (đậm).
    agency = h.agency or [""]
    unit, units = 0, []
    for i, text in enumerate(agency):
        if i and not (norm(text).startswith("VA ") or text[:1].islower()):
            unit += 1
        units.append(unit)
    style = [(k.co_quan_tren_co, k.co_quan_tren_dam) if unit and u == 0 else (k.dau_co, True) for u in units]
    national = h.national or [""]
    nat_style = [(k.tieu_de_to_chuc_co, True) if is_org_header(t) else (k.dau_co, True) for t in national]
    need_right = max([_text_mm(t, sz, b) for t, (sz, b) in zip(national, nat_style)]
                     + [_text_mm(t, k.ngay_co, False) for t in h.date] + [0]) + 3
    right_w = min(max(need_right, 95), 110)
    left_w = k.text_w - right_w

    def need(st):
        return max([_text_mm(t, sz, b) for t, (sz, b) in zip(agency, st)]
                   + [_text_mm(t, k.so_co, False) for t in h.number[:1]] + [0]) + 3

    need_left = need(style)
    if need_left > left_w + 20:                 # tên cơ quan dài: cỡ 12 (Nghị định 30 cho phép 12–13)
        style = [(min(12, sz), bold) for sz, bold in style]
        need_left = need(style)
    shift = 0.0
    if need_left > left_w:                      # kéo bảng sang lề trái cho vừa tên cơ quan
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
    for i, (text, (size, bold)) in enumerate(zip(agency, style)):
        par = c_agency.paragraphs[0] if i == 0 else c_agency.add_paragraph()
        _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=0, spacing=1.0)
        _runs(k, par, text, size=size, bold=bold)
    if h.agency:
        _separator(k, c_agency, k.ngan_cach_co_quan, min(_text_mm(agency[-1], k.dau_co, True) * 0.45, left_w * 0.5),
                   left_w, k.dau_co, False)
    for i, (text, (size, bold)) in enumerate(zip(national, nat_style)):
        par = c_nat.paragraphs[0] if i == 0 else c_nat.add_paragraph()
        _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=0, spacing=1.0)
        underline = bool(MOTTO.search(norm(text))) or is_org_header(text)
        _runs(k, par, text, size=size, bold=bold, underline=underline)
    # Số/ký hiệu một dòng; trích yếu công văn (V/v …) các dòng nối thành một đoạn cho Word tự xuống dòng
    number = h.number or [""]
    if len(number) > 1 and not SUBJECT.match(norm(number[0])):
        number = [number[0], " ".join(number[1:])]
    elif len(number) > 1:
        number = [" ".join(number)]
    for i, text in enumerate(number):
        par = c_num.paragraphs[0] if i == 0 else c_num.add_paragraph()
        is_subject = bool(SUBJECT.match(norm(text))) or i > 0
        _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6 if i == 0 else 2, after=0, spacing=1.0)
        if is_subject:
            _runs(k, par, text, size=k.trich_yeu_cv_co, italic=k.trich_yeu_cv_nghieng)
        else:
            _runs(k, par, text, size=k.so_co)
    for i, text in enumerate(h.date or [""]):
        par = c_date.paragraphs[0] if i == 0 else c_date.add_paragraph()
        _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6 if i == 0 else 0, after=0, spacing=1.0)
        _runs(k, par, text, size=k.ngay_co, italic=k.ngay_nghieng)
    gap = doc.add_paragraph()
    _fmt(k, gap, indent=False, after=0, spacing=1.0)


def add_body(doc, items: list[tuple[str, str]], k: Kieu):
    rule_after = None
    for i, (role, text) in enumerate(items):
        if role == "page_number":
            continue
        if role == "table":                           # các hàng bảng liền nhau, cùng số cột thành MỘT bảng
            same = lambda a, b: items[a][0] == "table" and len(_split_row(items[a][1])) == len(_split_row(items[b][1]))  # noqa: E731
            if i > 0 and same(i - 1, i):
                continue
            j = i
            while j < len(items) and same(j, i):
                j += 1
            _add_table(doc, [t for _, t in items[i:j]], widths_mm=k.text_w, font_pt=max(k.co_chu - 1, 11))
            continue
        par = doc.add_paragraph()
        if role == "title":
            _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6, after=0)
            _runs(k, par, text, size=k.ten_loai_co, bold=True)
            rule_after = i
        elif role == "subtitle":
            _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=0)
            _runs(k, par, text, size=k.trich_yeu_co, bold=True)
            rule_after = i
        elif role == "subtitle_note":
            _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=0)
            _runs(k, par, text, size=k.trich_yeu_co, italic=True)
            rule_after = i
        elif role in ("issuer", "heading"):
            _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6)
            _runs(k, par, text, bold=True)
        elif role == "greeting":
            _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6)
            _runs(k, par, text)
        elif role == "greeting_item":
            _fmt(k, par, WD_ALIGN_PARAGRAPH.LEFT, indent=False, after=0, left_mm=45)
            _runs(k, par, text)
        elif role == "basis":
            _fmt(k, par)
            _runs(k, par, text, italic=k.can_cu_nghieng)
        elif role in ("chapter", "section"):
            _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6)
            _runs(k, par, text, bold=True)
        elif role == "article":
            _fmt(k, par)
            if len(text) <= 160:
                _runs(k, par, text, bold=True)
            else:
                m = re.match(r"\s*\S+\s+\S+?[.:]?\s", text)
                head = m.group(0) if m else ""
                _runs(k, par, head, bold=True)
                _runs(k, par, text[len(head):])
        elif role == "roman":
            _fmt(k, par)
            _runs(k, par, text, bold=True)
        else:
            _fmt(k, par)
            _runs(k, par, text)
        if rule_after == i and (i + 1 >= len(items) or items[i + 1][0] not in ("subtitle", "subtitle_note", "title")):
            width = min(max(_text_mm(MARKS.sub("", text), k.trich_yeu_co, True) * 0.4, 30), 60)
            _separator(k, doc, k.ngan_cach_trich_yeu, width, k.text_w, k.co_chu, k.ngan_cach_trich_yeu == "-----")
            rule_after = None


def add_signature(doc, sig: Signature, k: Kieu):
    left_w = min(k.cot_noi_nhan, k.text_w - 50)
    right_w = k.text_w - left_w
    table = doc.add_table(rows=1, cols=2)
    _borderless(table, [left_w, right_w])
    trpr = table.rows[0]._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:cantSplit"))           # không tách khối chữ ký sang hai trang
    left, right = table.cell(0, 0), table.cell(0, 1)
    for i, text in enumerate(sig.left or [""]):
        par = left.paragraphs[0] if i == 0 else left.add_paragraph()
        _fmt(k, par, WD_ALIGN_PARAGRAPH.LEFT, indent=False, before=6 if i == 0 else 0, after=0, spacing=1.0)
        if RECIPIENTS.match(norm(text)):
            _runs(k, par, text, size=k.noi_nhan_tieu_de_co, bold=k.noi_nhan_tieu_de_dam,
                  italic=k.noi_nhan_tieu_de_nghieng, underline=k.noi_nhan_tieu_de_gach_chan)
        else:
            _runs(k, par, text, size=k.noi_nhan_co)
    lines = sig.titles or [""]
    for i, text in enumerate(lines):
        par = right.paragraphs[0] if i == 0 else right.add_paragraph()
        _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=6 if i == 0 else 0, after=0, spacing=1.0)
        _runs(k, par, text, size=k.ky_co, bold=k.chuc_vu_dam or bool(AUTHORITY.match(norm(text))))
    if sig.name:
        for _ in range(int(k.dong_trong_chu_ky)):
            blank = right.add_paragraph()
            _fmt(k, blank, WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=0, spacing=1.0)
        par = right.add_paragraph()
        _fmt(k, par, WD_ALIGN_PARAGRAPH.CENTER, indent=False, before=12, after=0, spacing=1.0)
        _runs(k, par, sig.name, size=k.ky_co, bold=True)


def _page_number_field(par, k: Kieu):
    run = par.add_run()
    for tag, attrs in (("w:fldChar", {"w:fldCharType": "begin"}), ("w:instrText", None),
                       ("w:fldChar", {"w:fldCharType": "end"})):
        el = OxmlElement(tag)
        if attrs:
            for key, v in attrs.items():
                el.set(qn(key), v)
        else:
            el.set(qn("xml:space"), "preserve")
            el.text = " PAGE "
        run._r.append(el)
    run.font.size = Pt(k.co_chu)
    _run_font(run, k.phong_chu)


def _page_setup(section, k: Kieu):
    section.page_width, section.page_height = Mm(PAGE_W), Mm(PAGE_H)
    section.top_margin, section.bottom_margin = Mm(k.le_tren), Mm(k.le_duoi)
    section.left_margin, section.right_margin = Mm(k.le_trai), Mm(k.le_phai)
    section.header_distance = Mm(10)
    section.different_first_page_header_footer = not k.so_trang_trang_dau    # trang đầu không đánh số
    section.header.is_linked_to_previous = False
    if k.so_trang in ("cuoi_giua", "cuoi_phai"):
        section.footer_distance = Mm(10)
        section.footer.is_linked_to_previous = False
    if k.so_trang != "khong":
        part = section.header if k.so_trang == "dau_giua" else section.footer
        par = part.paragraphs[0]
        par.alignment = WD_ALIGN_PARAGRAPH.RIGHT if k.so_trang == "cuoi_phai" else WD_ALIGN_PARAGRAPH.CENTER
        _page_number_field(par, k)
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


def build_docx_nd30(pages: Iterable[PageInput], out_path: Path, kieu=kieu_van_ban.MAC_DINH) -> Path:
    """kieu: id kiểu văn bản, «tu_dong» (theo phần đầu từng văn bản) hoặc dict thông số. Mỗi văn bản (trang có
    khối tiêu đề) sang phần (section) mới: đánh số trang lại từ 1, lề theo kiểu của văn bản đó."""
    choose = kieu_van_ban.resolver(kieu)
    parsed = [split_page(page.text or "", page.layout) for page in pages]
    first = next((p.header for p in parsed if p.header), None)
    k = Kieu(choose(header_text(first) if first else None))
    doc = Document()
    normal = doc.styles["Normal"]
    _set_font(normal, size=k.co_chu)
    normal.font.name = k.phong_chu
    normal.paragraph_format.space_after = Pt(k.cach_sau)
    _page_setup(doc.sections[0], k)
    started = False
    after_signature = False
    pending: list[tuple[str, str]] = []

    def flush():
        add_body(doc, pending, k)
        pending.clear()

    for parts in parsed:
        items = classify(parts.body)
        if parts.header:
            if started:                       # văn bản mới: sang trang, đánh số lại từ 1
                flush()
                k = Kieu(choose(header_text(parts.header)))
                _page_setup(doc.add_section(WD_SECTION.NEW_PAGE), k)
            add_header(doc, parts.header, k)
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
            add_signature(doc, parts.signature, k)
        after_signature = bool(parts.signature)
        started = True
    flush()
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path
