"""Trộn văn bản: mẫu Word (.docx) + danh sách Excel (.xlsx, .xlsm, .csv) -> văn bản cho từng bộ hồ sơ. Không cần Word, Excel.

Khác trộn thư của Word: các dòng cùng một khoá (vd cùng số hợp đồng tín dụng) gom thành MỘT văn bản, mỗi dòng (vd mỗi lần giải ngân)
thành một hàng trong bảng – một bảng hay nhiều bảng đều được. Đây là bản đối chiếu, chỉ để kiểm thử: add-in Word dùng
HnaVB.Core.Merge/TronVanBan.cs; sửa một bản thì sửa cả hai, kiem_tra_tron.py so kết quả của chúng.

Viết trong mẫu Word (không phân biệt hoa thường, dấu, khoảng trắng, gạch dưới: [Số giải ngân] = [SoGiaiNgan]):
  [TenKH]                 giá trị cột TenKH. Cũng nhận «TenKH», <<TenKH>> và trường MERGEFIELD của trộn thư Word
  [DuNo:so] [DuNo:chu]    số có dấu chấm hàng nghìn; số tiền bằng chữ
  [Ngay:ngay] [Ngay:thang] [Ngay:nam]   từng phần của ngày;  [TenKH:hoa]  chữ in hoa
  [STT]                   số thứ tự: trong hàng của bảng là thứ tự dòng, chỗ khác là thứ tự văn bản (hay thứ tự khối lặp)
  [TỔNG: DuNo]            tổng cột của bộ hồ sơ, thêm được :so, :chu;  [SỐ DÒNG]  số dòng;  [HÔM NAY]  ngày trộn
  Hàng của bảng có [STT], hoặc có từ hai ô chứa trường mà giá trị khác nhau trong một bộ, thì tự lặp cho từng dòng dữ liệu.
  [LẶP: SoHDTD] … [HẾT LẶP]   (mỗi dấu một đoạn riêng) lặp cả khối ở giữa cho từng giá trị của cột: mỗi hợp đồng một bảng riêng.
  [LỌC: Kỳ hạn = Ngắn hạn] … [HẾT LỌC]   phần ở giữa chỉ dùng các dòng thoả điều kiện, không có dòng nào thì bỏ cả phần: mỗi bảng một điều kiện.
                          So bằng = <> > < >= <= chứa; nhiều giá trị cách nhau bằng dấu ;  (bỏ trống = ô trống)
"""
from __future__ import annotations

import copy
import csv
import io
import posixpath
import re
import unicodedata
import zipfile
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Context, Decimal
from itertools import islice

from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
PR = "{http://schemas.openxmlformats.org/package/2006/relationships}"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
DOCX_MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
CHO_THAN = "\ue000THAN\ue000"           # chỗ sẽ đặt nội dung khi gộp
MA_HANG = "hna-hang"                      # thuộc tính tạm trên w:tr trong bộ nhớ, không ghi ra tệp

TRUONG = re.compile(r"\[([^\[\]«»]{1,100})\]|«([^«»]{1,100})»|<<([^<>]{1,100})>>")
MOT_KHOI = re.compile(TRUONG.pattern.replace("{1,100}", "{1,1000}"))      # điều kiện liệt kê nhiều giá trị thì dài
CACH_GHI = ("so", "chu", "hoa", "ngay", "thang", "nam")
CANH_BAO_TOI_DA = 5                      # số bộ nêu tên trong một cảnh báo


TEN_CONG = re.compile("duno|tien|goc|hanmuc|giatri|doanhso|thunhap|no$|(le|chi|lai)?phi$|^amt|amt$|amount|bal|tong")
TEN_KHONG_CONG = re.compile("laisuat|lai(cu|moi)|^ls|tyle|phantram|^ma|^so(hd|gn|giaingan|cif|tk|the|gcn)|ngay|dienthoai|sdt|^stt")


class NhomDong(list):
    """Các dòng của một bảng có cột gom riêng. dau: dòng đầu của văn bản, cho chỗ chỉ ghi một giá trị; gop: cả nhóm ghi thành một hàng."""
    dau = None
    gop = False


def ma_bang(ma_hang: str) -> str:
    return ma_hang.rpartition(".")[0]


class LoiTron(ValueError):
    """Lỗi có lời giải thích cho người dùng."""


def _parse(data: bytes):
    return etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True))


def chuan(s: str) -> str:
    """«Số giải ngân», «SoGiaiNgan», «so_giai_ngan» -> «sogiaingan»."""
    s = unicodedata.normalize("NFD", s.replace("đ", "d").replace("Đ", "d")).lower()
    return "".join(c for c in s if "a" <= c <= "z" or "0" <= c <= "9")


# ----------------------------------------------------------------------------------------------- ô Excel, cách ghi số và ngày
class DinhDang:
    """Mã định dạng số của Excel, phần cần để ghi giá trị ra chữ như người dùng thấy (kiểu Việt Nam)."""

    def __init__(self, code: str):
        self.ngay = self.gio = False
        self.mau_ngay = "dd/MM/yyyy"
        self.chung = True
        self.phan: list[tuple] = []       # (chữ trước, chữ sau, ngăn nghìn, số lẻ tối thiểu, tối đa, số chữ số nguyên tối thiểu, phần trăm)
        plain = re.sub(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]', "", code)
        if code == "" or plain.strip().lower() in ("general", "@", "") and '"' not in code:
            return
        if re.search(r"[dyhs]", plain, re.I) or re.fullmatch(r"\s*m+\s*", plain, re.I):
            low = plain.lower()
            self.ngay = "d" in low or "y" in low or not re.search("[hs]", low)
            self.gio = re.search("[hs]", low) is not None
            self.mau_ngay = "dd/MM/yyyy" if "d" in low else "MM/yyyy" if "m" in low and "y" in low and not self.gio else "yyyy" if "y" in low and "m" not in low else "dd/MM/yyyy"
            return
        if re.search(r"[eE][+-]|/|general", plain):
            return
        self.chung = False
        for sec in self._sections(code):
            self.phan.append(self._section(sec))

    @staticmethod
    def _sections(code: str) -> list[str]:
        out, cur, quoted, i = [], "", False, 0
        while i < len(code):
            c = code[i]
            if c == '"':
                quoted = not quoted
            elif c == "\\" and not quoted and i + 1 < len(code):
                cur += c
                i += 1
                c = code[i]
            elif c == ";" and not quoted:
                out.append(cur)
                cur, i = "", i + 1
                continue
            cur += c
            i += 1
        return out + [cur]

    @staticmethod
    def _section(sec: str) -> tuple:
        truoc, sau, so, i, percent = "", "", "", 0, False
        while i < len(sec):
            c, lit = sec[i], ""
            if c == '"':
                j = sec.find('"', i + 1)
                j = len(sec) if j < 0 else j
                lit, i = sec[i + 1:j], j
            elif c == "\\":
                lit, i = sec[i + 1:i + 2], i + 1
            elif c in "_*":
                i += 1
            elif c == "[":
                j = sec.find("]", i)
                i = len(sec) if j < 0 else j
            elif c in "0#?.,":
                so += c
            else:
                percent = percent or c == "%"
                lit = c
            if so:
                sau += lit
            else:
                truoc += lit
            i += 1
        nguyen, _, le = so.partition(".")
        return truoc.lstrip(), sau.rstrip(), re.search(r"[0#?],[0#?]", nguyen) is not None, le.count("0"), len(re.sub("[^0#?]", "", le)), nguyen.count("0"), percent


CHUNG = DinhDang("")
DANG_SAN = {1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 14: "d/m/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm", 19: "h:mm:ss", 20: "h:mm", 21: "h:mm:ss", 22: "d/m/yyyy h:mm",
            37: "#,##0;(#,##0)", 38: "#,##0;(#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;(#,##0.00)", 41: "#,##0", 42: "#,##0", 43: "#,##0.00", 44: "#,##0.00", 45: "mm:ss", 46: "h:mm:ss", 47: "mm:ss"}


def ghi_so(d: Decimal, nghin: bool, le_min: int = 0, le_max: int = 15, nguyen_min: int = 1) -> str:
    """Số dương hoặc 0 -> chữ kiểu Việt Nam: chấm ngăn nghìn, phẩy ngăn phần lẻ."""
    a, _, b = format(d.quantize(Decimal(1).scaleb(-le_max), ROUND_HALF_UP, Context(prec=60)), "f").partition(".")
    b = b.rstrip("0").ljust(le_min, "0")
    a = a.lstrip("0").rjust(nguyen_min, "0")
    if nghin:
        a = re.sub(r"(?<=\d)(?=(\d{3})+$)", ".", a)
    return a + ("," + b if b else "")


class O:
    """Một ô: chữ hiện ra trong văn bản, số (nếu là số), ngày (nếu là ngày)."""
    __slots__ = ("chu", "so", "ngay", "dang")

    def __init__(self, chu: str = "", so: Decimal | None = None, ngay: datetime | None = None, dang: DinhDang = CHUNG):
        self.chu, self.so, self.ngay, self.dang = chu, so, ngay, dang

    @classmethod
    def tu_so(cls, so: Decimal, dang: DinhDang, moc: datetime = datetime(1899, 12, 30)) -> "O":
        if (dang.ngay or dang.gio) and 0 <= so < 2950000:
            t = moc + timedelta(seconds=int((so * 86400).quantize(Decimal(1), ROUND_HALF_UP)))
            chu = ghi_ngay(t, dang.mau_ngay) if dang.ngay else ""
            if dang.gio and (not dang.ngay or t.hour or t.minute):
                chu = (chu + " " if chu else "") + f"{t.hour:02d}:{t.minute:02d}"
            return cls(chu, so, t if dang.ngay else None, dang)
        am = so < 0
        if dang.chung or not dang.phan:
            chu = ghi_so(abs(so), False)
        else:
            hai = am and len(dang.phan) > 1
            truoc, sau, nghin, le_min, le_max, nguyen_min, percent = dang.phan[1 if hai else 0]
            v = abs(so) * 100 if percent else abs(so)
            chu = truoc + ghi_so(v, nghin, le_min, le_max, max(nguyen_min, 1)) + sau
            am = am and not hai
        return cls(("-" if am and re.search("[1-9]", chu) else "") + chu, so, None, dang)


def ghi_ngay(t: datetime, mau: str) -> str:
    return mau.replace("dd", f"{t.day:02d}").replace("MM", f"{t.month:02d}").replace("yyyy", f"{t.year:04d}")


def so_tu_chu(s: str) -> Decimal | None:
    """Số gõ dạng chữ trong Excel: 1.234.567 / 1.234,5 / 10,5 / -12."""
    s = re.sub(r"\s*(vnđ|vnd|đồng|đ|₫)\s*$", "", s.replace("\u00a0", " ").strip(), flags=re.I)
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?|-?\d+(,\d+)?", s, re.A):
        return Decimal(s.replace(".", "").replace(",", "."))
    return None


CHU_SO = ("không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín")


def bang_chu(so: Decimal) -> str:
    """Số tiền bằng chữ, giống VndAmountReader.cs của add-in (cách đọc mặc định)."""
    n = int(abs(so).quantize(Decimal(1), ROUND_HALF_UP))
    if n >= 10 ** 18:
        return ghi_so(abs(so), True)

    def nhom(h, t, u, full):
        out = [CHU_SO[h] + " trăm"] if h or full else []
        if t == 0 and u:
            out += (["linh"] if h or full else []) + [CHU_SO[u]]
        elif t == 1:
            out += ["mười"] + ([] if not u else ["lăm" if u == 5 else CHU_SO[u]])
        elif t:
            out += [CHU_SO[t] + " mươi"] + ([] if not u else [{1: "mốt", 5: "lăm"}.get(u, CHU_SO[u])])
        return " ".join(out)

    def duoi_ty(v, full):
        s = str(v)
        s = s.rjust((len(s) + 2) // 3 * 3, "0")
        k, out = len(s) // 3, []
        for i in range(k):
            g = s[i * 3:i * 3 + 3]
            if g != "000":
                out.append(nhom(int(g[0]), int(g[1]), int(g[2]), full) + ("", " nghìn", " triệu")[k - 1 - i])
                full = True
        return ", ".join(out)

    if n == 0:
        chu = "không"
    else:
        ty, le = divmod(n, 10 ** 9)
        chu = duoi_ty(ty, False) + " tỷ" + (", " + duoi_ty(le, True) if le else "") if ty else duoi_ty(le, False)
        chu = "âm " + chu if so < 0 else chu
    return chu[0].upper() + chu[1:] + " đồng"


def ghi_theo(o: O, cach: str) -> str:
    if not cach or not o.chu.strip():
        return o.chu
    if cach == "hoa":
        return o.chu.upper()
    if cach in ("so", "chu"):
        so = o.so if o.so is not None else so_tu_chu(o.chu)
        if so is None:
            return o.chu
        return bang_chu(so) if cach == "chu" else ("-" if so < 0 else "") + ghi_so(abs(so), True)
    if o.ngay is not None:
        d, m, y = o.ngay.day, o.ngay.month, o.ngay.year
    else:
        r = re.fullmatch(r"\s*(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})\s*", o.chu, re.A)
        if not r:
            return o.chu
        d, m, y = (int(x) for x in r.groups())
    # thể thức văn bản: ngày dưới 10 và tháng 1, 2 thêm số 0 ở trước
    return f"{d:02d}" if cach == "ngay" else (f"{m:02d}" if m < 3 else str(m)) if cach == "thang" else str(y)


# ----------------------------------------------------------------------------------------------- đọc Excel
def _cot_so(ref: str) -> int:
    n = 0
    for c in ref:
        if not "A" <= c <= "Z":
            break
        n = n * 26 + ord(c) - 64
    return n - 1


def _cot_chu(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _sach(s: str) -> str:
    """Bỏ mã _x000D_ và ký tự điều khiển (không ghi được vào XML)."""
    s = re.sub(r"_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m.group(1), 16)) if not 0xD800 <= int(m.group(1), 16) <= 0xDFFF else "", s).replace("\r\n", "\n").replace("\r", "\n")
    return "".join(c for c in s if c in "\n\t" or c >= " " and c not in "\ufffe\uffff")


class Excel:
    def __init__(self, data: bytes, ten: str):
        self.csv = None
        ten = ten.lower()
        if ten.endswith((".csv", ".txt")):
            self._doc_csv(data)
            return
        if ten.endswith(".xls") or data[:4] == b"\xd0\xcf\x11\xe0":
            raise LoiTron("Tệp Excel kiểu cũ (.xls) hoặc có mật khẩu: hãy mở bằng Excel rồi lưu thành .xlsx.")
        try:
            self.z = zipfile.ZipFile(io.BytesIO(data))
            wb = _parse(self.z.read("xl/workbook.xml"))
            rels = {r.get("Id"): r.get("Target") for r in _parse(self.z.read("xl/_rels/workbook.xml.rels"))}
        except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError) as exc:
            raise LoiTron("Không đọc được tệp Excel. Hãy dùng tệp .xlsx, .xlsm hoặc .csv.") from exc
        self.trang = [(s.get("name"), posixpath.normpath(posixpath.join("/xl", rels.get(s.get(R + "id"), ""))).lstrip("/")) for s in wb.iter(S + "sheet")]
        self.trang = [(n, p) for n, p in self.trang if p.startswith("xl/worksheets/")]
        pr = wb.find(S + "workbookPr")
        self.moc = datetime(1904, 1, 1) if pr is not None and pr.get("date1904") in ("1", "true") else datetime(1899, 12, 30)
        self.chuoi: list[str] = []
        if "xl/sharedStrings.xml" in self.z.namelist():
            self.chuoi = [self._chu(si) for si in _parse(self.z.read("xl/sharedStrings.xml")).iterchildren(S + "si")]
        self.dang = [CHUNG]
        if "xl/styles.xml" in self.z.namelist():
            st = _parse(self.z.read("xl/styles.xml"))
            ma = dict(DANG_SAN)
            ma.update({int(f.get("numFmtId")): f.get("formatCode") or "" for f in st.iter(S + "numFmt") if f.getparent().tag == S + "numFmts"})
            xfs = st.find(S + "cellXfs")
            nho: dict[int, DinhDang] = {}
            ids = [int(x.get("numFmtId") or 0) for x in xfs] if xfs is not None else [0]
            self.dang = [nho.setdefault(i, DinhDang(ma.get(i, ""))) if i not in nho else nho[i] for i in ids]

    @staticmethod
    def _chu(el) -> str:
        """Chữ của ô, bỏ phiên âm (rPh)."""
        return _sach("".join(t.text or "" for t in el.iter(S + "t") if t.getparent().tag != S + "rPh"))

    def _doc_csv(self, data: bytes):
        for enc in ("utf-8-sig", "utf-16" if data[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8-sig", "cp1258"):
            try:
                text = unicodedata.normalize("NFC", data.decode(enc)) if enc != "utf-8-sig" else data.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise LoiTron("Không đọc được bảng mã của tệp CSV. Hãy lưu lại dạng CSV UTF-8.")
        text = text.replace("\r\n", "\n").replace("\r", "\n")
        dau = text.split("\n", 1)[0]
        ngan = max(",;\t", key=lambda c: (dau.count(c), -",;\t".index(c)))
        self.csv = [[_sach(c) for c in r] for r in csv.reader(io.StringIO(text), delimiter=ngan)]
        self.trang = [("CSV", "")]

    def hang(self, ten: str, toi_da: int = 0):
        """(số hàng trong Excel, {cột: O}) của các hàng có dữ liệu."""
        if self.csv is not None:
            for i, r in enumerate(self.csv):
                o = {k: O(c) for k, c in enumerate(r) if c.strip()}
                if o:
                    yield i + 1, o
            return
        path = dict(self.trang).get(ten)
        if path is None:
            raise LoiTron(f"Không có trang tính «{ten}» trong tệp Excel.")
        so_hang = dem = 0
        with self.z.open(path) as f:
            for _, row in etree.iterparse(f, tag=S + "row", resolve_entities=False, no_network=True, huge_tree=True):
                so_hang = int(row.get("r") or so_hang + 1)
                o, k = {}, -1
                for c in row.iterchildren(S + "c"):
                    k = _cot_so(c.get("r")) if c.get("r") else k + 1
                    x = self._o(c)
                    if x is not None and x.chu.strip():
                        o[k] = x
                row.clear()
                while row.getprevious() is not None:
                    del row.getparent()[0]
                if o:
                    yield so_hang, o
                    dem += 1
                    if dem == toi_da:
                        return

    def _o(self, c) -> O | None:
        t = c.get("t") or "n"
        if t == "inlineStr":
            el = c.find(S + "is")
            return O(self._chu(el)) if el is not None else None
        v = c.find(S + "v")
        if v is None or not v.text:
            return None
        if t == "s":
            i = int(v.text)
            return O(self.chuoi[i] if i < len(self.chuoi) else "")
        if t == "b":
            return O("TRUE" if v.text == "1" else "FALSE")
        if t in ("str", "e", "d"):
            return O(_sach(v.text))
        s = int(c.get("s") or 0)
        try:
            f = float(v.text)
        except ValueError:
            f = float("nan")
        if not abs(f) < 1e24:
            return O(_sach(v.text))
        so = Decimal("%.14e" % f)                        # 15 chữ số có nghĩa như Excel, bỏ đuôi 0,1 + 0,2
        return O.tu_so(so, self.dang[s] if s < len(self.dang) else CHUNG, self.moc)


class Bang:
    """Dữ liệu một trang tính: tên cột và các dòng."""

    def __init__(self, excel: Excel, trang: str, tieu_de: int = 0):
        self.cot: list[str] = []
        self.dong: list[tuple[int, dict]] = []
        head = None
        for so, o in excel.hang(trang):
            if so < tieu_de:
                continue
            if head is None:
                head = {k: re.sub(r"\s+", " ", x.chu).strip() for k, x in o.items()}
                self.hang_tieu_de = so
                continue
            self.dong.append((so, o))
        if head is None:
            raise LoiTron(f"Trang tính «{trang}» không có dữ liệu" + (f" từ hàng {tieu_de}." if tieu_de else "."))
        n = max([max(head)] + [max(o) for _, o in self.dong]) + 1
        co_du_lieu = {k for _, o in self.dong for k in o}
        dem: dict[str, int] = {}
        self.vi_tri: list[int] = []
        for k in range(n):
            ten = head.get(k) or (_cot_chu(k) if k in co_du_lieu else "")
            if not ten:
                continue
            dem[ten] = dem.get(ten, 0) + 1
            self.cot.append(ten if dem[ten] == 1 else f"{ten} ({dem[ten]})")
            self.vi_tri.append(k)
        self.chuan: dict[str, int] = {}
        for i, ten in enumerate(self.cot):
            self.chuan.setdefault(chuan(ten), i)
        self.chuan.pop("", None)

    def tim(self, ten: str) -> int:
        ten = ten.strip()
        if ten in self.cot:
            return self.cot.index(ten)
        return self.chuan.get(chuan(ten), -1)

    def o(self, dong, i: int) -> O:
        return dong[1].get(self.vi_tri[i], TRONG)


TRONG = O()


# ----------------------------------------------------------------------------------------------- mẫu Word
def _chu_rieng(p) -> list:
    """Các w:t của chính đoạn này (không lấy của hộp chữ nằm trong nó)."""
    if next(p.iter(W + "txbxContent"), None) is None:
        return list(p.iter(W + "t"))
    out, stack = [], list(reversed(p))
    while stack:
        el = stack.pop()
        if el.tag == W + "t":
            out.append(el)
        elif el.tag not in (W + "p", W + "txbxContent", W + "pPr", W + "rPr") and isinstance(el.tag, str):
            stack.extend(reversed(el))
    return out


def _hop_chu(p) -> list:
    """Hộp chữ nằm trực tiếp trong đoạn."""
    if next(p.iter(W + "txbxContent"), None) is None:
        return []
    out, stack = [], list(reversed(p))
    while stack:
        el = stack.pop()
        if el.tag == W + "txbxContent":
            out.append(el)
        elif isinstance(el.tag, str) and el.tag not in (W + "t", W + "pPr", W + "rPr"):
            stack.extend(reversed(el))
    return out


def _dau_khoi(p) -> tuple[str, str] | None:
    """Đoạn chỉ có [LẶP: cột] -> ("lap", cột); [HẾT LẶP] -> ("het", "")."""
    if p.tag != W + "p":
        return None
    m = MOT_KHOI.fullmatch("".join(t.text or "" for t in _chu_rieng(p)).strip())
    if not m:
        return None
    s = next(g for g in m.groups() if g is not None)
    dau, hai, cot = s.partition(":")
    if chuan(s) in ("hetlap", "hetloc"):
        return "het", ""
    if hai and chuan(dau) == "loc":
        return "lap", DAU_LOC + cot.strip()
    return ("lap", cot.strip()) if chuan(dau) == "lap" else None


# ----------------------------------------------------------------------------------------------- [LỌC: cột = giá trị]
DAU_LOC = "\x03"                         # đứng trước điều kiện trong danh sách khối, phân biệt với cột của [LẶP]


def _ten_khoi(k: str) -> str:
    return f"[LỌC: {k[1:]}]" if k.startswith(DAU_LOC) else f"[LẶP: {k}]"


def _ngay_tu_chu(s: str) -> date | None:
    m = re.fullmatch(r"\s*(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})\s*", s, re.A)
    try:
        return date(int(m[3]), int(m[2]), int(m[1])) if m else None
    except ValueError:
        return None


def _so_sanh(x: O, v: str) -> int | None:
    nv = _ngay_tu_chu(v)
    if nv:
        a, b = x.ngay.date() if x.ngay else _ngay_tu_chu(x.chu), nv
    else:
        a = None if x.ngay else x.so if x.so is not None else so_tu_chu(x.chu)
        b = so_tu_chu(v.removesuffix("%"))
        if b is not None and v.endswith("%"):
            b = b / 100
    return None if a is None or b is None else (a > b) - (a < b)


def _loc_dong(bang: "Bang", ds: list, dk: str) -> list:
    def gon(s):
        return re.sub(r"\s+", " ", unicodedata.normalize("NFC", s)).strip().lower()
    for m in re.finditer(r"<>|!=|>=|<=|≥|≤|=|>|<|(?<=\s)(?:chứa|khác)(?=\s)", dk, re.I):
        cot = bang.tim(dk[:m.start()]) if dk[:m.start()].strip() else -1
        if cot < 0:
            continue
        phep, gt = m[0].lower(), [v.strip() for v in dk[m.end():].split(";")]
        gt = [v for v in gt if v] + [dk[m.end():].strip()] if len(gt) > 1 else gt     # cả chuỗi: giá trị trong Excel có sẵn dấu ;

        def hop(x):
            if phep == "chứa":
                return any(gon(v) in gon(x.chu) for v in gt)
            if phep in ("=", "<>", "!=", "khác"):
                return any(gon(x.chu) == gon(v) or _so_sanh(x, v) == 0 for v in gt) == (phep == "=")
            s = _so_sanh(x, gt[0] if gt else "")
            return s is not None and {">": s > 0, "<": s < 0, ">=": s >= 0, "≥": s >= 0, "<=": s <= 0, "≤": s <= 0}[phep]
        return [d for d in ds if hop(bang.o(d, cot))]
    raise LoiTron(f"Điều kiện [LỌC: {dk}] không dùng được: phải là tên cột có trong danh sách Excel, dấu so sánh rồi giá trị, vd [LỌC: Kỳ hạn = Ngắn hạn].")


def _tach(s: str, bang: Bang) -> tuple[str, int, str] | None:
    """Nội dung trong ngoặc -> (loại, cột, cách ghi); None = không phải trường của dữ liệu này."""
    s = s.strip()
    if chuan(s) == "stt":
        return "stt", -1, ""
    dau, hai, sau = s.partition(":")
    if hai and chuan(dau) == "tong":
        t = _tach(sau, bang)
        return ("tong", t[1], t[2]) if t and t[0] == "cot" else None
    i = bang.tim(s)
    if i >= 0:
        return "cot", i, ""
    ten, hai, cach = s.rpartition(":")
    if hai and chuan(cach) in CACH_GHI:
        t = _tach(ten, bang)
        return (t[0], t[1], chuan(cach)) if t and not t[2] and t[0] in ("cot", "homnay") else None
    return ("homnay", -1, "") if chuan(s) == "homnay" else ("sodong", -1, "") if chuan(s) == "sodong" else None


def _bo_mergefield(root) -> None:
    """Trường MERGEFIELD của trộn thư Word -> chữ [Tên]."""
    ten_cua = lambda s: (lambda m: (m.group(1) or m.group(2)) if m else None)(re.match(r'\s*MERGEFIELD\s+(?:"([^"]+)"|(\S+))', s or "", re.I))  # noqa: E731
    for f in list(root.iter(W + "fldSimple")):
        ten = ten_cua(f.get(W + "instr"))
        if ten is None:
            continue
        ts = [t for t in f.iter(W + "t")]
        if not ts:
            r = etree.SubElement(f, W + "r")
            ts = [etree.SubElement(r, W + "t")]
        for i, t in enumerate(ts):
            t.text = f"[{ten}]" if i == 0 else ""
        cha, vt = f.getparent(), f.getparent().index(f)
        for k, c in enumerate(list(f)):
            cha.insert(vt + k, c)
        cha.remove(f)
    for p in list(root.iter(W + "p")):
        dang, sau = None, 0                       # trường đang mở: [các w:r, lệnh, đã tới phần kết quả]
        for r in [x for x in p.iter(W + "r") if next(x.iterancestors(W + "p")) is p]:
            fc = r.find(W + "fldChar")
            loai = fc.get(W + "fldCharType") if fc is not None else None
            if loai == "begin":
                sau += 1
                if sau == 1:
                    dang = [[], "", False]
            if dang is not None:
                dang[0].append(r)
                dang[1] += "".join(i.text or "" for i in r.iter(W + "instrText"))
                dang[2] = dang[2] or sau > 1       # trường lồng nhau: để nguyên
            if loai == "end" and sau:
                sau -= 1
                if sau == 0:
                    ten = ten_cua(dang[1]) if not dang[2] else None
                    if ten is not None:
                        giu = next((x for x in dang[0] if x.find(W + "t") is not None), dang[0][0])
                        for x in list(giu):
                            if x.tag != W + "rPr":
                                giu.remove(x)
                        etree.SubElement(giu, W + "t").text = f"[{ten}]"
                        for x in dang[0]:
                            if x is not giu:
                                x.getparent().remove(x)
                    dang = None


def _nhan_ban(el):
    """Bản sao thứ hai trở đi: bỏ đánh dấu trang, nhận xét, mã đoạn – các thứ phải là duy nhất trong tài liệu."""
    b = copy.deepcopy(el)
    b.tail = None
    for x in list(b.iter(W + "bookmarkStart", W + "bookmarkEnd", W + "commentRangeStart", W + "commentRangeEnd", W + "commentReference")):
        if x.getparent() is not None:
            x.getparent().remove(x)
    for x in b.iter(W + "p", W + "tr"):
        x.attrib.pop(W14 + "paraId", None)
        x.attrib.pop(W14 + "textId", None)
    return b


SECT = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
        "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"]


def _con_sect(sect, ten: str):
    """Phần tử con của sectPr, thêm đúng thứ tự quy định nếu chưa có."""
    el = sect.find(W + ten)
    if el is None:
        el = etree.Element(W + ten)
        truoc = [i for i, c in enumerate(sect) if SECT.index(etree.QName(c).localname) < SECT.index(ten)]
        sect.insert(truoc[-1] + 1 if truoc else 0, el)
    return el


class Mau:
    def __init__(self, data: bytes):
        try:
            z = zipfile.ZipFile(io.BytesIO(data))
            self.tep = {i.filename: z.read(i.filename) for i in z.infolist() if not i.is_dir()}
            rel = next(r for r in _parse(self.tep["_rels/.rels"]) if (r.get("Type") or "").endswith("/officeDocument"))
            self.chinh = rel.get("Target").lstrip("/")
            goc = _parse(self.tep[self.chinh])
        except (zipfile.BadZipFile, KeyError, StopIteration, etree.XMLSyntaxError) as exc:
            raise LoiTron("Không đọc được mẫu Word. Hãy dùng tệp .docx (tệp .doc: mở bằng Word rồi lưu thành .docx).") from exc
        if goc.tag != W + "document":
            raise LoiTron("Mẫu Word lưu ở dạng «Strict Open XML»: hãy lưu lại thành «Word Document (.docx)».")
        thu_muc, ten = posixpath.split(self.chinh)
        self.tep_rel = f"{thu_muc}/_rels/{ten}.rels"
        self.rels = _parse(self.tep[self.tep_rel]) if self.tep_rel in self.tep else etree.Element(PR + "Relationships")
        bo = []                                          # mẫu .docm, .dotm: kết quả là .docx, còn mang phần macro thì Word không mở
        for r in [r for r in self.rels if (r.get("Type") or "").endswith("/vbaProject")]:
            p = posixpath.normpath(posixpath.join("/" + thu_muc, r.get("Target") or "")).lstrip("/")
            rel = f"{posixpath.dirname(p)}/_rels/{posixpath.basename(p)}.rels"
            if rel in self.tep:
                bo += [posixpath.normpath(posixpath.join("/" + posixpath.dirname(p), x.get("Target") or "")).lstrip("/") for x in _parse(self.tep[rel])]
            bo += [p, rel]
            self.rels.remove(r)
        if bo:
            for p in bo:
                self.tep.pop(p, None)
            self.tep[self.tep_rel] = _ghi(self.rels)
            ct = _parse(self.tep["[Content_Types].xml"])
            for x in [x for x in ct if (x.get("PartName") or "").lstrip("/") in bo]:
                ct.remove(x)
            self.tep["[Content_Types].xml"] = _ghi(ct)
        self.phan = {self.chinh: goc}
        self.rel_dau_trang: dict[str, str] = {}          # rId -> phần đầu trang, chân trang
        for r in self.rels:
            loai = (r.get("Type") or "").rsplit("/", 1)[-1]
            p = posixpath.normpath(posixpath.join("/" + thu_muc, r.get("Target") or "")).lstrip("/")
            if loai in ("header", "footer", "footnotes", "endnotes") and p in self.tep:
                self.phan[p] = _parse(self.tep[p])
                if loai in ("header", "footer"):
                    self.rel_dau_trang[r.get("Id")] = p
        self.khoa_bang: dict[str, str] = {}              # mã bảng -> chữ hàng đầu và lần gặp: nhận ra bảng khi mẫu được sửa
        self.bang_ke: set[str] = set()                   # bảng kẻ, không phải khung tiêu đề hay khối chữ ký
        lan_gap: dict[str, int] = {}
        self.bang_word: dict[str, int] = {}              # số bảng trong mã hàng -> thứ tự trong Document.Tables của Word
        for p, root in self.phan.items():
            _bo_mergefield(root)
            for b, tbl in enumerate(root.iter(W + "tbl"), 1):
                mb = ("" if p == self.chinh else p + ":") + str(b)
                hang1 = tbl.find(W + "tr")
                o1 = [] if hang1 is None else hang1.findall(W + "tc")
                dau = "|".join(re.sub(r"\s+", " ", "".join(t.text or "" for t in x.iter(W + "t"))).strip() for x in o1)[:200]
                lan_gap[dau] = lan_gap.get(dau, 0) + 1
                self.khoa_bang[mb] = f"{dau}#{lan_gap[dau]}"
                vien, kieu = tbl.find(f"{W}tblPr/{W}tblBorders"), tbl.find(f"{W}tblPr/{W}tblStyle")
                co_ke = (any(e.get(W + "val", "nil") not in ("nil", "none") for k in ("insideH", "insideV") for e in vien.findall(W + k)) if vien is not None
                         else kieu is not None and re.search("grid|liBang", kieu.get(W + "val", ""), re.I))
                if len(o1) >= 3 or co_ke:
                    self.bang_ke.add(mb)
                if p == self.chinh and next(tbl.iterancestors(W + "tbl", W + "txbxContent"), None) is None:
                    self.bang_word[str(b)] = len(self.bang_word) + 1
                for h, tr in enumerate((x for x in tbl.iter(W + "tr") if next(x.iterancestors(W + "tbl")) is tbl), 1):
                    tr.set(MA_HANG, ("" if p == self.chinh else p + ":") + f"{b}.{h}")
        self.tep["[Content_Types].xml"] = re.sub(rb"application/vnd\.(openxmlformats-officedocument\.wordprocessingml\.template|ms-word\.(document|template)\.macroEnabled(Template)?)\.main\+xml", DOCX_MAIN.encode(),
                                                 self.tep["[Content_Types].xml"])
        for p in [p for p in self.tep if posixpath.dirname(p) == thu_muc and posixpath.basename(p) == "settings.xml"]:
            st = _parse(self.tep[p])
            for m in st.findall(W + "mailMerge"):        # mẫu trộn thư cũ: mở ra Word không hỏi lại nguồn dữ liệu
                st.remove(m)
            self.tep[p] = _ghi(st)

    # ------------------------------------------------------------------------------------------- liệt kê trường
    def liet_ke(self) -> list[tuple[str, tuple, str]]:
        """(nội dung trong ngoặc, các cột [LẶP] bao ngoài, mã hàng của bảng) theo thứ tự trong mẫu. Đếm luôn số ô có trường của mỗi
        hàng (so_o): hàng của khung tiêu đề, khối chữ ký thường chỉ có một ô như vậy."""
        out: list = []
        self.so_o: dict[str, int] = {}

        def di(el, lap, hang):
            sau = list(lap)
            for c in el:
                if not isinstance(c.tag, str):
                    continue
                if c.tag == W + "p":
                    d = _dau_khoi(c)
                    if d and d[0] == "lap":
                        sau.append(d[1])
                        continue
                    if d:
                        if len(sau) == len(lap):
                            raise LoiTron("Mẫu có [HẾT LẶP] hoặc [HẾT LỌC] mà không có [LẶP: …], [LỌC: …] ở trước (hai dấu phải cùng nằm ngoài bảng hoặc cùng trong một ô).")
                        sau.pop()
                        continue
                    text = "".join(t.text or "" for t in _chu_rieng(c))
                    out.extend((next(g for g in m.groups() if g is not None).strip(), tuple(sau), hang) for m in TRUONG.finditer(text))
                    for h in _hop_chu(c):
                        di(h, tuple(sau), hang)
                elif c.tag not in (W + "pPr", W + "sectPr", W + "tblPr", W + "trPr", W + "tcPr"):
                    truoc = len(out)
                    di(c, tuple(sau), c.get(MA_HANG) if c.tag == W + "tr" else hang)
                    if c.tag == W + "tc" and any(h == hang for _, _, h in out[truoc:]):
                        self.so_o[hang] = self.so_o.get(hang, 0) + 1
            if len(sau) > len(lap):
                raise LoiTron(f"Mẫu có {_ten_khoi(sau[-1])} mà thiếu [HẾT {'LỌC' if sau[-1].startswith(DAU_LOC) else 'LẶP'}] (mỗi dấu một đoạn riêng, cùng nằm ngoài bảng hoặc cùng trong một ô).")
        for root in self.phan.values():
            di(root, (), "")
        return out


def _ghi(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ----------------------------------------------------------------------------------------------- trộn
class Tron:
    """Mẫu và tệp dữ liệu đã nạp. Tuỳ chọn (dict): trang, dong_tieu_de (0 = tự tìm), gom_theo (tên cột, "" = mỗi dòng
    một văn bản, "*" = cả danh sách một văn bản), ten_tep (vd "[SoHDTD]"), lap ({mã hàng: bật/tắt} – đổi so với tự nhận), lap_khoa (như lap, khoá là «khoá bảng.số hàng»), bo (các khoá được chọn, thiếu = tất cả),
    hom_nay ("2026-12-25")."""

    def __init__(self, mau: bytes, du_lieu: bytes, ten_du_lieu: str):
        self.mau = Mau(mau)
        self.excel = Excel(du_lieu, ten_du_lieu)
        self.truong = self.mau.liet_ke()
        self._bang: dict = {}

    # ------------------------------------------------------------------------------------------- phân tích
    def _doc_bang(self, trang: str, tieu_de: int) -> Bang:
        if (trang, tieu_de) not in self._bang:
            self._bang[trang, tieu_de] = Bang(self.excel, trang, tieu_de)
        return self._bang[trang, tieu_de]

    def _doan_trang(self, trang: str) -> tuple[str, int]:
        """(trang tính, hàng tiêu đề) khớp nhiều trường của mẫu nhất, tìm trong 10 hàng đầu: trên tiêu đề hay có tên danh sách."""
        ten = {chuan(x) for t, _, _ in self.truong for x in [t] + t.split(":")} - {""}
        chon, diem = None, -1
        for n, _ in self.excel.trang:
            if trang and n != trang:
                continue
            for so, o in islice(self.excel.hang(n, 10), 10):
                d = len(ten & {chuan(x.chu) for x in o.values()})
                if d > diem:
                    chon, diem = (n, so), d
        if chon is None:
            raise LoiTron(f"Trang tính «{trang}» không có dữ liệu." if trang else "Tệp Excel không có dữ liệu.")
        return chon

    def _hang_cong(self, tach: dict, hang: str) -> bool:
        """Hàng cộng ([TỔNG: …], [SỐ DÒNG]) không tự nhân lên, dù có kèm trường của một cột."""
        return any(h == hang and tach[t] and tach[t][0] in ("tong", "sodong") for t, _, h in self.truong)

    def _giong_hang_mau(self, tach: dict, hang: str) -> bool:
        """Hàng của bảng kê có trường ở từ hai ô, không phải hàng cộng ([TỔNG: …], [SỐ DÒNG])."""
        loai = [tach[t][0] for t, _, h in self.truong if h == hang and tach[t]]
        return ma_bang(hang) in self.mau.bang_ke and self.mau.so_o.get(hang, 0) > 1 and loai.count("cot") > 1 and not self._hang_cong(tach, hang)

    def _chuan_bi(self, o: dict) -> dict:
        trang, tieu_de = o.get("trang") or "", int(o.get("dong_tieu_de") or 0)
        if not trang or not tieu_de:
            trang, doan = self._doan_trang(trang)
            tieu_de = tieu_de or doan
        bang = self._doc_bang(trang, tieu_de)
        gom = o.get("gom_theo")
        if gom is None:
            gom = next((c for c in bang.cot if re.search("hdtd|sohd|hopdong|apprseq", chuan(c)) and not chuan(c).startswith("ngay")), "")
        ca = gom == "*"                                 # không tách: mọi dòng vào một văn bản
        ig = bang.tim(gom) if gom and not ca else -1
        if gom and not ca and ig < 0:
            raise LoiTron(f"Không có cột «{gom}» trong trang tính «{trang}».")
        bo: dict[str, list] = {}
        bo_qua = 0
        for d in bang.dong:
            khoa = bang.o(d, ig).chu.strip() if ig >= 0 else "Cả danh sách" if ca else f"Dòng {d[0]}"
            if khoa:
                bo.setdefault(khoa, []).append(d)
            else:
                bo_qua += 1
        tach = {t: _tach(t, bang) for t, _, _ in self.truong}

        # cột có giá trị khác nhau trong cùng một phạm vi (bộ hồ sơ, hay khối [LẶP] bên trong): {phạm vi: {cột: các khoá}}
        khac: dict[tuple, dict[int, list]] = {}
        for pv in {lap for _, lap, _ in self.truong}:
            khoi = {}
            for khoa, ds in bo.items():
                for nhom in self._chia(bang, ds, pv):
                    khoi.setdefault(khoa, []).append(nhom)
            cot = {tach[t][1] for t, lap, _ in self.truong if lap == pv and tach[t] and tach[t][0] == "cot"}
            khac[pv] = {c: ks for c in sorted(cot) if (ks := [k for k, nhoms in khoi.items() if any(len({bang.o(d, c).chu for d in n}) > 1 for n in nhoms)])}
        gom_bang: dict[str, dict] = {}                   # mã bảng -> cột gom riêng
        for mb, khoa in self.mau.khoa_bang.items():
            tc = (o.get("gom_bang") or {}).get(khoa) or {}
            i = bang.tim(tc["gom"]) if tc.get("gom") else -1
            dau = next((lap for _, lap, h in self.truong if h and ma_bang(h) == mb), None)
            if i < 0 or dau is None:
                continue
            g = gom_bang[mb] = {"cot": i, "gop": tc.get("kieu") == "gop", "theo": {}}
            if not g["gop"]:
                ds = bang.dong
                for k in dau:
                    ds = _loc_dong(bang, ds, k[1:]) if k.startswith(DAU_LOC) else ds
                for d in ds:
                    g["theo"].setdefault(bang.o(d, i).chu.strip(), []).append(d)
        hang: dict[str, dict] = {}
        for t, lap, h in self.truong:
            if h and tach[t] and tach[t][0] in ("stt", "cot"):         # hàng chỉ có [TỔNG: …], [HÔM NAY]: không có gì để lặp
                x = hang.setdefault(h, {"ma": h, "truong": [], "lap": False})
                x["truong"].append(t)
                x["lap"] = x["lap"] or tach[t][0] == "stt" or tach[t][0] == "cot" and (tach[t][1] in khac[lap] and not self._hang_cong(tach, h) and self.mau.so_o.get(h, 0) > 1 and (not ca or self._giong_hang_mau(tach, h)) or ma_bang(h) in gom_bang and self._giong_hang_mau(tach, h))
        for h, v in (o.get("lap") or {}).items():
            if h in hang:
                hang[h]["lap"] = bool(v)
        for h, x in hang.items():                        # theo bảng và số hàng trong bảng: mẫu vừa được sửa thì mã hàng có thể đã đổi
            v = (o.get("lap_khoa") or {}).get(f"{self.mau.khoa_bang[ma_bang(h)]}.{h.rpartition('.')[2]}")
            if v is not None:
                x["lap"] = v is True
        hom_nay = o.get("hom_nay")
        ngay = datetime.strptime(hom_nay, "%Y-%m-%d") if hom_nay else datetime.combine(date.today(), datetime.min.time())
        ten = o.get("ten_tep") or (f"[{bang.cot[ig]}]" if ig >= 0 else "Ca danh sach" if ca else "[STT]")
        return {"trang": trang, "bang": bang, "gom": bang.cot[ig] if ig >= 0 else gom, "bo": bo, "bo_qua": bo_qua, "tach": tach, "khac": khac, "hang": hang, "gom_bang": gom_bang, "lap": {h for h, x in hang.items() if x["lap"]},
                "hom_nay": O(ghi_ngay(ngay, "dd/MM/yyyy"), None, ngay), "ten_tep": ten}

    @staticmethod
    def _mo_rong(c: dict, g: dict, ds: list) -> list:
        """Mọi dòng của danh sách có cùng giá trị ở cột gom của bảng với các dòng của văn bản."""
        gt = {c["bang"].o(d, g["cot"]).chu.strip() for d in ds} - {""}
        out = NhomDong(sorted((d for v in gt for d in g["theo"].get(v, [])), key=lambda d: d[0]))
        out.dau = ds[0]
        return out or ds

    @staticmethod
    def _cong_duoc(c: dict, i: int) -> bool:
        """Cột số tiền, cộng được khi nhiều dòng ghi chung một hàng."""
        ten, os = chuan(c["bang"].cot[i]), [x for d in c["bang"].dong if (x := c["bang"].o(d, i)).chu.strip()]
        so = all(x.ngay is None and (x.so is not None or so_tu_chu(x.chu) is not None) and not any(p[6] for p in x.dang.phan) for x in os)
        return bool(os and so and not TEN_KHONG_CONG.search(ten) and (TEN_CONG.search(ten) or any(p[2] for x in os for p in x.dang.phan)))

    def _chia(self, bang: Bang, ds: list, lap: tuple) -> list[list]:
        """Chia các dòng của một bộ theo các cột [LẶP] lồng nhau."""
        nhom = [ds]
        for cot in lap:
            nhom = [x for n in nhom for x in self._khoi(bang, n, cot)]
        return nhom

    @staticmethod
    def _khoi(bang: Bang, ds: list, cot: str) -> list[list]:
        if cot.startswith(DAU_LOC):                      # không còn dòng nào: bỏ cả khối
            con = _loc_dong(bang, ds, cot[1:])
            return [con] if con else []
        if not cot:
            return [[d] for d in ds]
        i = bang.tim(cot)
        if i < 0:
            raise LoiTron(f"Không có cột «{cot}» dùng trong [LẶP: {cot}] của mẫu.")
        out: dict[str, list] = {}
        for d in ds:
            out.setdefault(bang.o(d, i).chu.strip(), []).append(d)
        return list(out.values())

    def _canh_bao(self, c: dict) -> list[str]:
        bang, out = c["bang"], []

        def ke(ks):
            return ", ".join(ks[:CANH_BAO_TOI_DA]) + (f" … ({len(ks)} bộ)" if len(ks) > CANH_BAO_TOI_DA else "")
        thieu = self._thieu(c)
        if thieu:
            out.append("Trường không có trong dữ liệu, giữ nguyên trong văn bản: " + ", ".join(f"[{t}]" for t in thieu))
        if not self.truong:
            out.append("Mẫu chưa có trường nào. Gõ tên cột trong ngoặc vuông vào chỗ cần điền, vd [TenKH].")
        nhieu = [k for k, ds in c["bo"].items() if len(ds) > 1]
        if nhieu and not c["lap"] and not any(lap for _, lap, _ in self.truong) and self.truong:
            out.append(f"{len(nhieu)} bộ có nhiều dòng dữ liệu nhưng mẫu chưa có hàng lặp nên chỉ dòng đầu được ghi. Thêm vào bảng một hàng mẫu, vd [STT] | [tên cột] | …")
        # chỗ chỉ ghi một giá trị mà dữ liệu trong bộ có nhiều giá trị
        lech: dict[int, list] = {}
        for t, lap, h in self.truong:
            x = c["tach"][t]
            if x and x[0] == "cot" and h not in c["lap"] and x[1] in c["khac"][lap]:
                lech[x[1]] = c["khac"][lap][x[1]]
        if c["lap"] or any(lap for _, lap, _ in self.truong):
            out += [f"Cột «{bang.cot[i]}» có giá trị khác nhau trong cùng một bộ, văn bản ghi giá trị của dòng đầu: {ke(ks)}" for i, ks in sorted(lech.items())]
        dung = {x[1] for x in c["tach"].values() if x and x[1] >= 0}
        loi = [str(d[0]) for d in bang.dong if any(re.fullmatch(r"#(N/A|REF!|VALUE!|NAME\?|DIV/0!|NUM!|NULL!)", bang.o(d, i).chu) for i in dung)]
        if loi:
            out.append(f"Ô Excel đang báo lỗi (#N/A, #REF! …) ở hàng {', '.join(loi[:CANH_BAO_TOI_DA])}" + (f" … ({len(loi)} hàng)" if len(loi) > CANH_BAO_TOI_DA else ""))
        # [LỌC]: khối không có dòng nào thì cả bảng biến mất; dòng không vào bảng nào thì mất khỏi văn bản
        khoi_loc = list(dict.fromkeys(lap[:i + 1] for _, lap, _ in self.truong for i, k in enumerate(lap) if k.startswith(DAU_LOC)))
        for lap in khoi_loc:
            ks = [k for k, ds in c["bo"].items() if self._chia(bang, ds, lap[:-1]) and not self._chia(bang, ds, lap)]
            if ks:
                out.append(f"Phần {_ten_khoi(lap[-1])} không có dòng nào nên không ghi ra ở: {ke(ks)}")
        ghi = {lap for _, lap, h in self.truong if h in c["lap"] or any(not k.startswith(DAU_LOC) for k in lap)}
        if khoi_loc and ghi:
            sot = []
            for ds in c["bo"].values():
                co = {d[0] for lap in ghi for n in self._chia(bang, ds, lap) for d in n}
                sot += [str(d[0]) for d in ds if d[0] not in co]
            if sot:
                out.append(f"Dòng không khớp điều kiện của bảng nào nên không có trong văn bản: hàng Excel {', '.join(sot[:CANH_BAO_TOI_DA])}" + (f" … ({len(sot)} hàng)" if len(sot) > CANH_BAO_TOI_DA else ""))
        if c["bo_qua"]:
            out.append(f"Bỏ qua {c['bo_qua']} dòng để trống cột «{c['gom']}».")
        return out

    def _thieu(self, c: dict) -> list[str]:
        return list(dict.fromkeys(t for t, _, _ in self.truong if c["tach"][t] is None and chuan(t) and not chuan(t).isdigit()))

    def _o_trong(self, c: dict) -> list[dict]:
        """Trường có cột trong Excel nhưng ô trống: [{cột, khoá các bộ bị}]. Hàng lặp: dòng nào trống cũng tính; chỗ ghi một giá trị: dòng đầu; tổng: mọi dòng đều trống."""
        bang, out = c["bang"], {}
        for t, lap, h in self.truong:
            x = c["tach"][t]
            if not x or x[1] < 0:
                continue
            for k, ds in c["bo"].items():
                khoi, g = self._chia(bang, ds, lap), c["gom_bang"].get(ma_bang(h))
                if g and not g["gop"] and (h in c["lap"] or x[0] == "tong"):
                    khoi = [self._mo_rong(c, g, n) for n in khoi]
                for nhom in [[d] for n in khoi for d in n] if h in c["lap"] else khoi:
                    trong = [not bang.o(d, x[1]).chu.strip() for d in nhom]
                    if all(trong) if x[0] == "tong" else trong[0]:
                        out.setdefault(x[1], set()).add(k)
        return [{"cot": bang.cot[i], "bo": [k for k in c["bo"] if k in ks]} for i, ks in sorted(out.items())]

    def xem(self, o: dict) -> dict:
        """Thông tin cho màn hình trước khi trộn."""
        c = self._chuan_bi(o)
        ten = self._dat_ten(c, list(c["bo"]))
        co_hang = {ma_bang(h) for h in c["hang"] if h in c["lap"] or self._giong_hang_mau(c["tach"], h)}
        gb = c["gom_bang"]
        return {"trang": [n for n, _ in self.excel.trang], "trang_chon": c["trang"], "dong_tieu_de": c["bang"].hang_tieu_de, "cot": c["bang"].cot, "gom_theo": c["gom"], "ten_tep": c["ten_tep"],
                "hang": [dict(x, bang=self.mau.bang_word.get(ma_bang(h), 0), mau=self._giong_hang_mau(c["tach"], h), khoa=self.mau.khoa_bang[ma_bang(h)],
                              gom=c["bang"].cot[gb[ma_bang(h)]["cot"]] if ma_bang(h) in gb else "", kieu="gop" if gb.get(ma_bang(h), {}).get("gop") else "",
                              cong=list(dict.fromkeys(c["bang"].cot[c["tach"][t][1]] for t in x["truong"] if c["tach"][t][0] == "cot" and self._cong_duoc(c, c["tach"][t][1]))), loc=[k[1:] for k in next(lap for _, lap, ma in self.truong if ma == h) if k.startswith(DAU_LOC)]) for h, x in c["hang"].items()],
                "bang_chua": [{"ma": b, "bang": i, "khoa": self.mau.khoa_bang[b]} for b, i in self.mau.bang_word.items() if b in self.mau.bang_ke and b not in co_hang], "thieu": self._thieu(c), "canh_bao": self._canh_bao(c), "trong": self._o_trong(c),
                "bo": [{"khoa": k, "so_dong": len(ds), "ten": ten[k]} for k, ds in c["bo"].items()]}

    # ------------------------------------------------------------------------------------------- điền
    def _gia_tri(self, c: dict, s: str, ds: list, so: int) -> str | None:
        t = c["tach"][s] if s in c["tach"] else c["tach"].setdefault(s, _tach(s, c["bang"]))
        if t is None:
            return None
        loai, i, cach = t
        bang = c["bang"]
        if loai == "stt":
            return str(so)
        if loai == "sodong":
            return str(len(ds))
        if loai == "homnay":
            return ghi_theo(c["hom_nay"], cach)
        if loai == "cot" and getattr(ds, "gop", False) and len(ds) > 1:
            # nhiều dòng ghi chung một hàng: số tiền thì cộng, còn lại ghi các giá trị khác nhau
            if not self._cong_duoc(c, i):
                return "; ".join(dict.fromkeys(v for d in ds if (v := ghi_theo(bang.o(d, i), cach)).strip()))
        elif loai == "cot":
            return ghi_theo(bang.o(getattr(ds, "dau", None) or ds[0], i), cach)
        tong, dang = Decimal(0), None
        for d in ds:
            x = bang.o(d, i)
            v = x.so if x.so is not None else so_tu_chu(x.chu)
            if v is not None:
                tong += v
                dang = dang or (x.dang if x.so is not None and not x.dang.chung else None)
        x = O.tu_so(tong, dang) if dang else O(("-" if tong < 0 else "") + ghi_so(abs(tong), True), tong)
        return ghi_theo(x, cach)

    def _thay(self, c: dict, s: str, ds: list, so: int) -> str:
        """Thay trường trong một dòng chữ (tên tệp)."""
        def mot(m):
            v = self._gia_tri(c, next(g for g in m.groups() if g is not None).strip(), ds, so)
            return m.group(0) if v is None else v
        return TRUONG.sub(mot, s)

    def _dat_ten(self, c: dict, khoa: list[str]) -> dict[str, str]:
        out, co = {}, set()
        for so, k in enumerate(khoa, 1):
            s = re.sub(r"\s+", " ", re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", self._thay(c, c["ten_tep"], c["bo"][k], so)))[:120].strip(" .") or f"Van ban {so}"
            if re.fullmatch(r"(con|prn|aux|nul|com\d|lpt\d)(\..*)?", s, re.I | re.A):
                s = "_" + s
            ten, n = s, 2
            while ten.lower() in co:
                ten, n = f"{s} ({n})", n + 1
            co.add(ten.lower())
            out[k] = ten
        return out

    def _dien_doan(self, c, p, ds, so):
        ts = _chu_rieng(p)
        chu = [t.text or "" for t in ts]
        goc = "".join(chu)
        doi = False
        for m in reversed(list(TRUONG.finditer(goc)) if "[" in goc or "«" in goc or "<<" in goc else []):
            v = self._gia_tri(c, next(g for g in m.groups() if g is not None).strip(), ds, so)
            if v is None:
                continue
            doi, dau, vt = True, True, 0
            for i, t in enumerate(ts):
                dai = len(t.text or "")
                a, b = max(m.start(), vt), min(m.end(), vt + dai)
                if a < b:
                    chu[i] = chu[i][:a - vt] + (v if dau else "") + chu[i][b - vt:]
                    dau = False
                vt += dai
        if doi:
            for t, s in zip(ts, chu):
                if s == (t.text or ""):
                    continue
                dong = s.split("\n")
                t.text = dong[0]
                t.set(XML_SPACE, "preserve")
                for d in dong[1:]:                       # xuống dòng trong ô Excel
                    br = etree.Element(W + "br")
                    t.addnext(br)
                    t = etree.Element(W + "t")
                    t.text = d
                    t.set(XML_SPACE, "preserve")
                    br.addnext(t)
        for h in _hop_chu(p):
            self._dien(c, h, ds, so)

    def _dien(self, c, el, ds, so):
        """Điền mọi thứ nằm trong el. ds: các dòng dữ liệu của phạm vi này; so: số thứ tự của phạm vi."""
        con = [x for x in el if isinstance(x.tag, str)]
        i, co_khoi = 0, False
        while i < len(con):
            x = con[i]
            d = _dau_khoi(x)
            if d and d[0] == "lap":
                sau, j, co_khoi = 1, i + 1, True
                while True:
                    e = _dau_khoi(con[j])
                    sau += 0 if e is None else 1 if e[0] == "lap" else -1
                    if sau == 0:
                        break
                    j += 1
                ruot = con[i + 1:j]
                khoi = self._khoi(c["bang"], ds, d[1])
                for k, nhom in enumerate(khoi, 1):
                    tam = etree.Element(W + "body")
                    for r in ruot:
                        tam.append(copy.deepcopy(r) if k == 1 else _nhan_ban(r))
                    self._dien(c, tam, nhom, so if d[1].startswith(DAU_LOC) else k)
                    for r in list(tam):
                        x.addprevious(r)
                for r in con[i:j + 1]:
                    el.remove(r)
                if el.tag == W + "tc" and (len(el) == 0 or el[-1].tag != W + "p"):
                    etree.SubElement(el, W + "p")        # ô phải kết thúc bằng một đoạn
                i = j + 1
                continue
            if x.tag == W + "p":
                self._dien_doan(c, x, ds, so)
            elif x.tag == W + "tr" and x.get(MA_HANG) in c["lap"]:
                j = i                                    # các hàng lặp liền nhau: một dòng dữ liệu chiếm cả cụm
                while j < len(con) and con[j].tag == W + "tr" and con[j].get(MA_HANG) in c["lap"]:
                    j += 1
                cum = con[i:j]
                g, nhom_hang = c["gom_bang"].get(ma_bang(x.get(MA_HANG))), [[d] for d in ds]
                if g and g["gop"]:
                    theo: dict[str, NhomDong] = {}
                    for d in ds:
                        theo.setdefault(c["bang"].o(d, g["cot"]).chu.strip(), NhomDong()).append(d)
                    nhom_hang = list(theo.values())
                    for n in nhom_hang:
                        n.gop = True
                for r in cum:
                    r.attrib.pop(MA_HANG)
                    pr = r.find(W + "trPr")
                    for h in pr.findall(W + "tblHeader") if pr is not None else []:
                        pr.remove(h)
                for k, dong in enumerate(nhom_hang, 1):
                    for r in cum:
                        moi = copy.deepcopy(r) if k == 1 else _nhan_ban(r)
                        x.addprevious(moi)
                        self._dien(c, moi, dong, k)
                for r in cum:
                    el.remove(r)
                i = j
                continue
            elif x.tag not in (W + "pPr", W + "sectPr", W + "tblPr", W + "trPr", W + "tcPr"):
                x.attrib.pop(MA_HANG, None)
                tr = next((r.get(MA_HANG) for r in x.iter(W + "tr")), None) if x.tag == W + "tbl" else None
                g = c["gom_bang"].get(ma_bang(tr or ""))
                self._dien(c, x, self._mo_rong(c, g, ds) if g and not g["gop"] else ds, so)
            i += 1
        for t in el.findall(W + "tbl") if co_khoi else []:             # hai bảng sát nhau: Word nhập thành một
            s = t.getnext()
            if s is not None and s.tag == W + "tbl":
                t.addnext(etree.Element(W + "p"))

    @staticmethod
    def _so_hinh(root, tu: int = 0) -> int:
        """Đánh lại mã hình từ tu + 1 (phải khác nhau trong cả tài liệu); trả về mã cuối."""
        for x in root.iter(WP + "docPr"):
            tu += 1
            x.set("id", str(tu))
        return tu

    def _mot(self, c: dict, ds: list, so: int) -> dict[str, bytes]:
        tep = dict(self.mau.tep)
        for p, goc in self.mau.phan.items():
            root = copy.deepcopy(goc)
            self._dien(c, root, ds, so)
            if p == self.mau.chinh:
                self._so_hinh(root)
            tep[p] = _ghi(root)
        return tep

    def _gop(self, c: dict, bo: list[tuple[int, list]], bao=None) -> dict[str, bytes]:
        """Mọi văn bản nối vào một tệp, mỗi văn bản sang trang mới, số trang và danh sách đánh số lại từ đầu."""
        m = self.mau
        tep = dict(m.tep)
        goc = m.phan[m.chinh]
        if any(True for _ in goc.iter(W + "footnoteReference", W + "endnoteReference")):
            raise LoiTron("Mẫu có chú thích chân trang nên không gộp vào một tệp được. Hãy chọn xuất mỗi bộ một tệp.")
        dau_trang = {i: p for i, p in m.rel_dau_trang.items() if TRUONG.search("\n".join("".join(t.text or "" for t in _chu_rieng(d)) for d in m.phan[p].iter(W + "p")))}
        rels, ct = copy.deepcopy(m.rels), _parse(m.tep["[Content_Types].xml"])
        thu_muc = posixpath.dirname(m.chinh)
        rel_so = next((r for r in rels if (r.get("Type") or "").endswith("/numbering")), None)
        p_so = posixpath.normpath(posixpath.join("/" + thu_muc, rel_so.get("Target"))).lstrip("/") if rel_so is not None else ""
        danh_so = _parse(tep[p_so]) if p_so in tep else None
        dung = list(dict.fromkeys(x.get(W + "val") for x in goc.iter(W + "numId"))) if danh_so is not None else []
        nums = {n.get(W + "numId"): n for n in danh_so.findall(W + "num")} if danh_so is not None else {}
        dung = [i for i in dung if i in nums]
        moi_so = max([int(i) for i in nums] + [0])
        so_dau, num_cuoi = {}, list(nums.values())[-1] if nums else None
        for i in dung:                                    # số bắt đầu của từng cấp trong danh sách
            a = next((a for a in danh_so.findall(W + "abstractNum") if a.get(W + "abstractNumId") == nums[i].find(W + "abstractNumId").get(W + "val")), None)
            so_dau[i] = {x.get(W + "ilvl"): x.find(W + "start").get(W + "val") for x in (a.findall(W + "lvl") if a is not None else []) if x.find(W + "start") is not None}

        root = copy.deepcopy(goc)
        than = root.find(W + "body")
        for x in list(than):
            than.remove(x)
        than.text = CHO_THAN
        khuc, hinh = [], 0                                # ghi từng văn bản ra chữ rồi nối: nhanh hơn nhiều so với dồn vào một cây
        for so, (stt, ds) in enumerate(bo, 1):
            b = copy.deepcopy(goc.find(W + "body")) if so == 1 else _nhan_ban(goc.find(W + "body"))
            self._dien(c, b, ds, stt)
            cuoi = b.find(W + "sectPr")
            if cuoi is None:
                cuoi = etree.SubElement(b, W + "sectPr")
            sects = [x for x in b.iter(W + "sectPr")]
            if so > 1:
                kieu = _con_sect(sects[0], "type")
                if kieu.get(W + "val") not in ("oddPage", "evenPage"):
                    kieu.set(W + "val", "nextPage")
                trang = _con_sect(sects[0], "pgNumType")
                if trang.get(W + "start") is None:
                    trang.set(W + "start", "1")
                doi = {}
                for i in dung:                            # danh sách đánh số: mỗi văn bản đếm lại từ đầu
                    moi_so += 1
                    doi[i] = str(moi_so)
                    n = copy.deepcopy(nums[i])
                    n.set(W + "numId", doi[i])
                    for a in [a for a in n.attrib if a.endswith("}durableId")]:
                        del n.attrib[a]
                    for k in range(9):
                        o = next((x for x in n.findall(W + "lvlOverride") if x.get(W + "ilvl") == str(k)), None)
                        if o is None:
                            o = etree.SubElement(n, W + "lvlOverride")
                            o.set(W + "ilvl", str(k))
                        if o.find(W + "startOverride") is None:
                            st = etree.Element(W + "startOverride")
                            st.set(W + "val", so_dau[i].get(str(k), "1"))
                            o.insert(0, st)
                    num_cuoi.addnext(n)
                    num_cuoi = n
                for x in b.iter(W + "numId"):
                    if x.get(W + "val") in doi:
                        x.set(W + "val", doi[x.get(W + "val")])
            for rid, p in dau_trang.items():              # đầu trang, chân trang có trường: mỗi văn bản một bản riêng
                ten, duoi = posixpath.splitext(posixpath.basename(p))
                moi, id_moi = f"{ten}_{so}{duoi}", f"{rid}_{so}"
                h = copy.deepcopy(m.phan[p])
                self._dien(c, h, ds, stt)
                tep[f"{posixpath.dirname(p)}/{moi}"] = _ghi(h)
                rel_cu = f"{posixpath.dirname(p)}/_rels/{posixpath.basename(p)}.rels"
                if rel_cu in tep:
                    tep[f"{posixpath.dirname(p)}/_rels/{moi}.rels"] = tep[rel_cu]
                r = copy.deepcopy(next(x for x in rels if x.get("Id") == rid))
                r.set("Id", id_moi)
                r.set("Target", posixpath.join(posixpath.dirname(r.get("Target")), moi))
                rels.append(r)
                loai = next((x for x in ct if x.get("PartName") == "/" + p), None)
                if loai is not None:
                    loai = copy.deepcopy(loai)
                    loai.set("PartName", f"/{posixpath.dirname(p)}/{moi}")
                    ct.append(loai)
                for s in sects:
                    for x in s:
                        if x.get(R + "id") == rid:
                            x.set(R + "id", id_moi)
            if so < len(bo):
                b.remove(cuoi)
                cuoi.tail = None
                p = b[-1] if len(b) and b[-1].tag == W + "p" and b[-1].find(f"{W}pPr/{W}sectPr") is None else etree.SubElement(b, W + "p")
                ppr = p.find(W + "pPr")
                if ppr is None:
                    ppr = etree.Element(W + "pPr")
                    p.insert(0, ppr)
                sua = ppr.find(W + "pPrChange")
                ppr.append(cuoi) if sua is None else sua.addprevious(cuoi)
            hinh = self._so_hinh(b, hinh)
            chu = etree.tostring(b, encoding="UTF-8")
            khuc.append(chu[chu.index(b">") + 1:chu.rindex(b"</")])
            if bao:
                bao(so, len(bo))
        tep[m.chinh] = _ghi(root).replace(CHO_THAN.encode(), b"".join(khuc))
        tep[m.tep_rel], tep["[Content_Types].xml"] = _ghi(rels), _ghi(ct)
        if danh_so is not None:
            tep[p_so] = _ghi(danh_so)
        return tep

    def _chon(self, c: dict, o: dict) -> list[tuple[str, int, list]]:
        """(khoá, số thứ tự trong cả danh sách, các dòng) của các bộ được chọn."""
        chon = None if o.get("bo") is None else set(o["bo"])
        bo = [(k, i, ds) for i, (k, ds) in enumerate(c["bo"].items(), 1) if chon is None or k in chon]
        if not bo:
            raise LoiTron("Không có bộ hồ sơ nào để trộn.")
        return bo

    def tung_tep(self, o: dict):
        """Lần lượt (tên tệp không đuôi, nội dung .docx) cho từng bộ hồ sơ được chọn."""
        c = self._chuan_bi(o)
        ten = self._dat_ten(c, list(c["bo"]))
        for k, stt, ds in self._chon(c, o):
            yield ten[k], _nen(self._mot(c, ds, stt))

    def mot_tep(self, o: dict, bao=None) -> bytes:
        """Mọi bộ hồ sơ được chọn trong một tệp .docx."""
        c = self._chuan_bi(o)
        return _nen(self._gop(c, [(stt, ds) for _, stt, ds in self._chon(c, o)], bao))


def _nen(tep: dict[str, bytes]) -> bytes:
    f = io.BytesIO()
    with zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as z:
        for n in sorted(tep, key=lambda n: (n != "[Content_Types].xml", n != "_rels/.rels")):
            z.writestr(n, tep[n])
    return f.getvalue()
