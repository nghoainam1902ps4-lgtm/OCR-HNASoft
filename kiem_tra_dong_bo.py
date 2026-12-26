"""Kiểm tra ba bản (OCR Python, OCR .NET, add-in Word) còn khớp nhau. Chạy sau MỖI lần sửa; hai bộ đóng gói cũng tự chạy.

    .venv\\Scripts\\python.exe kiem_tra_dong_bo.py            biên dịch rồi kiểm tra
    .venv\\Scripts\\python.exe kiem_tra_dong_bo.py --khong-dung   dùng bản đã biên dịch sẵn

Kiểm tra gì:
  1. Dựng cùng một văn bản bằng nd30_docx.py và Nd30.cs với từng thông số lần lượt đổi khác, các quy chuẩn có sẵn, các bộ thông
     số ngẫu nhiên và kiểu của phiên bản cũ: hai tệp Word phải giống nhau (chữ, cỡ, đậm, lề, giãn dòng, bảng, số trang …).
  2. Mỗi thông số trong kieu_co_san.json phải thật sự làm tệp Word thay đổi – không có ô cài đặt «để cho có».
  3. Đọc / nâng cấp / giới hạn giá trị giống nhau ở Python và C#; phần «hợp chuẩn» giống nhau ở JavaScript (web) và C#.
  4. Xuất Excel: xlsx_export.py và XlsxExport.cs ghi ra XML giống hệt nhau từ cùng một file Word (văn bản mẫu theo từng quy chuẩn,
     bảng mẫu, bảng ngẫu nhiên), đủ chữ của file Word trên một trang tính.
  5. Add-in (nếu có thư mục addin): mọi thông số đi qua RulePackConfig rồi về lại nguyên vẹn; định nghĩa nhúng trong
     HnaVB.Core.dll đúng là tệp kieu_co_san.json hiện tại.
  6. Trộn văn bản, tính năng riêng của add-in (addin/kiem_tra_tron): kết quả đúng ở mẫu, ở các mẫu khó sinh ngẫu nhiên giống bản đối chiếu.
"""
from __future__ import annotations

import json
import os
import random
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
os.environ["KIEU_VAN_BAN_DIR"] = str(ROOT / "kieu_van_ban")          # không đụng cấu hình của người dùng

from docx import Document  # noqa: E402
from PIL import Image  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

import bang_bieu  # noqa: E402
import docx_export  # noqa: E402
import kieu_van_ban as kv  # noqa: E402
import nd30_docx  # noqa: E402
import xlsx_export  # noqa: E402

EXE = ROOT / "dotnet" / "OcrApp" / "bin" / "Release" / "net472" / "OCR-TiengViet.exe"
ADDIN = ROOT / "addin" / "src"
ADDIN_DLL = ADDIN / "HnaVB.Addin" / "bin" / "Release" / "net48" / "HnaVB.Core.dll"
NOTE = {"ten", "goc", "nguon", "nhan_biet"}          # thông tin, không phải định dạng


def excel_samples() -> list[list[str]]:
    """Văn bản từng trang – bảng gộp ô, nối trang, chữ tô màu, số viết nhiều kiểu, ô và đoạn cao hơn một hàng Excel; rồi bảng ngẫu nhiên."""
    sep = "|------|-----------|----------|------|--------|"
    a = f"""# THỬ =1+1 & <ký tự> "nháy"
\ue002chữ cần xem\ue003 và \ue000đã sửa\ue001
* mục có dấu đầu dòng
| Nhóm | << | Số tiền | Tỷ lệ | Ngày |
{sep}
| A | Mục một | 1.234.567 | 8,5% | 19/12/2026 |
| ^^ | Mục hai rất dài để kiểm tra việc xuống dòng trong ô khi cột hẹp | (2.500.000) | 12% | 29/02/2027 |
| B | \ue002Mục ba\ue003 | 7.000.000 đ | \ue0000,5%\ue001 | 1/1/2027 |
| **Cộng** | << | =SUM(A1) | 1.1 | 0123456 |"""
    b = f"16\n| Nhóm | << | Số tiền | Tỷ lệ | Ngày |\n{sep}\n| C | trang sau<br>dòng 2 | 1.000 | 1% | 02/01/2027 |\n\nHết bảng."
    c = "| a | b |\n|---|---|\n| 1 | **đậm** *nghiêng* |\n| << | ^^ |\n\nx | y\n---|---\n-5 | 1.234,56"
    dai = "Đoạn rất dài để quá chiều cao một hàng. " * 60
    d = f"{dai}\n\n| Mục | Nội dung | Số |\n|------|----------|-----|\n| 1 | {dai}<br>{dai} | 123.456.789.012 |\n| 2 | ngắn | 5 |"
    out = [[a, b, c], [d], ["Chỉ có chữ.\n\n- gạch đầu dòng"], [""]]
    rnd = random.Random(20261219)
    words = ["Tiền gửi", "**Cộng**", "1.000", "12,5", "1,234", "(3.400.000)", "0,25%", "100%", "31/12/2026", "32/01/2026", "007", "1.2.3", "2026", "−7", "1234567890", "5.000 VNĐ", "", "", "<<", "^^",
             "dòng 1<br>dòng 2 dài hơn một chút", "\ue0001.500\ue001", "\ue002sai\ue003 chính tả", "a|b".replace("|", "/"), "***đậm nghiêng***", "`mã`", "* _", "17,350,000.50"]
    for _ in range(40):
        pages = []
        for _ in range(rnd.randint(1, 3)):
            n = rnd.randint(1, 7)
            lines = ["| " + " | ".join(rnd.choice(words) for _ in range(n)) + " |" for _ in range(rnd.randint(1, 9))]
            lines.insert(rnd.choice([0, 1, 1]), "|" + "|".join("-" * rnd.choice([3, 3, 5, 12, 40]) for _ in range(n)) + "|")
            pages.append("\n".join((["Dòng trước bảng"] if rnd.random() < 0.5 else []) + lines + (["", "Dòng sau"] if rnd.random() < 0.5 else [])))
        out.append(pages)
    return out


def missing_text(word: Path, sheet: bytes) -> list[str]:
    """Đoạn chữ của file Word không thấy trong trang tính (ô đã đổi thành số thì chỉ đếm), và các vùng gộp chồng nhau."""
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    root = ET.fromstring(sheet)
    have, numbers = " ".join("".join("".join(t.itertext()) for t in c.iter(ns + "t")) for c in root.iter(ns + "c")), len(list(root.iter(ns + "v")))
    have = "".join(have.split())
    out, values = [], 0
    for p in Document(str(word)).element.body.iter(qn("w:p")):
        text = "".join(t.text or "" for t in p.iter(qn("w:t")))
        if "".join(text.split()) not in have:
            if xlsx_export.value_of(text):
                values += 1
            else:
                out.append("thiếu " + text[:60])
    if values > numbers:
        out.append(f"thiếu số: {numbers}/{values}")
    used = set()
    for m in root.iter(ns + "mergeCell"):
        (c1, r1), (c2, r2) = (re.fullmatch(r"([A-Z]+)([0-9]+)", x).groups() for x in m.get("ref").split(":"))
        num = lambda s: sum((ord(ch) - 64) * 26 ** k for k, ch in enumerate(reversed(s)))  # noqa: E731
        area = {(r, c) for r in range(int(r1), int(r2) + 1) for c in range(num(c1), num(c2) + 1)}
        out += ["ô gộp chồng nhau " + m.get("ref")] if area & used else []
        used |= area
    return out


# ----------------------------------------------------------------------------
# Văn bản thử (hư cấu): khối tiêu đề, căn cứ, điều, bảng, phụ lục, nơi nhận nhiều dòng, chữ ký
# ----------------------------------------------------------------------------
def _line(top: int, *cols) -> dict:
    words = []
    for x, text in cols:
        for w in text.split():
            words.append([x, x + 14 * len(w), w])
            x += 14 * len(w) + 10
    return {"top": top, "bottom": top + 30, "words": words}


def sample_pages() -> list[dict]:
    head = [_line(100, (120, "Ngân hàng Thử Nghiệm"), (900, "CỘNG HÒA XÃ HỘI CHỦ NGHIA VIỆT NAM")),
            _line(150, (140, "Chi nhánh Số Một"), (960, "Độc lập - Tự do - Hạnh phúc")),
            _line(220, (180, "Số: 01/QĐ-TN"), (930, "Thử Nghiệm, ngày 19 tháng 12 năm 2026"))]
    title = [_line(320, (620, "QUYẾT ĐỊNH")), _line(370, (560, "Về việc thử đồng bộ"))]
    body = ["Căn cứ Nghị định số 30/2020/NĐ-CP của Chính phủ;", "Giám đốc ban hành Quyết định như sau.", "Điều 1. Ban hành kèm theo Quyết định này bảng thông số.",
            "Nội dung thử nghiệm có chữ **đậm** và chữ thường để so hai bản với nhau."]
    foot = [_line(1700, (120, "Nơi nhận:"), (1000, "KT. GIÁM ĐỐC")), _line(1750, (120, "- Như Điều 1,"), (1010, "PHÓ GIÁM ĐỐC")),
            _line(1800, (120, "• Phòng Tổng hợp")), _line(1850, (120, "(để thực hiện);")), _line(1900, (120, "- Lưu: VT"), (1010, "Nguyễn Văn Mẫu"))]
    lines = head + title + [_line(450 + 60 * i, (120, t)) for i, t in enumerate(body)] + foot
    table = "| Nội dung | Số tiền |\n|----------|--------|\n| Khoản một | 1.000 |\n| Khoản hai | 2.000 |"
    # ô có bảng con: chữ trên, giữa, dưới; hai bảng con khác cột; ô gộp; rồi bảng kéo sang trang sau (cùng khung ngoài, khác bảng con)
    long = """| STT | Tiêu chí | Nội dung | << | << |
|-----|----------|------|----------------|------------|
| 1 | Không có bảng con | Một đoạn chữ | << | << |
| 2 | Có bảng con | ▣ Chữ trên<br>- dòng hai ▣ | << | << |
| ^^ | ^^ | TT | Nội dung bảng con | Ghi chú |
| ^^ | ^^ | 1 | \ue002Dòng một\ue003 | Gộp hai hàng |
| ^^ | ^^ | 2 | Dòng hai | ^^ |
| ^^ | ^^ | Chữ giữa | << | << |
| ^^ | ^^ | 1.000 | Bảng con thứ hai | << |
| ^^ | ^^ | 2.000 | << | 5% |
| ^^ | ^^ | **Chữ dưới** | << | << |
| 3 | Bảng con chiếm cả ô | ▣ TT | Mã | Ghi chú ▣ |
| ^^ | ^^ | 1 | A-1 | x |
| 4 | ▣ dấu lẻ | ô sửa tay | << | ▣ |"""
    sau = """|-----|----------|----------------|-----------------|
| 5 | Trang sau | ▣ TT | Khác cột ▣ |
| ^^ | ^^ | 1 | 2 |
| 6 | ▣ Không hợp lệ ▣ | a | b |
| ^^ | c | d | e |"""
    text = "\n".join([" ".join(w[2] for w in l["words"]) for l in head + title] + body + [table, "Bảng có bảng con:", long] + [" ".join(w[2] for w in l["words"]) for l in foot])
    letter = [_line(100, (120, "CHI NHÁNH SỐ MỘT"), (900, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")),
              _line(200, (150, "Số: 02/TN-TH"), (930, "Thử Nghiệm, ngày 20 tháng 12 năm 2026")), _line(250, (150, "V/v thử công văn"))]
    second = letter + [_line(350, (500, "Kính gửi: Phòng Thử Nghiệm")), _line(420, (120, "Đoạn văn của công văn thứ hai, sang phần mới."))]
    # tên Agribank ngắt dòng khác cách viết chuẩn và OCR sai một chữ
    third = [_line(100, (80, "NGÂN HÀNG NÔNG NGHIỆP VÀ PHÁT TRIỂN"), (900, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")),
             _line(150, (150, "NÔNG THÓN VIỆT NAM"), (960, "Độc lập - Tự do - Hạnh phúc")), _line(200, (150, "Chi nhánh Số Một"), (1000, "” DĐ bD")),
             _line(260, (150, "Số: 03/NHNo-TH"), (930, "Thử Nghiệm, ngày 21 tháng 12 năm 2026")), _line(360, (620, "THÔNG BÁO")),
             _line(420, (120, "Nội dung thông báo của văn bản thứ ba."))]
    fourth = [_line(100, (150, "NGÂN HÀNG NÔNG NGHIỆP"), (900, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")),
              _line(150, (130, "VÀ PHÁT TRIỂN NÔNG THÔN"), (960, "Độc lập - Tự do - Hạnh phúc")), _line(200, (120, "VIỆT NAM – CHI NHÁNH SỐ MỘT")),
              _line(250, (150, "PHÒNG GIAO DỊCH SỐ HAI")), _line(310, (150, "Số: 04/QyĐ-NHNo-TH"), (930, "Thử Nghiệm, ngày 22 tháng 12 năm 2026")),
              _line(400, (500, "Kính gửi:")), _line(450, (700, "- Phòng Thứ Nhất;")), _line(500, (700, "- Phòng Thứ Hai.")),
              _line(560, (200, "Điều 1. Phạm vi áp dụng")), _line(620, (200, "1. Đối tượng áp dụng")), _line(680, (200, "2. Các phòng chịu trách nhiệm thực hiện đúng")), _line(710, (120, "quy định này trong toàn chi nhánh.")),
              _line(740, (200, "Điều 2. Các phòng chịu trách nhiệm thực hiện."))]
    page = lambda ls: {"text": "\n".join(" ".join(w[2] for w in l["words"]) for l in ls), "layout": {"width": 1654, "height": 2339, "lines": ls}}  # noqa: E731
    tiep = [{"text": "Đoạn trước bảng.\n" + long, "layout": None}, {"text": sau + "\nĐoạn sau bảng.", "layout": None}]
    return [{"text": text, "layout": {"width": 1654, "height": 2339, "lines": lines}}, page(second), *tiep, page(third), page(fourth)]


# ----------------------------------------------------------------------------
# Rút nội dung và định dạng của tệp Word ra dạng so sánh được
# ----------------------------------------------------------------------------
def _on(rpr, tag: str) -> bool:
    el = rpr.find(qn(tag)) if rpr is not None else None
    return el is not None and el.get(qn("w:val")) not in ("0", "false", "none")


BASE = ["", ""]            # cỡ chữ, phông của kiểu Normal trong tài liệu đang đọc: đoạn chữ không ghi riêng thì theo đó


def _par(p) -> list:
    ppr = p.find(qn("w:pPr"))
    get = lambda tag: ppr.find(qn(tag)) if ppr is not None else None  # noqa: E731
    num = lambda el, a, d=0: int(el.get(qn(a), d)) if el is not None else d  # noqa: E731
    ind, sp, jc, mark = get("w:ind"), get("w:spacing"), get("w:jc"), get("w:rPr")
    mark = mark.find(qn("w:sz")).get(qn("w:val")) if mark is not None and mark.find(qn("w:sz")) is not None else BASE[0]
    runs = []
    for r in p.iter(qn("w:r")):
        rpr = r.find(qn("w:rPr"))
        text = "".join(t.text or "" for t in r.iter(qn("w:t"), qn("w:instrText"))) + ("<br>" if r.find(qn("w:br")) is not None else "")
        size, font = (rpr.find(qn(t)) if rpr is not None else None for t in ("w:sz", "w:rFonts"))
        look = [size.get(qn("w:val")) if size is not None else BASE[0], font.get(qn("w:ascii")) if font is not None else BASE[1], _on(rpr, "w:b"), _on(rpr, "w:i"), _on(rpr, "w:u")]
        if not text and runs:
            continue
        if runs and runs[-1][0] == look:
            runs[-1][1] += text
        else:
            runs.append([look, text])
    align = {"start": "left", "end": "right", None: "left"}.get(jc.get(qn("w:val")) if jc is not None else None, jc.get(qn("w:val")) if jc is not None else None)
    return ["p", align, num(ind, "w:firstLine"), num(ind, "w:left"), num(ind, "w:right"), num(sp, "w:before"), num(sp, "w:after", -1), num(sp, "w:line", -1),
            (sp.get(qn("w:lineRule")) if sp is not None else None) or "auto", get("w:pBdr") is not None, runs, mark if not any(t for _, t in runs) else ""]


def _blocks(parent) -> list:
    out = []
    for el in parent:
        if el.tag == qn("w:p"):
            sect = el.find(qn("w:pPr") + "/" + qn("w:sectPr"))
            if sect is None:
                out.append(_par(el))
            else:
                out.append(["section"])
        elif el.tag == qn("w:tbl"):
            pr = el.find(qn("w:tblPr"))
            jc, ind = pr.find(qn("w:jc")), pr.find(qn("w:tblInd"))
            grid = [int(c.get(qn("w:w"))) for c in el.find(qn("w:tblGrid"))]
            rows = []
            for tr in el.findall(qn("w:tr")):
                trpr = tr.find(qn("w:trPr"))
                rows.append([trpr is not None and trpr.find(qn("w:tblHeader")) is not None, [_blocks(tc) for tc in tr.findall(qn("w:tc"))]])
            out.append(["table", jc is not None and jc.get(qn("w:val")) == "center", int(ind.get(qn("w:w"))) if ind is not None else 0, grid, rows])
    return out


def describe(path: Path) -> list:
    doc = Document(str(path))
    styles = doc.styles.element
    for place in (qn("w:docDefaults") + "/" + qn("w:rPrDefault"), None):
        root = styles.find(place) if place else next(s for s in styles.findall(qn("w:style")) if s.get(qn("w:styleId")) == "Normal")
        for i, (tag, attr) in enumerate((("w:sz", "w:val"), ("w:rFonts", "w:ascii"))):
            el = next(root.iter(qn(tag)), None) if root is not None else None
            if el is not None and el.get(qn(attr)):
                BASE[i] = el.get(qn(attr))
    secs = []
    for s in doc.sections:
        parts = []
        for part in (s.header, s.footer):
            parts.append([_par(p._p) for p in part.paragraphs if p._p.findall(qn("w:r"))] if not part.is_linked_to_previous else [])
        # số trang: chỉ so căn lề, cỡ chữ, phông của trường PAGE
        parts = [[[p[1], next(look[:2] for look, text in p[10] if "PAGE" in text)] for p in ps] for ps in parts]
        secs.append([int(v / 635) for v in (s.page_width, s.page_height, s.top_margin, s.bottom_margin, s.left_margin, s.right_margin, s.gutter or 0)]
                    + [s._sectPr.find(qn("w:pgSz")).get(qn("w:orient")) or "portrait", s.different_first_page_header_footer, parts])
    note = next((st.font.size.pt for st in doc.styles if st.name == "footnote text" and st.font.size), None)
    return ["doc", secs, note, doc.settings.element.find(qn("w:mirrorMargins")) is not None, _blocks(doc.element.body)]


def differences(a, b, where="") -> list[str]:
    """Chỗ khác nhau. Số đo cho lệch 2 twip (làm tròn); độ rộng phụ thuộc cách đo chữ (cột bảng, đường kẻ) cho lệch 60 twip (~1 mm)."""
    if isinstance(a, list) and isinstance(b, list):
        if len(a) != len(b):
            return [f"{where}: {len(a)} / {len(b)} phần tử: {str(a)[:160]} | {str(b)[:160]}"]
        if a and a[0] == b[0] == "p" and all(abs(a[i] - b[i]) <= 60 for i in (3, 4)):       # lề trái, phải của đoạn có thể tính theo bề rộng chữ
            b = b[:3] + a[3:5] + b[5:]
        return [d for i, (x, y) in enumerate(zip(a, b)) for d in differences(x, y, f"{where}.{i}")]
    if type(a) is int and type(b) is int:
        return [] if abs(a - b) <= (60 if abs(a) > 300 or a < 0 else 2) else [f"{where}: {a} / {b}"]
    return [] if a == b else [f"{where}: {a!r} / {b!r}"]


# ----------------------------------------------------------------------------
# Các bộ thông số đem thử
# ----------------------------------------------------------------------------
def variants(field: dict, base) -> list:
    """Các giá trị khác với base cho một thông số."""
    loai = field["loai"]
    if loai == "so":
        return [base + 2 if base + 2 <= field["max"] else base - 2]
    if loai == "bat":
        return [not base]
    if loai == "chon":
        return [c[0] for c in field["chon"] if c[0] != base]
    if loai == "gian":
        return ["Exactly 18pt", "1.5 lines", "Single"]
    if loai == "ds":
        return [["NGAN HANG THU NGHIEM"]]
    return {"phong_chu": ["Arial"], "noi_nhan_dau_dong": ["+"], "tieu_ngu_chu": ["Độc lập – Tự do – Hạnh phúc!"],
            "quoc_hieu_chu": ["CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM"], "noi_nhan_tieu_de_chu": ["Nơi gửi:"], "co_quan_tren_chu": ["NGÂN HÀNG | THỬ NGHIỆM"]}.get(field["ma"], ["Chữ khác"])


def cases() -> list[tuple[str, dict]]:
    """(tên, thông số thô). Tên «ma=giá trị»: chỉ khác quy chuẩn Nghị định 30 ở thông số đó."""
    rng = random.Random(20261219)
    fields, std = kv.schema(), {k["id"]: k for k in kv.info()["goc"]}
    nd30 = std["nd30"]
    out = [(i, dict(k)) for i, k in std.items()]
    for f in fields:
        for v in variants(f, nd30[f["ma"]]):
            out.append((f"{f['ma']}={v}", dict(nd30, id="", **{f["ma"]: v})))
    for i in range(40):
        k = dict(rng.choice(list(std.values())), id="")
        for f in rng.sample(fields, 25):
            if f["loai"] == "so":
                k[f["ma"]] = round(rng.uniform(max(f["min"], 5 if "le_" in f["ma"] else 0), min(f["max"], 30)) * 2) / 2
            else:
                k[f["ma"]] = rng.choice(variants(f, k[f["ma"]]) + [k[f["ma"]]])
        out.append((f"ngẫu nhiên {i + 1}", k))
    old = {"ten": "Kiểu phiên bản cũ", "dau_co": 12, "tieu_de_to_chuc_co": 15, "co_quan_tren_co": 12, "ky_co": 13, "gian_dong": 1.3, "gian_dong_pt": 0, "thut_dau_dong": 12.7,
           "so_trang": "cuoi_phai", "so_trang_trang_dau": True, "dong_trong_chu_ky": 3, "ngan_cach_co_quan": "***", "ngan_cach_trich_yeu": "---------------"}
    out += [("phiên bản cũ", old), ("giá trị hỏng", {"goc": "khong_co", "le_trai": "3,5", "co_chu": "x", "gian_dong": "1,25", "ke_quoc_hieu": "la", "cach_sau": 9999, "co_tieu_ngu": "co"})]
    return out


def main() -> int:
    errors: list[str] = []

    def check(ok: bool, name: str, detail: str = ""):
        print(f"  [{'OK' if ok else 'LOI'}] {name}" + (f": {detail}" if detail and not ok else ""), flush=True)
        if not ok:
            errors.append(name)

    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    print("Kiểm tra đồng bộ ba bản")
    if "--khong-dung" not in sys.argv:
        targets = [ROOT / "dotnet" / "OcrApp" / "OcrApp.csproj"] + ([ADDIN / "HnaVB.sln"] if ADDIN.is_dir() else [])
        for t in targets:
            r = subprocess.run(["dotnet", "build", str(t), "-c", "Release", "-v", "q", "-nologo"], capture_output=True, text=True, encoding="utf-8", errors="replace")
            check(r.returncode == 0, f"biên dịch {t.name}", r.stdout[-1500:])
            if r.returncode:
                return 1
    if not EXE.is_file():
        check(False, "chưa có bản .NET để so", str(EXE))
        return 1
    tmp = Path(tempfile.mkdtemp(prefix="dongbo_"))
    try:
        pages, todo = sample_pages(), cases()
        inputs = [nd30_docx.PageInput(p["text"], p["layout"]) for p in pages]
        shutil.copytree(ROOT / "kieu_van_ban", tmp / "kieu_van_ban", ignore=shutil.ignore_patterns("kieu_tu_tao*"))
        jobs = [{"trang": pages, "kieu": k, "ra": str(tmp / f"cs_{i}.docx"), **({} if i % 12 else {"phang": str(tmp / f"phang_{i}.docx")})} for i, (_, k) in enumerate(todo)]
        (tmp / "viec.jsonl").write_text("\n".join(json.dumps(j, ensure_ascii=False) for j in jobs), encoding="utf-8")
        r = subprocess.run([str(EXE), "--dung-word", str(tmp / "viec.jsonl")], capture_output=True, text=True, encoding="utf-8", errors="replace",
                           env=dict(os.environ, KIEU_VAN_BAN_DIR=str(tmp / "kieu_van_ban")))
        check(r.returncode == 0, "bản .NET dựng được mọi trường hợp", (r.stderr or r.stdout)[-1200:])
        if r.returncode:
            return 1

        # 1, 3: Python và C# cho cùng thông số, cùng tệp Word
        bad_kind, bad_word, seen, clean = [], [], {}, []
        for i, (name, raw) in enumerate(todo):
            kind = kv.sanitize(raw)
            clean.append(kind)
            cs = json.loads((tmp / f"cs_{i}.docx.json").read_text(encoding="utf-8"))
            diff = [f"{m}: {v!r} / {cs['kieu'].get(m)!r}" for m, v in kind.items() if cs["kieu"].get(m) != v]
            bad_kind += [f"{name}: {d}" for d in diff]
            nd30_docx.build_docx_nd30(inputs, tmp / "py.docx", kind)
            a, b = describe(tmp / "py.docx"), describe(tmp / f"cs_{i}.docx")
            seen[name] = a
            d = differences(a, b)
            if not i % 12:                                                          # bảng con chung lưới (để xuất Excel)
                nd30_docx.build_docx_nd30(inputs, tmp / "py.docx", kind, nested=False)
                d += differences(describe(tmp / "py.docx"), describe(tmp / f"phang_{i}.docx"))
            if d:
                bad_word.append(f"{name} {d[0]}")
        check(not bad_kind, f"Python và .NET đọc thông số như nhau ({len(todo)} bộ)", " ; ".join(bad_kind[:5]))
        check(not bad_word, f"Python và .NET dựng Word như nhau ({len(todo)} tệp)", f"{len(bad_word)} tệp lệch, vd " + " ; ".join(bad_word[:4]))

        # 2: thông số nào cũng có tác dụng
        idle = [n for n in seen if "=" in n and n.split("=")[0] not in NOTE and seen[n] == seen["nd30"]]
        check(not idle, f"cả {len(kv.schema())} thông số đều có tác dụng trong tệp Word", ", ".join(idle))

        # Excel: từ cùng một file Word, hai bản ghi ra XML giống hệt nhau, không thiếu chữ
        xdir = tmp / "excel"
        xdir.mkdir()
        words = [xdir / f"kieu_{i}.docx" for i in range(0, len(todo), 12)]           # văn bản mẫu: bản .NET dựng và bản Python dựng
        for w in words:
            shutil.copy2(tmp / f"phang_{w.stem[5:]}.docx", w)
        for kind in kv.info()["kieu"]:
            words.append(xdir / f"quy_chuan_{kind['id']}.docx")
            nd30_docx.build_docx_nd30(inputs, words[-1], kind["id"], nested=False)
        for i, texts in enumerate(excel_samples()):
            words += [xdir / f"bang_{i}.docx", xdir / f"thuong_{i}.docx"]
            nd30_docx.build_docx_nd30([nd30_docx.PageInput(t) for t in texts], words[-2], "tu_dong")
            docx_export.build_docx(texts, words[-1])
        pairs = [str(p) for w in words for p in (w, w.with_suffix(".cs.xlsx"))]
        r = subprocess.run([str(EXE), "--dung-excel", *pairs], capture_output=True, text=True, encoding="utf-8", errors="replace")
        check(r.returncode == 0, "bản .NET xuất Excel được mọi mẫu", (r.stderr or r.stdout)[-600:])
        bad, lost = [], []
        for w in words if r.returncode == 0 else []:
            xlsx_export.build_xlsx(w, w.with_suffix(".py.xlsx"))
            a, b = ({n: z.read(n) for n in z.namelist() if n.startswith("xl/") and not n.endswith(".rels")} for z in (zipfile.ZipFile(w.with_suffix(f".{x}.xlsx")) for x in ("py", "cs")))
            bad += [f"{w.stem}: {n}" for n in sorted(set(a) | set(b)) if a.get(n) != b.get(n)]
            lost += [f"{w.stem}: {d}" for d in missing_text(w, a["xl/worksheets/sheet1.xml"])]
        check(not bad, f"Python và .NET xuất Excel giống hệt nhau ({len(words)} tệp)", " ; ".join(bad[:4]))
        check(not lost, "Excel đủ chữ của file Word, ô gộp không chồng nhau", " ; ".join(lost[:4]))

        # Bảng lồng nhau trên ảnh mẫu (bản .NET: build_dotnet.py đọc cùng ảnh bằng dòng lệnh)
        found = bang_bieu.detect(Image.open(ROOT / "samples" / "mau_bang_long.png"), 200)
        rows = [docx_export._split_row(x) for t in found for x in bang_bieu.markdown(t, {}) if not docx_export._is_table_sep(x)]
        check(len(found) == 1 and docx_export.nest_regions(rows) == [(2, 2, 8, 5)], "nhận ra bảng con trong ô của ảnh mẫu", str(rows))

        # 3: hợp chuẩn – JavaScript và C#
        node = shutil.which("node")
        if node:
            (tmp / "kieu.json").write_text(json.dumps({"info": kv.info(), "kieu": clean}, ensure_ascii=False), encoding="utf-8")
            code = ("const K=require(process.argv[1]),d=JSON.parse(require('fs').readFileSync(process.argv[2],'utf8'));"
                    "console.log(JSON.stringify(d.kieu.map(k=>K.kiemChuan(d.info,k).sua)))")
            r = subprocess.run([node, "-e", code, str(ROOT / "static" / "kieu.js"), str(tmp / "kieu.json")], capture_output=True, text=True, encoding="utf-8")
            js = json.loads(r.stdout) if r.returncode == 0 else []
            bad = [f"{todo[i][0]}: {j} / {c}" for i, j in enumerate(js) if j != (c := json.loads((tmp / f"cs_{i}.docx.json").read_text(encoding="utf-8"))["sua"])]
            check(bool(js) and not bad, "giao diện web và .NET kiểm hợp chuẩn như nhau", r.stderr[-400:] or " ; ".join(bad[:3]))
            n_std = len(kv.info()["goc"])
            check(all(not j for j in js[:n_std]) and len(js) > n_std, f"{n_std} quy chuẩn có sẵn đều hợp chuẩn", str(js[:n_std]))
        else:
            print("  [--] không có Node.js: bỏ qua so phần JavaScript")

        # 4: add-in
        if ADDIN.is_dir():
            (tmp / "addin.json").write_text(json.dumps(clean, ensure_ascii=False), encoding="utf-8")
            r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ROOT / "addin" / "kiem_tra_tinh_toan.ps1"), "-Dll", str(ADDIN_DLL)],
                               capture_output=True, text=True, encoding="utf-8", errors="replace")
            check(r.returncode == 0, "add-in tính toán đúng", (r.stdout + r.stderr)[-900:])
            r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ROOT / "addin" / "kiem_tra_addin.ps1"), "-Dll", str(ADDIN_DLL),
                                "-KieuJson", str(tmp / "addin.json"), "-Ra", str(tmp / "addin_ra.json")],
                               capture_output=True, text=True, encoding="utf-8", errors="replace", env={k: v for k, v in os.environ.items() if k != "KIEU_VAN_BAN_DIR"})
            res = json.loads((tmp / "addin_ra.json").read_text(encoding="utf-8-sig")) if (tmp / "addin_ra.json").is_file() else {}
            sys.path.insert(1, str(ROOT / "addin" / "kiem_tra_tron"))
            import kiem_tra_tron
            kiem_tra_tron.kiem_tra(check)
            now = (ROOT / "kieu_van_ban" / "kieu_co_san.json").read_text(encoding="utf-8")
            check(res.get("dinh_nghia", "").replace("\r\n", "\n") == now, "add-in nhúng đúng định nghĩa hiện tại", (r.stderr or r.stdout)[-800:])
            back = res.get("kieu", [])
            lost = [f"{todo[i][0]}: {m} {v!r} / {b.get(m)!r}" for i, (k, b) in enumerate(zip(clean, back)) for m, v in k.items() if m not in ("id", "co_san") and b.get(m) != v]
            check(len(back) == len(clean) and not lost, f"add-in giữ nguyên cả {len(kv.schema())} thông số", " ; ".join(lost[:4]) or (r.stderr or r.stdout)[-500:])

            # 5: cấu hình chuyển từ add-in cũ để trống tên cơ quan cấp trên (tên Agribank không ngắt hai dòng), từ khoá nhận biết
            # (tự nhận diện hỏng) và ghi gốc nd30 cho Agribank: cả hai bản lấy lại giá trị của quy chuẩn có sẵn, giữ nguyên chỉnh
            # sửa khác của người dùng
            hong = tmp / "hong"
            hong.mkdir()
            shutil.copy2(ROOT / "kieu_van_ban" / "kieu_co_san.json", hong)
            std = next(k for k in kv.info()["goc"] if k["id"] == "agribank")
            env = dict(os.environ, KIEU_VAN_BAN_DIR=str(hong))
            PY = "import kieu_van_ban as k; g = k.get('agribank'); print('|'.join([g['co_quan_tren_chu'], str(float(g['le_trai'])), g['goc'], ','.join(g['nhan_biet'])]))"
            PS = ("[Console]::OutputEncoding = [Text.Encoding]::UTF8; $g = [Reflection.Assembly]::LoadFrom('%s').GetType('OcrTiengViet.KieuStore')::Get('agribank').Values; "
                  "$g['co_quan_tren_chu'] + '|' + ([double]$g['le_trai']).ToString('0.0', [Globalization.CultureInfo]::InvariantCulture) + '|' + $g['goc'] + '|' + ($g['nhan_biet'] -join ',')" % ADDIN_DLL)

            def doc(lenh):
                r = subprocess.run(lenh, cwd=ROOT, env=env, capture_output=True, text=True, encoding="utf-8", errors="replace")
                return r.stdout.strip() or (r.stderr or "")[-300:]

            def hai_ban():
                return doc([sys.executable, "-X", "utf8", "-c", PY]), doc(["powershell", "-NoProfile", "-Command", PS])

            cu = {"phien_ban": 3, "du_phong": "agribank", "da_nhap": ["agribank"], "kieu": [dict(std, co_quan_tren_chu="", le_trai=33, goc="nd30", nhan_biet=[])]}
            (hong / "kieu_tu_tao.json").write_text(json.dumps(cu, ensure_ascii=False), encoding="utf-8")
            py, cs = hai_ban()
            want = "|".join([std["co_quan_tren_chu"], "33.0", "agribank", ",".join(std["nhan_biet"])])
            check(py == want and cs == want, "cấu hình cũ thiếu tên cơ quan cấp trên, từ khoá nhận biết, sai gốc được lấy lại (Python và .NET)", f"{py!r} / {cs!r}")

            # 6: chỉ sửa chữa một lần – người dùng để trống tên cơ quan cấp trên rồi lưu thì lần đọc sau vẫn trống
            doc([sys.executable, "-X", "utf8", "-c", "import kieu_van_ban as k; k.edit({'luu': [dict(k.get('agribank'), co_quan_tren_chu='')]})"])
            py, cs = hai_ban()
            want = "|".join(["", "33.0", "agribank", ",".join(std["nhan_biet"])])
            check(py == want and cs == want, "người dùng để trống tên cơ quan cấp trên thì giữ trống (Python và .NET)", f"{py!r} / {cs!r}")

            # 7: tệp của người dùng hỏng (ghi dở) hay rỗng: cả hai bản dùng quy chuẩn có sẵn, tệp hỏng được đổi tên để giữ lại
            want = "|".join([std["co_quan_tren_chu"], "%.1f" % std["le_trai"], "agribank", ",".join(std["nhan_biet"])])
            got = []
            for text in ('{"kieu": [', ""):
                for lenh in ([sys.executable, "-X", "utf8", "-c", PY], ["powershell", "-NoProfile", "-Command", PS]):
                    (hong / "kieu_tu_tao.json").write_text(text, encoding="utf-8")
                    got.append(doc(lenh))
            giu = len(list(hong.glob("kieu_tu_tao.json.hong-*")))
            check(all(g == want for g in got) and giu >= 1, "tệp quy chuẩn của người dùng hỏng hoặc rỗng: dùng quy chuẩn có sẵn, giữ lại tệp hỏng (Python và .NET)", f"{got!r} giữ {giu}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print("KẾT QUẢ: " + ("ba bản khớp nhau." if not errors else f"{len(errors)} mục LỆCH – sửa cho khớp trước khi đóng gói."))
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
