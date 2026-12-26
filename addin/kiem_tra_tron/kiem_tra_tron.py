"""Kiểm thử trộn văn bản của add-in: HnaVB.Core.dll (HnaVB.Core.Merge/TronVanBan.cs) và bản đối chiếu tron_van_ban.py cho cùng kết quả,
đúng giá trị mong đợi. kiem_tra_dong_bo.py gọi kiem_tra().

    .venv\\Scripts\\python.exe addin\\kiem_tra_tron\\kiem_tra_tron.py          chạy riêng phần này (dùng DLL đã biên dịch)
    .venv\\Scripts\\python.exe addin\\kiem_tra_tron\\kiem_tra_tron.py --mau    dựng lại hai tệp mẫu trong addin/mau_tron
Mọi tên người, số hợp đồng ở đây đều hư cấu."""
from __future__ import annotations

import io
import json
import random
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt
from lxml import etree

import tron_van_ban as tron

ROOT = Path(__file__).resolve().parent
DLL = ROOT.parent / "src" / "HnaVB.Addin" / "bin" / "Release" / "net48" / "HnaVB.Core.dll"
MAU, DU_LIEU = ROOT.parent / "mau_tron" / "mau_tron_dieu_chinh_lai_suat.docx", ROOT.parent / "mau_tron" / "mau_tron_danh_sach.xlsx"
HOM_NAY = "2026-12-05"
DANG = ["General", "#,##0", "0.00", "dd/mm/yyyy", "0.0%", '#,##0" đồng"', "dd/mm/yyyy hh:mm", "#,##0;(#,##0)", "0000", "mm/yyyy", '_-* #,##0.00\\ "₫"_-', "h:mm", '0.0"%/năm"', "[Red]-0.###", "@"]


def xlsx(trang: dict[str, list]) -> bytes:
    """{tên trang: các hàng}; ô = None, chuỗi, số, (số, mã định dạng), hoặc {"xml": …} ghi thẳng."""
    chuoi: list[str] = []
    f = io.BytesIO()
    cot = lambda i: (chr(64 + i // 26) if i >= 26 else "") + chr(65 + i % 26)  # noqa: E731
    with zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as z:
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        dau = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        for k, hang in enumerate(trang.values(), 1):
            rows = []
            for r, h in enumerate(hang, 1):
                o = []
                for c, v in enumerate(h):
                    ref = f"{cot(c)}{r}"
                    if v is None:
                        continue
                    if isinstance(v, dict):
                        o.append(v["xml"].replace("REF", ref))
                    elif isinstance(v, str):
                        chuoi.append(v)
                        o.append(f'<c r="{ref}" t="s"><v>{len(chuoi) - 1}</v></c>')
                    else:
                        so, dang = v if isinstance(v, tuple) else (v, "General")
                        o.append(f'<c r="{ref}" s="{DANG.index(dang)}"><v>{so!r}</v></c>')
                rows.append(f'<row r="{r}">{"".join(o)}</row>')
            rong = max((len(h) for h in hang), default=1)
            z.writestr(f"xl/worksheets/sheet{k}.xml", dau + f'<worksheet {ns}><cols><col min="1" max="{rong}" width="18" customWidth="1"/></cols><sheetData>{"".join(rows)}</sheetData></worksheet>')
        z.writestr("xl/sharedStrings.xml", dau + f'<sst {ns}>' + "".join(f'<si><t xml:space="preserve">{escape(s)}</t></si>' for s in chuoi) + "</sst>")
        z.writestr("xl/styles.xml", dau + f'<styleSheet {ns}><numFmts count="{len(DANG)}">' + "".join(f'<numFmt numFmtId="{164 + i}" formatCode="{escape(d, {chr(34): "&quot;"})}"/>' for i, d in enumerate(DANG))
                   + '</numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
                   '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="%d">' % len(DANG)
                   + "".join(f'<xf numFmtId="{164 + i if i else 0}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' for i in range(len(DANG))) + "</cellXfs></styleSheet>")
        z.writestr("xl/workbook.xml", dau + f'<workbook {ns} xmlns:r="{rn}"><sheets>' + "".join(f'<sheet name="{escape(n)}" sheetId="{i}" r:id="rId{i}"/>' for i, n in enumerate(trang, 1)) + "</sheets></workbook>")
        n = len(trang)
        z.writestr("xl/_rels/workbook.xml.rels", dau + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(f'<Relationship Id="rId{i}" Type="{rn}/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, n + 1))
                   + f'<Relationship Id="rId{n + 1}" Type="{rn}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId{n + 2}" Type="{rn}/styles" Target="styles.xml"/></Relationships>')
        z.writestr("_rels/.rels", dau + f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rn}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        ct = "application/vnd.openxmlformats-officedocument.spreadsheetml."
        z.writestr("[Content_Types].xml", dau + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   f'<Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{ct}sheet.main+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="{ct}sharedStrings+xml"/>'
                   f'<Override PartName="/xl/styles.xml" ContentType="{ct}styles+xml"/>' + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="{ct}worksheet+xml"/>' for i in range(1, n + 1)) + "</Types>")
    return f.getvalue()


# ----------------------------------------------------------------------------------------------- mẫu «điều chỉnh lãi suất»
COT = ["STT", "Mã khách hàng", "Danh xưng", "Tên khách hàng", "Địa chỉ", "Số HĐTD", "Ngày HĐTD", "Số giải ngân", "Ngày giải ngân", "Dư nợ", "Lãi suất hiện tại", "Lãi suất điều chỉnh", "Ngày áp dụng"]


def du_lieu_mau() -> dict[str, list]:
    d, t = "dd/mm/yyyy", "#,##0"
    dong = [
        (1000001, "Ông", "Nguyễn Văn Mẫu", "Số 1, đường Thử Nghiệm", "9999-LAV-202600001", 46037, [("9999-LDS-202600011", 46038, 150000000, 10, 9.5), ("9999-LDS-202600025", 46081, 85500000, 10.2, 9.5), ("9999-LDS-202600103", 46160, 42000000, 9.8, 9.3)]),
        (1000001, "Ông", "Nguyễn Văn Mẫu", "Số 1, đường Thử Nghiệm", "9999-LAV-202600077", 46082, [("9999-LDS-202600080", 46084, 300000000, 8.5, 8)]),
        (1000002, "Bà", "Trần Thị Ví Dụ", "Thôn Hai, xã Thử Nghiệm", "9999-LAV-202600002", 46054, [("9999-LDS-202600031", 46055, 1250000000, 7.75, 7.5), ("9999-LDS-202600032", 46069, 760000000, 7.75, 7.5)]),
        (1000003, "Công ty", "TNHH Minh Họa", "Lô 3, cụm công nghiệp Thử Nghiệm", "9999-LAV-202600003", 46096, [(f"9999-LDS-2026002{i:02d}", 46100 + 9 * i, 50000000 + 12500000 * i, 9 + i / 10, 8.8) for i in range(12)]),
    ]
    hang, n = [COT], 0
    for ma, xung, ten, dia_chi, hd, ngay, lds in dong:
        for so, ngay_gn, du_no, cu, moi in lds:
            n += 1
            hang.append([n, ma, xung, ten, dia_chi, hd, (ngay, d), so, (ngay_gn, d), (du_no, t), cu, moi, (46371, d)])
    return {"Danh sách": hang}


def _bang(doc, hang: list[list[str]], rong: list[float], dam: int = 1):
    t = doc.add_table(rows=len(hang), cols=len(hang[0]), style="Table Grid")
    t.autofit = False
    for i, h in enumerate(hang):
        for j, s in enumerate(h):
            c = t.cell(i, j)
            c.width = Cm(rong[j])
            c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            c.paragraphs[0].paragraph_format.space_after = Pt(0)
            c.paragraphs[0].add_run(s).bold = i < dam or s.startswith(("Cộng", "[TỔNG", "[SỐ"))
    pr = t.rows[0]._tr.get_or_add_trPr()
    pr.append(OxmlElement("w:tblHeader"))
    return t


def mau_word() -> bytes:
    """Thông báo điều chỉnh lãi suất và giấy xác nhận kèm theo: hai bảng cùng lặp theo số giải ngân."""
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Times New Roman", Pt(13)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    s = doc.sections[0]
    s.page_width, s.page_height, s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Cm(21), Cm(29.7), Cm(3), Cm(1.5), Cm(2), Cm(2)

    def dau():
        t = doc.add_table(rows=2, cols=2)
        for i, (a, b) in enumerate((("NGÂN HÀNG THỬ NGHIỆM\nCHI NHÁNH SỐ MỘT", "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc"), ("", "Thử Nghiệm, ngày [HÔM NAY:ngày] tháng [HÔM NAY:tháng] năm [HÔM NAY:năm]"))):
            for c, x in zip(t.rows[i].cells, (a, b)):
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = c.paragraphs[0].add_run(x)
                r.bold, r.italic, r.font.size = i == 0, i == 1, Pt(12)

    def doan(x, giua=False, dam=False):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if giua else WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(6)
        if not giua:
            p.paragraph_format.first_line_indent = Cm(1)
        p.add_run(x).bold = dam
        return p
    bang = [["STT", "Số giải ngân", "Dư nợ (đồng)", "Lãi suất hiện tại", "Lãi suất điều chỉnh", "Áp dụng từ"], ["[STT]", "[Số giải ngân]", "[Dư nợ]", "[Lãi suất hiện tại]%/năm", "[Lãi suất điều chỉnh]%/năm", "[Ngày áp dụng]"],
            ["", "Cộng", "[TỔNG: Dư nợ]", "", "", ""]]
    rong = [1.2, 4.6, 3.2, 2.6, 2.6, 2.6]
    dau()
    doan("THÔNG BÁO\nĐIỀU CHỈNH LÃI SUẤT CHO VAY", True, True)
    doan("Kính gửi: [Danh xưng] [Tên khách hàng]", True)
    doan("Căn cứ Hợp đồng tín dụng số [Số HĐTD] ký ngày [Ngày HĐTD] giữa Ngân hàng Thử Nghiệm và khách hàng [Tên khách hàng], Ngân hàng thông báo điều chỉnh lãi suất cho vay đối với [SỐ DÒNG] khoản giải ngân như sau:")
    _bang(doc, bang, rong)
    doan("Tổng dư nợ bằng chữ: [TỔNG: Dư nợ:chữ].")
    doan("Trường hợp sau 05 ngày khách hàng không có ý kiến, được xem như đã đồng ý với mức lãi suất điều chỉnh.")
    doc.add_page_break()
    dau()
    doan("GIẤY XÁC NHẬN\nĐIỀU CHỈNH LÃI SUẤT", True, True)
    doan("Tên khách hàng: [Tên khách hàng:hoa]")
    doan("Địa chỉ: [Địa chỉ]")
    doan("Khách hàng xác nhận đã nhận thông báo điều chỉnh lãi suất của hợp đồng tín dụng số [Số HĐTD]:")
    _bang(doc, [[h[0], h[1], h[3], h[4], h[5]] for h in bang[:2]], [1.2, 5.2, 3.6, 3.6, 3.2])
    f = io.BytesIO()
    doc.save(f)
    return f.getvalue()


def mau_kho() -> bytes:
    """Các chỗ khó: trường bị Word cắt thành nhiều đoạn chữ, MERGEFIELD, hộp chữ, đầu trang, khối lặp lồng nhau, danh sách đánh số, hai hàng một dòng dữ liệu."""
    doc = Document()
    p = doc.add_paragraph("Khách: ")
    for i, x in enumerate(["[Tên", " khách", " hàng]", " / «MaKH» / <<ghi_chu>> [Không có] [1]"]):
        p.add_run(x).bold = i == 1
    w = nsdecls("w")
    p = doc.add_paragraph("Trường trộn thư: ")
    p._p.append(parse_xml(f'<w:fldSimple {w} w:instr=" MERGEFIELD &quot;Số HĐTD&quot; "><w:r><w:rPr><w:b/></w:rPr><w:t>«Số_HĐTD»</w:t></w:r></w:fldSimple>'))
    for x in ('<w:fldChar w:fldCharType="begin"/>', '<w:instrText xml:space="preserve"> MERGEFIELD Dư_nợ \\* MERGEFORMAT </w:instrText>', '<w:fldChar w:fldCharType="separate"/>', "<w:rPr><w:i/></w:rPr><w:t>«Dư_nợ»</w:t>", '<w:fldChar w:fldCharType="end"/>'):
        p._p.append(parse_xml(f"<w:r {w}>{x}</w:r>"))
    p = doc.add_paragraph("Trang ")
    for x in ('<w:fldChar w:fldCharType="begin"/>', '<w:instrText xml:space="preserve"> PAGE </w:instrText>', '<w:fldChar w:fldCharType="separate"/>', "<w:t>1</w:t>", '<w:fldChar w:fldCharType="end"/>'):
        p._p.append(parse_xml(f"<w:r {w}>{x}</w:r>"))
    p.add_run()._r.append(parse_xml(f'<w:pict {w} xmlns:v="urn:schemas-microsoft-com:vml"><v:rect style="width:200pt;height:40pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>Hộp [Số HĐTD]</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect></w:pict>'))
    for i in range(2):
        q = doc.add_paragraph(f"Mục {i + 1} của [STT]", style="List Number")
        q._p.get_or_add_pPr().insert(1, parse_xml(f'<w:numPr {w}><w:ilvl w:val="0"/><w:numId w:val="{doc.styles["List Number"].element.pPr.numPr.numId.val}"/></w:numPr>'))
    q._p.insert(1, parse_xml(f'<w:bookmarkStart {w} w:id="5" w:name="cho_nay"/>'))
    q._p.append(parse_xml(f'<w:bookmarkEnd {w} w:id="5"/>'))
    doc.add_paragraph("[LẶP: Số HĐTD]")
    doc.add_paragraph("[STT]. Hợp đồng [Số HĐTD] ngày [Ngày HĐTD:ngày]/[Ngày HĐTD:tháng], dư nợ [TỔNG:Dư nợ:chữ]")
    t = _bang(doc, [["Số giải ngân", "Dư nợ"], ["[STT]) [Số giải ngân]", "[Dư nợ:so]"], ["Lãi [Lãi suất hiện tại]", "[Ghi chú]"], ["Cộng [SỐ DÒNG]", "[TỔNG: Dư nợ]"]], [6, 4])
    t.rows[1]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    doc.add_paragraph("[lap]")
    doc.add_paragraph("- [Số giải ngân]: [Ngày giải ngân]")
    doc.add_paragraph("[HẾT LẶP]")
    doc.add_paragraph("[HET LAP]")
    o = doc.add_table(rows=1, cols=2, style="Table Grid").rows[0].cells
    o[0].paragraphs[0].text = "[LẶP]"
    for x in ("+ [Số giải ngân]", "[HẾT LẶP]"):
        o[0].add_paragraph(x)
    o[1].paragraphs[0].text = "[Dư nợ]"
    s = doc.sections[0]
    s.header.paragraphs[0].text = "Hồ sơ [Mã khách hàng]"
    s.footer.paragraphs[0].text = "Chân trang chung"
    f = io.BytesIO()
    doc.save(f)
    return f.getvalue()


def du_lieu_kho(seed: int) -> bytes:
    rnd = random.Random(seed)
    hang = [[None, "bỏ hàng này"], COT + ["Ghi chú", None, "Ghi chú", "Lạ \n tên"]]
    chu = ["", None, "dòng 1\ndòng 2", "a & <b> \"c\"", "1.234.567", "10,5", "x_x000D_y", "31/12/2026", "đồng", "  khoảng  trắng "]
    so = [0, 1, -1, 0.1 + 0.2, 1234567.891, 46037, 46037.75, 0.125, -2500.5, 1e15, 123456789012345, 1e-7, 2.5, 0.005, 999.995, 1e20]
    for i in range(30):
        h = [i, f"KH{rnd.randint(1, 5)}", "Ông", "Tên " + rnd.choice("ABC"), rnd.choice(chu), rnd.choice(["HĐ/1", "HĐ/2", "HĐ:3", "", "hđ/1"]), (46000 + i, "dd/mm/yyyy"), f"LDS{i}"]
        h += [(rnd.choice(so), rnd.choice(DANG)) for _ in range(5)] + [rnd.choice(chu), rnd.choice(chu), rnd.choice(chu), rnd.choice(so)]
        hang.append(h)
    hang.insert(9, [])
    hang[5][13] = {"xml": '<c r="REF" t="e"><v>#N/A</v></c>'}
    hang[6][13] = {"xml": '<c r="REF" t="b"><v>1</v></c>'}
    hang[7][13] = {"xml": '<c r="REF" t="inlineStr"><is><r><t>gõ </t></r><r><t>thẳng</t></r></is></c>'}
    return xlsx({"Trống": [], "Khác": [["a", "b"], [1, 2]], "Dữ liệu": hang})


# ----------------------------------------------------------------------------------------------- so sánh
def _cay(data: bytes):
    def di(e):
        return [e.tag, sorted(e.attrib.items()), e.text or "", [[di(c), c.tail or ""] for c in e if isinstance(c.tag, str)]]
    return di(etree.fromstring(data))


def khac_nhau(a: bytes, b: bytes) -> str:
    """Chỗ khác nhau đầu tiên giữa hai gói .docx, "" nếu như nhau."""
    x, y = zipfile.ZipFile(io.BytesIO(a)), zipfile.ZipFile(io.BytesIO(b))
    if sorted(x.namelist()) != sorted(y.namelist()):
        return f"các phần: {sorted(set(x.namelist()) ^ set(y.namelist()))}"
    for n in x.namelist():
        u, v = x.read(n), y.read(n)
        if u == v:
            continue
        if not n.endswith((".xml", ".rels")):
            return n
        u, v = json.dumps(_cay(u), ensure_ascii=False), json.dumps(_cay(v), ensure_ascii=False)
        if u != v:
            i = next((i for i, (p, q) in enumerate(zip(u, v)) if p != q), min(len(u), len(v)))
            return f"{n}: …{u[max(0, i - 60):i + 80]} | …{v[max(0, i - 60):i + 80]}"
    return ""


def bang_chu_cua(docx: bytes, i: int) -> list[list[str]]:
    return [[c.text for c in r.cells] for r in Document(io.BytesIO(docx)).tables[i].rows]


def kiem_tra(check) -> None:
    """check(đúng?, tên mục, chi tiết khi sai)"""
    mau, dl = mau_word(), xlsx(du_lieu_mau())
    t = tron.Tron(mau, dl, "a.xlsx")
    x = t.xem({"hom_nay": HOM_NAY})
    ra = dict(t.tung_tep({"hom_nay": HOM_NAY}))
    b1, b2 = bang_chu_cua(ra["9999-LAV-202600001"], 1), bang_chu_cua(ra["9999-LAV-202600001"], 3)
    chu = "\n".join(p.text for p in Document(io.BytesIO(ra["9999-LAV-202600001"])).paragraphs)
    ok = (len(ra) == 4 and x["gom_theo"] == "Số HĐTD" and not x["canh_bao"] and [h["ma"] for h in x["hang"] if h["lap"]] == ["2.2", "4.2"]
          and b1[1] == ["1", "9999-LDS-202600011", "150.000.000", "10%/năm", "9,5%/năm", "15/12/2026"] and b1[-1][:3] == ["", "Cộng", "277.500.000"] and len(b1) == 5
          and [r[0] for r in b2] == ["STT", "1", "2", "3"] and b2[2][2] == "10,2%/năm" and "ký ngày 15/01/2026" in chu and "đối với 3 khoản" in chu
          and "Hai trăm bảy mươi bảy triệu, năm trăm nghìn đồng" in chu and "NGUYỄN VĂN MẪU" in chu and "[" not in chu
          and "ngày 05 tháng 12 năm 2026" in bang_chu_cua(ra["9999-LAV-202600001"], 0)[1][1] and len(bang_chu_cua(ra["9999-LAV-202600003"], 1)) == 14)
    check(ok, "trộn mẫu điều chỉnh lãi suất: mỗi hợp đồng một văn bản, hai bảng đủ các số giải ngân", f"{x['canh_bao']} {b1} {b2} {chu[:300]}")
    gop = Document(io.BytesIO(t.mot_tep({"hom_nay": HOM_NAY})))
    check(len(gop.sections) == 4 and len(gop.tables) == 16, "gộp mọi văn bản vào một tệp", f"{len(gop.sections)} phần, {len(gop.tables)} bảng")
    # mẫu chưa có hàng lặp: phải báo, không lặng lẽ mất dòng
    d = Document(io.BytesIO(mau))
    for i in (1, 3):
        for r in list(d.tables[i].rows)[1:]:
            r._tr.getparent().remove(r._tr)
    f = io.BytesIO()
    d.save(f)
    cb = tron.Tron(f.getvalue(), dl, "a.xlsx").xem({})["canh_bao"]
    check(any("chưa có hàng lặp" in c for c in cb), "mẫu thiếu hàng lặp thì cảnh báo", str(cb))

    # ô Excel trống ở chỗ mẫu cần: kể đúng cột, đúng bộ
    d2 = du_lieu_mau()
    h = d2["Danh sách"]
    h[2][9] = h[4][4] = h[6][4] = None           # dư nợ dòng 2 của bộ 1 (hàng lặp); địa chỉ của bộ 2; địa chỉ dòng 2 của bộ 3 (chỉ ghi dòng đầu nên không tính)
    tr = tron.Tron(mau, xlsx(d2), "a.xlsx").xem({})["trong"]
    check(not x["trong"] and tr == [{"cot": "Địa chỉ", "bo": ["9999-LAV-202600077"]}, {"cot": "Dư nợ", "bo": ["9999-LAV-202600001"]}], "ô Excel trống ở chỗ mẫu cần thì cảnh báo", str(tr))

    # mỗi bảng một điều kiện
    def loc(dk: list[tuple[str, str]], giua: bool = True) -> bytes:
        d = Document()
        d.add_paragraph("HĐ [Số HĐTD], văn bản số [STT]")
        for ten, k in dk:
            d.add_paragraph(f"[LỌC: {k}]")
            if ten:
                d.add_paragraph(ten + " [STT]: [SỐ DÒNG] khoản")
            _bang(d, [["STT", "Số giải ngân", "Dư nợ"], ["[STT]", "[Số giải ngân]", "[Dư nợ]"], ["", "Cộng", "[TỔNG: Dư nợ]"]], [2, 6, 4])
            d.add_paragraph("[HẾT LỌC]")
            if giua:
                d.add_paragraph("")
        d.add_paragraph("Tổng cộng [TỔNG: Dư nợ]")
        f = io.BytesIO()
        d.save(f)
        return f.getvalue()
    t = tron.Tron(loc([("Lớn", "Dư nợ >= 100.000.000"), ("Nhỏ", "Dư nợ < 80.000.000")]), dl, "a.xlsx")
    ra = dict(t.tung_tep({}))
    a, b = Document(io.BytesIO(ra["9999-LAV-202600001"])), Document(io.BytesIO(ra["9999-LAV-202600077"]))
    cb = t.xem({})["canh_bao"]
    ok = ([[c.text for c in r.cells] for r in a.tables[0].rows][1:] == [["1", "9999-LDS-202600011", "150.000.000"], ["", "Cộng", "150.000.000"]]
          and [[c.text for c in r.cells] for r in a.tables[1].rows][1:] == [["1", "9999-LDS-202600103", "42.000.000"], ["", "Cộng", "42.000.000"]]
          and a.paragraphs[-1].text == "Tổng cộng 277.500.000" and "Nhỏ 1: 1 khoản" in [p.text for p in a.paragraphs]
          and len(b.tables) == 1 and not any("Nhỏ" in p.text or "LỌC" in p.text for p in b.paragraphs)
          and any("[LỌC: Dư nợ < 80.000.000] không có dòng nào" in c and "9999-LAV-202600077" in c for c in cb) and any("bảng nào" in c and "hàng Excel 3" in c for c in cb))
    check(ok, "mỗi bảng một điều kiện: đúng dòng, tổng riêng, báo phần bị bỏ và dòng không vào bảng nào", f"{cb} {[[c.text for c in r.cells] for x in a.tables for r in x.rows]}")
    a = Document(io.BytesIO(dict(tron.Tron(loc([("", "Lãi suất hiện tại = 10; 10,2"), ("", "Ngày giải ngân > 01/03/2026")], False), dl, "a.xlsx").tung_tep({}))["9999-LAV-202600001"]))
    check([len(x.rows) for x in a.tables] == [4, 3], "hai bảng lọc sát nhau không bị nhập làm một", str([len(x.rows) for x in a.tables]))

    # mỗi bảng gom theo một cột
    d = Document()
    d.add_paragraph("HĐ [Số HĐTD]")
    for dau in (["STT", "Giải ngân", "Dư nợ"], ["TT", "Mọi khoản của khách", "Dư nợ"], ["Khách", "Các khoản", "Dư nợ", "Lãi suất"]):
        cot = ["[Tên khách hàng]", "[Số giải ngân]", "[Dư nợ]", "[Lãi suất điều chỉnh]"] if len(dau) == 4 else ["[STT]", "[Số giải ngân]", "[Dư nợ]"]
        _bang(d, [dau, cot, ["[SỐ DÒNG]", "[Số HĐTD]", "[TỔNG: Dư nợ]"] + [""] * (len(dau) - 3)], [3] * len(dau))
        d.add_paragraph("")
    _bang(d, [["", "", "", ""]] * 3, [3] * 4)
    f = io.BytesIO()
    d.save(f)
    ba_bang = f.getvalue()
    gb = {"TT|Mọi khoản của khách|Dư nợ#1": {"gom": "Mã khách hàng"}, "Khách|Các khoản|Dư nợ|Lãi suất#1": {"gom": "Tên khách hàng", "kieu": "gop"}}
    t = tron.Tron(ba_bang, dl, "a.xlsx")
    x, ra = t.xem({"gom_bang": gb}), dict(t.tung_tep({"gom_bang": gb}))
    a = [[[c.text for c in r.cells] for r in b.rows][1:] for b in Document(io.BytesIO(ra["9999-LAV-202600077"])).tables]
    b = [[c.text for c in r.cells] for r in Document(io.BytesIO(ra["9999-LAV-202600001"])).tables[2].rows][1:]
    ok = (a[0] == [["1", "9999-LDS-202600080", "300.000.000"], ["1", "9999-LAV-202600077", "300.000.000"]]
          and [r[1] for r in a[1]] == ["9999-LDS-202600011", "9999-LDS-202600025", "9999-LDS-202600103", "9999-LDS-202600080", "9999-LAV-202600077"] and a[1][-1] == ["4", "9999-LAV-202600077", "577.500.000"]
          and b[0] == ["Nguyễn Văn Mẫu", "9999-LDS-202600011; 9999-LDS-202600025; 9999-LDS-202600103", "277.500.000", "9,5; 9,3"]
          and [(h["gom"], h["kieu"], h["cong"], h["lap"]) for h in x["hang"] if h["mau"]] == [("", "", ["Dư nợ"], True), ("Mã khách hàng", "", ["Dư nợ"], True), ("Tên khách hàng", "gop", ["Dư nợ"], True)]
          and x["bang_chua"] == [{"ma": "4", "bang": 4, "khoa": "|||#1"}])
    check(ok, "mỗi bảng gom theo một cột: liệt kê mọi dòng cùng khách, hoặc gộp một hàng và cộng tiền; thấy bảng chưa có hàng mẫu", f"{a} {b} {x['hang']} {x['bang_chua']}")

    # không gom: cả danh sách vào một văn bản; bảng nào cần thì vẫn gộp riêng
    o = {"gom_theo": "*", "gom_bang": {"Khách|Các khoản|Dư nợ|Lãi suất#1": {"gom": "Số HĐTD", "kieu": "gop"}}}
    x, ra = t.xem(o), list(t.tung_tep(o))
    a = [[[c.text for c in r.cells] for r in b.rows][1:] for b in Document(io.BytesIO(ra[0][1])).tables]
    n = len(du_lieu_mau()["Danh sách"]) - 1
    check([(b["khoa"], b["so_dong"], b["ten"]) for b in x["bo"]] == [("Cả danh sách", n, "Ca danh sach")] and x["gom_theo"] == "*" and len(ra) == 1
          and [r[0] for r in a[0][:-1]] == [str(i + 1) for i in range(n)] and len(a[2]) == 5 and a[2][0][2] == "277.500.000" and a[0][-1][2] == a[2][-1][2],
          "không gom: cả danh sách vào một văn bản", f"{x['bo']} {x['gom_theo']} {a}")

    # cả danh sách: hàng của bảng thông tin (không kẻ, hai cột) không tự nhân lên; hàng của bảng kê vẫn nhân; lap_khoa đổi được theo bảng và số hàng
    d = Document()
    b2 = d.add_table(1, 2)
    b2.cell(0, 0).text, b2.cell(0, 1).text = "Khách hàng: [Tên khách hàng]", "Địa chỉ: [Địa chỉ]"
    d.add_paragraph("")
    _bang(d, [["Khách", "Giải ngân", "Dư nợ"], ["[Tên khách hàng]", "[Số giải ngân]", "[Dư nợ]"]], [3, 3, 3])
    f = io.BytesIO()
    d.save(f)
    t2 = tron.Tron(f.getvalue(), dl, "a.xlsx")
    t2.mau_goc = f.getvalue()
    lap = lambda o: [(h["ma"], h["lap"]) for h in t2.xem(o)["hang"]]
    check(lap({"gom_theo": "*"}) == [("1.1", False), ("2.2", True)] and lap({"gom_theo": "Ngày áp dụng"}) == [("1.1", True), ("2.2", True)]
          and lap({"gom_theo": "*", "lap_khoa": {"Khách|Giải ngân|Dư nợ#1.2": False, "Khách|Giải ngân|Dư nợ#1.9": True}}) == [("1.1", False), ("2.2", False)],
          "cả danh sách: chỉ hàng của bảng kê tự nhân lên; lap_khoa theo bảng và số hàng", f"{lap({'gom_theo': '*'})} {lap({'gom_theo': 'Ngày áp dụng'})} {t2.xem({})['hang']}")

    # mẫu .docm: kết quả là .docx không còn phần macro
    def co_macro(m: bytes) -> bytes:
        with zipfile.ZipFile(io.BytesIO(m)) as z:
            tep = {i.filename: z.read(i.filename) for i in z.infolist()}
        dau = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        tep["word/vbaProject.bin"] = b"\xd0\xcf\x11\xe0" + bytes(60)
        tep["word/vbaData.xml"] = dau + b'<wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"/>'
        tep["word/_rels/vbaProject.bin.rels"] = dau + b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/wordVbaData" Target="vbaData.xml"/></Relationships>'
        tep["word/_rels/document.xml.rels"] = tep["word/_rels/document.xml.rels"].replace(b"</Relationships>", b'<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')
        tep["[Content_Types].xml"] = tep["[Content_Types].xml"].replace(b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", b"application/vnd.ms-word.document.macroEnabled.main+xml").replace(
            b"</Types>", b'<Override PartName="/word/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/word/vbaData.xml" ContentType="application/vnd.ms-word.vbaData+xml"/></Types>')
        assert b"rIdVba" in tep["word/_rels/document.xml.rels"] and b"macroEnabled" in tep["[Content_Types].xml"]
        f = io.BytesIO()
        with zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as z:
            for k, v in tep.items():
                z.writestr(k, v)
        return f.getvalue()
    docm = co_macro(mau)
    tm = tron.Tron(docm, dl, "a.xlsx")
    sot = []
    for v in [*dict(tm.tung_tep({})).values(), tm.mot_tep({})]:
        with zipfile.ZipFile(io.BytesIO(v)) as z:
            sot += [n for n in z.namelist() if "vba" in n.lower()] + [n for n in ("[Content_Types].xml", "word/_rels/document.xml.rels") if re.search(rb"vba|macroEnabled", z.read(n), re.I)]
            Document(io.BytesIO(v))
    check(not sot, "mẫu .docm: văn bản trộn ra không còn phần macro", str(sot[:6]))

    # tên cột nào được cộng khi nhiều dòng ghi chung một hàng
    ten = {"DuNo": 1, "Số tiền": 1, "DISB_AMT": 1, "Phí": 1, "Nam_TEXT": 0, "MaKH": 0, "LaiSuat_Cu": 0, "SoGiaiNgan": 0, "Tiền lãi suất": 0, "Kỳ": 0}
    d = Document()
    _bang(d, [["a"] * len(ten), [f"[{k}]" for k in ten]], [1] * len(ten))
    f = io.BytesIO()
    d.save(f)
    x = tron.Tron(f.getvalue(), "\n".join([";".join(ten), ";".join(["2026"] * len(ten))]).encode("utf-8-sig"), "a.csv").xem({"gom_theo": ""})
    check(x["hang"][0]["cong"] == [k for k, v in ten.items() if v], "chỉ cột số tiền được cộng", str(x["hang"][0]["cong"]))

    # hai bản như nhau
    tmp = Path(tempfile.mkdtemp(prefix="tron_"))
    try:
        kho = mau_kho()
        csv_ = "Tên khách hàng;Số HĐTD;Dư nợ;Ghi chú\nA;1;\"1.000;5\";\"a \"\"b\"\"\nc\"\n\nB;2;-12,5;\nB;2;7;x".encode("utf-8-sig")
        thieu_het = Document()
        thieu_het.add_paragraph("[LẶP: Số HĐTD]")
        f2 = io.BytesIO()
        thieu_het.save(f2)
        viec = [("mẫu", mau, dl, "xlsx", {}), ("mỗi dòng một tệp", mau, dl, "xlsx", {"gom_theo": "", "ten_tep": "[STT] [Tên khách hàng]"}), ("đổi hàng lặp, chọn bộ", mau, dl, "xlsx", {"lap": {"4.2": False}, "bo": ["9999-LAV-202600003", "9999-LAV-202600002"]}),
                ("gom theo khách", mau, dl, "xlsx", {"gom_theo": "ma khach hang", "ten_tep": "[Mã khách hàng]_[Tên khách hàng:hoa]?"}), ("csv", mau, csv_, "csv", {}), ("csv khó", kho, csv_, "csv", {}), ("thiếu hết lặp", f2.getvalue(), dl, "xlsx", {}),
                ("sai cột gom", mau, dl, "xlsx", {"gom_theo": "abc"}), ("xls cũ", mau, b"\xd0\xcf\x11\xe0" + bytes(50), "xlsx", {}), ("không phải word", dl[:200], dl, "xlsx", {}), ("tệp mẫu hỏng", b"abc", dl, "xlsx", {})]
        for i, dk in enumerate(["Dư nợ >= 100.000.000", "Dư nợ<80000000", "Danh xưng = ông; CÔNG TY", "danh_xung <> Ông", "Tên khách hàng chứa mẫu; ví dụ", "Ngày giải ngân > 1/3/2026", "Ngày giải ngân <= 30.04.2026", "Địa chỉ =", "Địa chỉ khác ",
                                "Lãi suất hiện tại = 10,2", "Lãi suất hiện tại ≥ 9,5%", "Số giải ngân > abc", "Danh xưng = " + "; ".join(f"giá trị số {n}" for n in range(40)) + "; Bà", "Không có = 1", "Dư nợ", "= 5", "Danh xưng khác Bà"]):
            viec.append((f"lọc «{dk}»", loc([("Phần", dk), ("", "STT > 3")], i % 2 == 0), dl, "xlsx", {"gom_theo": ["Số HĐTD", "Mã khách hàng"][i % 2]}))
        for i in range(12):
            dk = ["Ghi chú = ", "Ghi chú <> ;đồng", "Ghi chú = 1234567; 10,5", "Dư nợ > 1", "Dư nợ <= 0,5", "Lạ tên >= 50%", "Ghi chú = 31/12/2026", "Địa chỉ chứa khoảng trắng", "Ngày HĐTD < 10/12/2025", "Lãi suất hiện tại = 46037", "Số HĐTD = HĐ/1; hđ/1", "Tên khách hàng = tên a"][i]
            viec.append((f"lọc khó «{dk}»", loc([("Phần", dk), ("", "STT > 9")]), du_lieu_kho(100 + i), "xlsx", {"dong_tieu_de": 2, "gom_theo": "Mã khách hàng"}))
        viec.append(("mẫu có macro", docm, dl, "xlsx", {}))
        viec.append(("bảng thông tin, cả danh sách", t2.mau_goc, dl, "xlsx", {"gom_theo": "*", "lap_khoa": {"Khách|Giải ngân|Dư nợ#1.2": False}}))
        for i in range(8):
            viec.append((f"cả danh sách {i}", [ba_bang, mau][i % 2], dl if i < 4 else du_lieu_kho(300 + i), "xlsx", dict({"gom_theo": "*", "gom_bang": gb if i % 4 < 2 else {}}, **({} if i < 4 else {"dong_tieu_de": 2}))))
        for i in range(18):
            g = {k: {"gom": ["Mã khách hàng", "Tên khách hàng", "Số giải ngân", "Lãi suất hiện tại", "Địa chỉ", "Dư nợ", "không có"][(i + j) % 7], "kieu": ["", "gop"][(i // 7 + j) % 2]} for j, k in enumerate(["STT|Giải ngân|Dư nợ#1", *gb])}
            viec.append((f"gom bảng {i}", ba_bang, dl if i < 9 else du_lieu_kho(200 + i), "xlsx", dict({"gom_bang": g}, **({} if i < 9 else {"dong_tieu_de": 2, "gom_theo": "Mã khách hàng"}))))
        for i, dk in enumerate(["Dư nợ >= 100.000.000", "Lãi suất hiện tại < 10"]):
            for kieu in ("", "gop"):
                viec.append((f"lọc và gom {dk} {kieu}", loc([("Phần", dk), ("", "STT > 3")]), dl, "xlsx", {"gom_bang": {"STT|Số giải ngân|Dư nợ#1": {"gom": "Mã khách hàng", "kieu": kieu}, "STT|Số giải ngân|Dư nợ#2": {"gom": "Danh xưng", "kieu": kieu}}}))
        for i in range(24):
            viec.append((f"khó {i}", kho, du_lieu_kho(i), "xlsx", [{"dong_tieu_de": 2 * (i // 4 % 2), "gom_theo": g, "ten_tep": n} for g, n in (("Mã khách hàng", ""), ("Số HĐTD", "Hồ sơ [Số HĐTD]"), ("", "[Số HĐTD]"), ("Tên khách hàng", "[Ghi chú]"))][i % 4]))
        dong = []
        for i, (_, m, d, duoi, o) in enumerate(viec):
            (tmp / f"{i}.docx").write_bytes(m)
            (tmp / f"{i}.{duoi}").write_bytes(d)
            dong.append(json.dumps({"mau": str(tmp / f"{i}.docx"), "du_lieu": str(tmp / f"{i}.{duoi}"), "tuy_chon": dict(o, hom_nay=HOM_NAY), "ra": str(tmp / f"cs{i}")}, ensure_ascii=False))
        (tmp / "viec.jsonl").write_text("\n".join(dong), encoding="utf-8")
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ROOT / "kiem_tra_tron.ps1"), "-Dll", str(DLL), "-Viec", str(tmp / "viec.jsonl")], capture_output=True, text=True, encoding="utf-8", errors="replace")
        if r.returncode:
            check(False, "add-in trộn được mọi mẫu thử", (r.stderr or r.stdout)[-900:])
            return
        lech, so_tep, so_loi = [], 0, 0
        for i, (ten, m, d, duoi, o) in enumerate(viec):
            o, cs = dict(o, hom_nay=HOM_NAY), tmp / f"cs{i}"
            try:
                t = tron.Tron(m, d, f"{i}.{duoi}")
                x, tep, g = t.xem(o), dict(t.tung_tep(o)), t.mot_tep(o)
            except tron.LoiTron as exc:
                loi = (cs / "loi.txt").read_text(encoding="utf-8") if (cs / "loi.txt").is_file() else "(không báo lỗi)"
                so_loi += 1
                lech += [] if loi == str(exc) else [f"{ten}: {exc} / {loi}"]
                continue
            if (cs / "loi.txt").is_file():
                lech.append(f"{ten}: chỉ add-in báo lỗi {(cs / 'loi.txt').read_text(encoding='utf-8')}")
                continue
            y = json.loads((cs / "xem.json").read_text(encoding="utf-8"))
            lech += [f"{ten}: {k}: {str(v)[:300]} / {str(y.get(k))[:300]}" for k, v in x.items() if v != y.get(k)]
            co = {p.stem: p for p in cs.glob("*.docx")}
            lech += [f"{ten}: tên tệp {sorted(set(co) ^ set(tep) - {'_gop'})}"] if set(co) != set(tep) | {"_gop"} else [f"{ten} / {k}: {s}" for k, v in [*tep.items(), ("_gop", g)] if (s := khac_nhau(v, co[k].read_bytes()))]
            so_tep += len(tep) + 1
            for k, v in [*tep.items(), ("_gop", g)]:              # đọc lại được, không còn dấu vết nội bộ
                with zipfile.ZipFile(io.BytesIO(v)) as z:
                    doc = z.read("word/document.xml")
                    if b"hna-hang" in doc or "\ue000".encode() in doc or len(re.findall(rb'w:name="cho_nay"', doc)) > 1:
                        lech.append(f"{ten} / {k}: còn dấu nội bộ hoặc trùng dấu trang")
        check(so_loi == 9 and so_tep > 150, "các mẫu thử thật sự được trộn", f"{so_loi} ca báo lỗi, {so_tep} tệp")
        check(not lech, f"add-in trộn văn bản như bản đối chiếu ({so_tep} tệp)", f"{len(lech)} chỗ lệch: " + "\n      ".join(lech[:6]))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if "--mau" in sys.argv:
        MAU.write_bytes(mau_word())
        DU_LIEU.write_bytes(xlsx(du_lieu_mau()))
        print(f"Đã ghi {MAU}, {DU_LIEU}")
        sys.exit(0)
    sai = []

    def bao(ok, ten, chi_tiet=""):
        print(f"  [{'OK' if ok else 'LOI'}] {ten}" + ("" if ok else f": {chi_tiet}"))
        sai.extend([] if ok else [ten])
    kiem_tra(bao)
    sys.exit(1 if sai else 0)
