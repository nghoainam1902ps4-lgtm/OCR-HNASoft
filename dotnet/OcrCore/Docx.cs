using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Text;

namespace OcrTiengViet
{
    /// <summary>Đoạn chữ cùng định dạng trong một đoạn văn.</summary>
    public class DocRun
    {
        public string Text = "";
        public bool Bold, Italic, Underline, PageBreak;
        public double? SizePt;
        public string Highlight;     // "green" | "yellow" | null
        public string Font;          // phông riêng cho đoạn chữ (null = phông của tài liệu)
    }

    public class DocPara
    {
        public List<DocRun> Runs = new List<DocRun>();
        public string Style;                         // "Heading1".."Heading6" hoặc null
        public string Align;                         // left | center | right | both
        public double? FirstLineMm, LeftMm, RightMm, BeforePt, AfterPt, LineMultiple;
        public double? LineExactPt;                  // giãn dòng chính xác (pt), ưu tiên hơn LineMultiple
        public bool LineSingleExact;                 // giãn dòng đơn (cho đường kẻ ngắn)
        public bool BottomBorder, WidowControl;
        public double? MarkSizePt;                   // cỡ chữ của dấu đoạn: chiều cao của đoạn rỗng
        public DocSection EndsSection;               // đoạn cuối của một phần (section)

        public DocRun Add(string text, bool bold = false, bool italic = false, double? size = null, bool underline = false)
        {
            var r = new DocRun { Text = text, Bold = bold, Italic = italic, SizePt = size, Underline = underline };
            Runs.Add(r);
            return r;
        }
    }

    public class DocCell
    {
        public double? WidthMm;
        public List<object> Blocks = new List<object>();
        public int GridSpan = 1;                     // gộp cột: ô chiếm bao nhiêu cột lưới (các ô bị gộp không có trong hàng)
        public string VMerge;                        // gộp hàng: "restart" (ô đầu) | "continue" (ô bên dưới) | null
    }

    public class DocTable
    {
        public List<List<DocCell>> Rows = new List<List<DocCell>>();
        public bool Grid;                            // kẻ khung (Table Grid); false = không viền
        public double[] WidthsMm;                    // null = tự co giãn
        public double IndentMm;
        public bool CantSplit;
        public bool ZeroCellMargins;
        public int? CellMarginTwips;                 // lề trái, phải trong ô; null = theo kiểu bảng
        public bool Center;                          // bảng ở giữa trang
        public int HeaderRows;                       // số hàng đầu lặp lại ở mỗi trang
    }

    public class DocSection
    {
        public double PageWmm = 210, PageHmm = 297, TopMm = 20, BottomMm = 20, LeftMm = 30, RightMm = 20, HeaderMm = 12.7, FooterMm = 12.7, GutterMm;
        public bool Landscape;                       // khổ ngang (PageWmm, PageHmm đã đổi chỗ)
        public bool PageNumbers;                     // có đánh số trang
        public bool PageNumberFooter, PageNumberRight;   // số trang ở cuối trang; ở bên phải (không thì ở giữa)
        public string PageNumberFont;                // null = phông của tài liệu
        public bool TitlePage;                       // trang đầu không đánh số
        public int? PageNumberStart;
        public double PageNumberSizePt = 14;
    }

    /// <summary>Dựng file .docx tối thiểu (document, styles, settings, header) bằng System.IO.Packaging.</summary>
    public class DocxBuilder
    {
        public readonly List<object> Blocks = new List<object>();
        public DocSection Section = new DocSection();
        public string FontName = "Times New Roman";
        public double NormalSizePt = 13, NormalAfterPt = 6;
        public double? FootnoteSizePt;               // cỡ chữ của kiểu «footnote text» (chú thích thêm sau này trong Word)
        public bool MirrorMargins;                   // in hai mặt đối xứng
        public double[] HeadingSizes = { 16, 15, 14, 13, 13, 13 };

        public DocPara AddParagraph() { var p = new DocPara(); Blocks.Add(p); return p; }
        public void AddPageBreak() { AddParagraph().Runs.Add(new DocRun { PageBreak = true }); }

        /// <summary>Sang phần mới (trang mới): phần cũ kết thúc với thông số hiện tại, phần mới dùng newSection.</summary>
        public void NewSection(DocSection newSection)
        {
            var p = new DocPara { EndsSection = Section };
            Blocks.Add(p);
            Section = newSection;
        }

        const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        static int Twips(double mm) { return (int)Math.Round(mm / 25.4 * 1440); }
        static int Twentieths(double pt) { return (int)Math.Round(pt * 20); }
        static string Esc(string s) { return System.Security.SecurityElement.Escape(s) ?? ""; }
        static string F(double v) { return v.ToString(CultureInfo.InvariantCulture); }

        string RunXml(DocRun r)
        {
            var sb = new StringBuilder("<w:r><w:rPr>");
            sb.AppendFormat("<w:rFonts w:ascii=\"{0}\" w:hAnsi=\"{0}\" w:eastAsia=\"{0}\" w:cs=\"{0}\"/>", Esc(r.Font ?? FontName));
            if (r.Bold) sb.Append("<w:b/><w:bCs/>");
            if (r.Italic) sb.Append("<w:i/><w:iCs/>");
            if (r.SizePt.HasValue) sb.AppendFormat("<w:sz w:val=\"{0}\"/><w:szCs w:val=\"{0}\"/>", (int)Math.Round(r.SizePt.Value * 2));
            if (r.Highlight != null) sb.AppendFormat("<w:highlight w:val=\"{0}\"/>", r.Highlight);
            if (r.Underline) sb.Append("<w:u w:val=\"single\"/>");
            sb.Append("</w:rPr>");
            if (r.PageBreak) sb.Append("<w:br w:type=\"page\"/>");
            // \t -> tab, \n -> xuống dòng trong đoạn (như python-docx add_run)
            var buf = new StringBuilder();
            Action flush = () => { if (buf.Length > 0) { sb.Append("<w:t xml:space=\"preserve\">").Append(Esc(buf.ToString())).Append("</w:t>"); buf.Length = 0; } };
            foreach (char c in r.Text)
            {
                if (c == '\t') { flush(); sb.Append("<w:tab/>"); }
                else if (c == '\n') { flush(); sb.Append("<w:br/>"); }
                else if (c >= 0x20 || c == '\r') { if (c != '\r') buf.Append(c); }
            }
            flush();
            return sb.Append("</w:r>").ToString();
        }

        string SectionXml(DocSection s, Dictionary<DocSection, string[]> headerIds)
        {
            var sb = new StringBuilder("<w:sectPr>");
            string[] ids;
            if (headerIds.TryGetValue(s, out ids))
            {
                string tag = IsFooter(s) ? "footerReference" : "headerReference";
                sb.AppendFormat("<w:{1} w:type=\"default\" r:id=\"{0}\"/>", ids[0], tag);
                if (ids.Length > 1) sb.AppendFormat("<w:{1} w:type=\"first\" r:id=\"{0}\"/>", ids[1], tag);
            }
            sb.AppendFormat("<w:pgSz w:w=\"{0}\" w:h=\"{1}\"{2}/>", Twips(s.PageWmm), Twips(s.PageHmm), s.Landscape ? " w:orient=\"landscape\"" : "");
            sb.AppendFormat("<w:pgMar w:top=\"{0}\" w:right=\"{1}\" w:bottom=\"{2}\" w:left=\"{3}\" w:header=\"{4}\" w:footer=\"{5}\" w:gutter=\"{6}\"/>",
                Twips(s.TopMm), Twips(s.RightMm), Twips(s.BottomMm), Twips(s.LeftMm), Twips(s.HeaderMm), Twips(s.FooterMm), Twips(s.GutterMm));
            if (s.PageNumberStart.HasValue) sb.AppendFormat("<w:pgNumType w:start=\"{0}\"/>", s.PageNumberStart.Value);
            if (s.TitlePage) sb.Append("<w:titlePg/>");
            return sb.Append("</w:sectPr>").ToString();
        }

        string ParaXml(DocPara p, Dictionary<DocSection, string[]> headerIds)
        {
            var sb = new StringBuilder("<w:p><w:pPr>");
            if (p.Style != null) sb.AppendFormat("<w:pStyle w:val=\"{0}\"/>", p.Style);
            if (p.WidowControl) sb.Append("<w:widowControl/>");
            if (p.BottomBorder) sb.Append("<w:pBdr><w:bottom w:val=\"single\" w:sz=\"6\" w:space=\"1\" w:color=\"000000\"/></w:pBdr>");
            if (p.BeforePt.HasValue || p.AfterPt.HasValue || p.LineMultiple.HasValue || p.LineExactPt.HasValue || p.LineSingleExact)
            {
                sb.Append("<w:spacing");
                if (p.BeforePt.HasValue) sb.AppendFormat(" w:before=\"{0}\"", Twentieths(p.BeforePt.Value));
                if (p.AfterPt.HasValue) sb.AppendFormat(" w:after=\"{0}\"", Twentieths(p.AfterPt.Value));
                if (p.LineExactPt.HasValue) sb.AppendFormat(" w:line=\"{0}\" w:lineRule=\"exact\"", Twentieths(p.LineExactPt.Value));
                else if (p.LineMultiple.HasValue) sb.AppendFormat(" w:line=\"{0}\" w:lineRule=\"auto\"", (int)Math.Round(p.LineMultiple.Value * 240));
                else if (p.LineSingleExact) sb.Append(" w:line=\"240\" w:lineRule=\"auto\"");
                sb.Append("/>");
            }
            if (p.FirstLineMm.HasValue || p.LeftMm.HasValue || p.RightMm.HasValue)
            {
                sb.Append("<w:ind");
                if (p.LeftMm.HasValue) sb.AppendFormat(" w:left=\"{0}\"", Twips(p.LeftMm.Value));
                if (p.RightMm.HasValue) sb.AppendFormat(" w:right=\"{0}\"", Twips(p.RightMm.Value));
                if (p.FirstLineMm.HasValue) sb.AppendFormat(" w:firstLine=\"{0}\"", Twips(p.FirstLineMm.Value));
                sb.Append("/>");
            }
            if (p.Align != null) sb.AppendFormat("<w:jc w:val=\"{0}\"/>", p.Align);
            if (p.MarkSizePt.HasValue) sb.AppendFormat("<w:rPr><w:sz w:val=\"{0}\"/><w:szCs w:val=\"{0}\"/></w:rPr>", (int)Math.Round(p.MarkSizePt.Value * 2));
            if (p.EndsSection != null) sb.Append(SectionXml(p.EndsSection, headerIds));
            sb.Append("</w:pPr>");
            foreach (var r in p.Runs) sb.Append(RunXml(r));
            return sb.Append("</w:p>").ToString();
        }

        string TableXml(DocTable t, Dictionary<DocSection, string[]> headerIds)
        {
            int cols = t.WidthsMm != null ? t.WidthsMm.Length : t.Rows.Count == 0 ? 0 : t.Rows.Max(r => r.Sum(x => Math.Max(1, x.GridSpan)));
            var sb = new StringBuilder("<w:tbl><w:tblPr>");
            if (t.Grid) sb.Append("<w:tblStyle w:val=\"TableGrid\"/>");
            if (t.WidthsMm != null) sb.AppendFormat("<w:tblW w:w=\"{0}\" w:type=\"dxa\"/>", t.WidthsMm.Sum(w => Twips(w)));
            else sb.Append("<w:tblW w:w=\"0\" w:type=\"auto\"/>");
            if (t.Center) sb.Append("<w:jc w:val=\"center\"/>");
            if (Math.Abs(t.IndentMm) > 0.01) sb.AppendFormat("<w:tblInd w:w=\"{0}\" w:type=\"dxa\"/>", Twips(t.IndentMm));
            if (!t.Grid)
                sb.Append("<w:tblBorders><w:top w:val=\"nil\"/><w:left w:val=\"nil\"/><w:bottom w:val=\"nil\"/><w:right w:val=\"nil\"/><w:insideH w:val=\"nil\"/><w:insideV w:val=\"nil\"/></w:tblBorders>");
            if (t.WidthsMm != null) sb.Append("<w:tblLayout w:type=\"fixed\"/>");
            if (t.ZeroCellMargins) sb.Append("<w:tblCellMar><w:left w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"0\" w:type=\"dxa\"/></w:tblCellMar>");
            if (t.CellMarginTwips.HasValue) sb.AppendFormat("<w:tblCellMar><w:left w:w=\"{0}\" w:type=\"dxa\"/><w:right w:w=\"{0}\" w:type=\"dxa\"/></w:tblCellMar>", t.CellMarginTwips.Value);
            sb.Append("<w:tblLook w:val=\"04A0\" w:firstRow=\"1\" w:lastRow=\"0\" w:firstColumn=\"1\" w:lastColumn=\"0\" w:noHBand=\"0\" w:noVBand=\"1\"/>");
            sb.Append("</w:tblPr><w:tblGrid>");
            for (int c = 0; c < cols; c++)
                sb.AppendFormat("<w:gridCol w:w=\"{0}\"/>", t.WidthsMm != null && c < t.WidthsMm.Length ? Twips(t.WidthsMm[c]) : 2000);
            sb.Append("</w:tblGrid>");
            for (int ri = 0; ri < t.Rows.Count; ri++)
            {
                var row = t.Rows[ri];
                sb.Append("<w:tr>");
                if (t.CantSplit || ri < t.HeaderRows) sb.AppendFormat("<w:trPr>{0}{1}</w:trPr>", t.CantSplit ? "<w:cantSplit/>" : "", ri < t.HeaderRows ? "<w:tblHeader/>" : "");
                int c = 0;                                       // cột lưới
                for (int k = 0; c < cols; k++)
                {
                    var cell = k < row.Count ? row[k] : new DocCell();
                    int span = Math.Max(1, Math.Min(cell.GridSpan, cols - c));
                    double? w = cell.WidthMm;
                    if (!w.HasValue && t.WidthsMm != null && c + span <= t.WidthsMm.Length) w = t.WidthsMm.Skip(c).Take(span).Sum();
                    sb.Append("<w:tc><w:tcPr>");
                    sb.Append(w.HasValue ? string.Format("<w:tcW w:w=\"{0}\" w:type=\"dxa\"/>", Twips(w.Value)) : "<w:tcW w:w=\"0\" w:type=\"auto\"/>");
                    if (span > 1) sb.AppendFormat("<w:gridSpan w:val=\"{0}\"/>", span);
                    if (cell.VMerge == "restart") sb.Append("<w:vMerge w:val=\"restart\"/>");
                    else if (cell.VMerge == "continue") sb.Append("<w:vMerge/>");
                    sb.Append("</w:tcPr>");
                    c += span;
                    if (cell.Blocks.Count == 0 || !(cell.Blocks[cell.Blocks.Count - 1] is DocPara)) cell.Blocks.Add(new DocPara());
                    foreach (var b in cell.Blocks) sb.Append(BlockXml(b, headerIds));
                    sb.Append("</w:tc>");
                }
                sb.Append("</w:tr>");
            }
            return sb.Append("</w:tbl>").ToString();
        }

        string BlockXml(object b, Dictionary<DocSection, string[]> headerIds)
        {
            var p = b as DocPara;
            if (p != null) return ParaXml(p, headerIds);
            return TableXml((DocTable)b, headerIds);
        }

        string StylesXml()
        {
            var sb = new StringBuilder();
            sb.AppendFormat("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:styles xmlns:w=\"{0}\">", W);
            sb.AppendFormat("<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"{0}\" w:hAnsi=\"{0}\" w:eastAsia=\"{0}\" w:cs=\"{0}\"/>" +
                            "<w:sz w:val=\"{1}\"/><w:szCs w:val=\"{1}\"/><w:lang w:val=\"vi-VN\" w:eastAsia=\"en-US\" w:bidi=\"ar-SA\"/></w:rPr></w:rPrDefault>" +
                            "<w:pPrDefault><w:pPr><w:spacing w:after=\"{2}\"/></w:pPr></w:pPrDefault></w:docDefaults>",
                Esc(FontName), (int)Math.Round(NormalSizePt * 2), Twentieths(NormalAfterPt));
            sb.Append("<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style>");
            for (int i = 0; i < 6; i++)
                sb.AppendFormat("<w:style w:type=\"paragraph\" w:styleId=\"Heading{0}\"><w:name w:val=\"heading {0}\"/><w:basedOn w:val=\"Normal\"/>" +
                                "<w:next w:val=\"Normal\"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before=\"160\" w:after=\"120\"/><w:outlineLvl w:val=\"{1}\"/></w:pPr>" +
                                "<w:rPr><w:b/><w:bCs/><w:color w:val=\"000000\"/><w:sz w:val=\"{2}\"/><w:szCs w:val=\"{2}\"/></w:rPr></w:style>",
                    i + 1, i, (int)Math.Round(HeadingSizes[i] * 2));
            sb.Append("<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/><w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/>" +
                      "<w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>");
            sb.Append("<w:style w:type=\"table\" w:styleId=\"TableGrid\"><w:name w:val=\"Table Grid\"/><w:basedOn w:val=\"TableNormal\"/><w:pPr><w:spacing w:after=\"0\"/></w:pPr><w:tblPr><w:tblBorders>" +
                      "<w:top w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/><w:left w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>" +
                      "<w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/><w:right w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>" +
                      "<w:insideH w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/><w:insideV w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/></w:tblBorders></w:tblPr></w:style>");
            if (FootnoteSizePt.HasValue)
                sb.AppendFormat("<w:style w:type=\"paragraph\" w:styleId=\"FootnoteText\"><w:name w:val=\"footnote text\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:spacing w:after=\"0\"/></w:pPr>" +
                                "<w:rPr><w:sz w:val=\"{0}\"/><w:szCs w:val=\"{0}\"/></w:rPr></w:style>", (int)Math.Round(FootnoteSizePt.Value * 2));
            return sb.Append("</w:styles>").ToString();
        }

        static bool IsFooter(DocSection s) { return s.PageNumberFooter; }

        string HeaderXml(DocSection s, bool withNumber)
        {
            var sb = new StringBuilder();
            string root = IsFooter(s) ? "ftr" : "hdr";
            sb.AppendFormat("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:{2} xmlns:w=\"{0}\" xmlns:r=\"{1}\"><w:p><w:pPr><w:jc w:val=\"{3}\"/></w:pPr>",
                W, R, root, s.PageNumberRight ? "right" : "center");
            if (withNumber)
            {
                string rpr = string.Format("<w:rPr><w:rFonts w:ascii=\"{0}\" w:hAnsi=\"{0}\" w:cs=\"{0}\"/><w:sz w:val=\"{1}\"/><w:szCs w:val=\"{1}\"/></w:rPr>",
                    Esc(s.PageNumberFont ?? FontName), (int)Math.Round(s.PageNumberSizePt * 2));
                sb.Append("<w:r>" + rpr + "<w:fldChar w:fldCharType=\"begin\"/></w:r>");
                sb.Append("<w:r>" + rpr + "<w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r>");
                sb.Append("<w:r>" + rpr + "<w:fldChar w:fldCharType=\"separate\"/></w:r>");
                sb.Append("<w:r>" + rpr + "<w:t>1</w:t></w:r>");
                sb.Append("<w:r>" + rpr + "<w:fldChar w:fldCharType=\"end\"/></w:r>");
            }
            return sb.Append("</w:p></w:" + root + ">").ToString();
        }

        static void WritePart(Package pkg, PackagePart owner, Uri uri, string type, string relType, string relId, string xml)
        {
            var part = pkg.CreatePart(uri, type, CompressionOption.Normal);
            using (var s = part.GetStream(FileMode.Create))
            {
                var b = new UTF8Encoding(false).GetBytes(xml);
                s.Write(b, 0, b.Length);
            }
            owner.CreateRelationship(uri, TargetMode.Internal, relType, relId);
        }

        public void Save(string path)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path)));
            if (File.Exists(path)) File.Delete(path);
            // Các phần (section) dùng trong tài liệu, theo thứ tự
            var sections = Blocks.OfType<DocPara>().Where(p => p.EndsSection != null).Select(p => p.EndsSection).ToList();
            sections.Add(Section);
            var headerIds = new Dictionary<DocSection, string[]>();
            int n = 0;
            foreach (var s in sections)
                if (s.PageNumbers)
                {
                    n++;
                    headerIds[s] = s.TitlePage ? new[] { "rIdH" + n + "a", "rIdH" + n + "b" } : new[] { "rIdH" + n + "a" };
                }
            var body = new StringBuilder();
            body.AppendFormat("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document xmlns:w=\"{0}\" xmlns:r=\"{1}\"><w:body>", W, R);
            foreach (var b in Blocks) body.Append(BlockXml(b, headerIds));
            body.Append(SectionXml(Section, headerIds)).Append("</w:body></w:document>");

            using (var pkg = Package.Open(path, FileMode.Create))
            {
                var docUri = new Uri("/word/document.xml", UriKind.Relative);
                var doc = pkg.CreatePart(docUri, "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", CompressionOption.Normal);
                using (var s = doc.GetStream(FileMode.Create))
                {
                    var bytes = new UTF8Encoding(false).GetBytes(body.ToString());
                    s.Write(bytes, 0, bytes.Length);
                }
                pkg.CreateRelationship(docUri, TargetMode.Internal, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", "rId1");
                WritePart(pkg, doc, new Uri("/word/styles.xml", UriKind.Relative), "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "rIdStyles", StylesXml());
                WritePart(pkg, doc, new Uri("/word/settings.xml", UriKind.Relative), "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings", "rIdSettings",
                    string.Format("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:settings xmlns:w=\"{0}\">{1}<w:defaultTabStop w:val=\"720\"/>" +
                                  "<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat></w:settings>", W, MirrorMargins ? "<w:mirrorMargins/>" : ""));
                foreach (var kv in headerIds)
                {
                    bool footer = IsFooter(kv.Key);
                    string kind = footer ? "footer" : "header";
                    for (int i = 0; i < kv.Value.Length; i++)
                        WritePart(pkg, doc, new Uri("/word/" + kind + "_" + kv.Value[i] + ".xml", UriKind.Relative),
                            "application/vnd.openxmlformats-officedocument.wordprocessingml." + kind + "+xml",
                            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + kind, kv.Value[i], HeaderXml(kv.Key, i == 0));
                }
            }
        }
    }
}
