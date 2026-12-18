using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OcrTiengViet
{
    /// <summary>Trang đưa vào bước xuất Word NĐ 30: văn bản (đã sửa chính tả, có ký tự đánh dấu) và vị trí chữ.</summary>
    public class PageInput
    {
        public string Text; public PageLayout Layout;
        public PageInput(string text, PageLayout layout) { Text = text; Layout = layout; }
    }

    /// <summary>Xuất Word căn chỉnh theo thể thức văn bản – bản C# của nd30_docx.py (cùng luật nhận dạng). Thông số
    /// theo kiểu văn bản (KieuVanBan.cs): Nghị định 30, văn bản Đảng, Đoàn, Công đoàn, Công an, Quân đội hoặc kiểu
    /// tự tạo. Chỉ định dạng, không sửa chữ.</summary>
    public static class Nd30Docx
    {
        static readonly Regex Marks = new Regex("[-]");

        public static string Norm(string text)
        {
            string t = Py.Nfd(Marks.Replace(text, ""));
            t = new string(t.Where(c => System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c) != System.Globalization.UnicodeCategory.NonSpacingMark).ToArray());
            t = t.Replace("đ", "d").Replace("Đ", "D").ToUpperInvariant();
            return string.Join(" ", Py.Split(Regex.Replace(t, "[^A-Z0-9/]+", " ")));
        }

        static readonly Regex National = new Regex(@"CONG\s*HO\w*\s*XA\s*HOI|XA\s*HOI\s*CHU\s*NGHIA|DANG\s*CONG\s*SAN\s*VIET\s*NAM|DOAN\s*TNCS\s*HO\s*CHI\s*MINH|THANH\s*NIEN\s*CONG\s*SAN\s*HO\s*CHI");
        static readonly Regex Motto = new Regex(@"DOC\s*LAP\b.*\bHANH\s*PHUC|DOC\s*LAP\s*TU\s*DO|TU\s*DO\s*HANH\s*PHUC");
        static readonly Regex DocDate = new Regex(@"\bNGAY\b.{0,14}THANG.{0,14}NAM\b");
        static readonly Regex DocNumber = new Regex(@"^SO\b");
        static readonly Regex Subject = new Regex(@"^(V\s*/\s*V|VIV|VE VIEC)\b");
        static readonly Regex Stamp = new Regex(@"VAN\s*DEN\b|BANK\s*CN\b|^DEN\s*SO\b|^NGAY\b");
        static readonly string[] DocTypes =
        {
            "QUYET DINH", "THONG BAO", "THU CONG TAC", "KE HOACH", "BAO CAO", "TO TRINH", "DANH SACH",
            "BIEN BAN", "HUONG DAN", "QUY CHE", "QUY DINH", "CHUONG TRINH", "NGHI QUYET", "CHI THI", "GIAY MOI",
            "GIAY UY QUYEN", "GIAY DE NGHI", "GIAY GIOI THIEU", "DON ", "PHIEU", "HOP DONG", "THONG TRI", "DE AN",
            "PHUONG AN", "LICH CONG TAC", "CONG DIEN", "BAN GHI NHO", "BAN THOA THUAN", "THONG CAO", "TO TRINH",
            "BANG KE", "BANG TONG HOP",
        };
        static readonly Regex Title = new Regex(@"^(" + string.Join("|", DocTypes.Select(t => Regex.Escape(t.Trim())).ToArray()) + @")\b");
        static readonly Regex Greeting = new Regex(@"^KINH\s*G\w{0,3}\b");
        static readonly Regex LegalBasis = new Regex(@"^(CAN\s*CU|XET\s+DE\s+NGHI|THEO\s+DE\s+NGHI)\b");
        static readonly Regex Article = new Regex(@"^DIEU\s*\d+");
        static readonly Regex Chapter = new Regex(@"^(CHUONG|PHAN(\s+THU)?)\s+([IVXLC]+|\d+|[A-Z]+)\b");
        static readonly Regex Section = new Regex(@"^(TIEU\s+)?MUC\s+\d+");
        static readonly Regex Roman = new Regex(@"^[IVX]{1,4}\s");
        static readonly Regex Recipients = new Regex(@"^NOI\s*NHAN\b");
        static readonly Regex Authority = new Regex(@"^(TM|KT|TL|TUQ|Q)\s*[.\s]|^(T|K)\s*/\s*(M|T|L)\b");
        static readonly string[] SignerTitles =
        {
            "GIAM DOC", "PHO GIAM DOC", "TONG GIAM DOC", "PHO TONG GIAM DOC", "CHU TICH", "PHO CHU TICH", "TRUONG BAN",
            "PHO TRUONG BAN", "BI THU", "PHO BI THU", "TRUONG PHONG", "PHO TRUONG PHONG", "KE TOAN TRUONG", "LAP BANG",
            "NGUOI LAP", "TRUONG DOAN", "CHANH VAN PHONG", "THU TRUONG", "TRUONG CHI NHANH", "TRUONG DAI DIEN",
            "XAC NHAN", "PHE DUYET", "THU KY", "CHU TOA",
        };
        static readonly Regex Signer = new Regex(@"^(" + string.Join("|", SignerTitles.Select(t => Regex.Escape(t.Trim())).ToArray()) + @")\b");

        static double UpperRatio(string text)
        {
            var letters = Marks.Replace(text, "").Where(char.IsLetter).ToList();
            return letters.Count == 0 ? 0.0 : (double)letters.Count(char.IsUpper) / letters.Count;
        }

        static int AlnumCount(string text) { return text.Count(char.IsLetterOrDigit); }

        public static bool IsTitle(string text)
        {
            string n = Norm(text);
            return Title.IsMatch(n) && n.Length <= 90 && UpperRatio(text) >= 0.7 && !Stamp.IsMatch(n);
        }

        static string FromAnchor(string text, Func<string, bool> test, int maxSkip = 6)
        {
            var toks = Regex.Matches(text, @"\S+").Cast<Match>().Take(maxSkip + 1);
            foreach (var m in toks)
            {
                string rest = text.Substring(m.Index);
                if (test(rest)) return rest;
            }
            return null;
        }

        static string BodyAnchor(string text)
        {
            return FromAnchor(text, t => { string n = Norm(t); return IsTitle(t) || Greeting.IsMatch(n) || LegalBasis.IsMatch(n) || Article.IsMatch(n); });
        }

        static bool IsSignatureAnchor(string text)
        {
            string n = Norm(text);
            if (Recipients.IsMatch(n) || Authority.IsMatch(n)) return true;
            return Signer.IsMatch(n) && UpperRatio(text) >= 0.7 && n.Length <= 45;
        }

        // ------------------------------------------------------------------------------------------------
        // Tách cột theo vị trí chữ
        // ------------------------------------------------------------------------------------------------
        class Seg { public double Center; public string Text; }
        class PosText { public int Top, Bottom; public string Text; }

        static List<OcrLine> VLines(PageLayout layout)
        {
            if (layout == null) return new List<OcrLine>();
            return layout.Lines.Select(l => new OcrLine { Top = l.Top, Bottom = l.Bottom, Words = l.Words.OrderBy(w => w.Left).ToList() })
                .OrderBy(l => l.Top).ThenBy(l => l.Words[0].Left).ToList();
        }

        static List<Seg> Segments(OcrLine line, int width)
        {
            int h = Math.Max(line.Bottom - line.Top, 1);
            var groups = new List<List<OcrWord>>();
            var cur = new List<OcrWord> { line.Words[0] };
            foreach (var w in line.Words.Skip(1))
            {
                if (w.Left - cur[cur.Count - 1].Right > 1.5 * h) { groups.Add(cur); cur = new List<OcrWord> { w }; }
                else cur.Add(w);
            }
            groups.Add(cur);
            return groups.Select(g => new Seg
            {
                Center = (g[0].Left + g[g.Count - 1].Right) / 2.0 / width,
                Text = string.Join(" ", g.Select(w => w.Text).ToArray()),
            }).ToList();
        }

        static void SplitColumns(IEnumerable<OcrLine> lines, int width, List<PosText> left, List<PosText> right)
        {
            foreach (var line in lines)
                foreach (var s in Segments(line, width))
                    (s.Center < 0.5 ? left : right).Add(new PosText { Top = line.Top, Bottom = line.Bottom, Text = s.Text });
        }

        /// <summary>(chỉ số đoạn, vị trí ký tự) nơi bắt đầu text trong các đoạn văn bản OCR đã nối dòng, hoặc null.</summary>
        static int[] FindInParagraphs(List<string> paras, string text, int start = 0, bool reverse = false)
        {
            var want = Py.Split(Norm(text));
            var order = reverse ? Enumerable.Range(start, Math.Max(0, paras.Count - start)).Reverse().ToList()
                                : Enumerable.Range(start, Math.Max(0, paras.Count - start)).ToList();
            for (int off = 0; off < Math.Min(4, Math.Max(want.Length - 2, 1)); off++)
            {
                var key = want.Skip(off).Take(3).ToArray();
                if (key.Length == 0) break;
                string k = string.Join(" ", key);
                foreach (int i in order)
                {
                    var toks = Regex.Matches(paras[i], @"\S+").Cast<Match>().Select(m => new { m.Index, N = Norm(m.Value) }).Where(t => t.N.Length > 0).ToList();
                    for (int j = 0; j < toks.Count; j++)
                    {
                        string joined = string.Join(" ", toks.Skip(j).Take(key.Length + 2).Select(t => t.N).ToArray());
                        if (joined.StartsWith(k)) return new[] { i, toks[Math.Max(j - off, 0)].Index };
                    }
                }
            }
            return null;
        }

        static int Cmp(int[] a, int[] b) { return a[0] != b[0] ? a[0].CompareTo(b[0]) : a[1].CompareTo(b[1]); }

        // ------------------------------------------------------------------------------------------------
        // Phân tích trang
        // ------------------------------------------------------------------------------------------------
        public class Header
        {
            public List<string> Stamp = new List<string>(), Agency = new List<string>(), Number = new List<string>(),
                National = new List<string>(), Date = new List<string>();
        }

        public class Signature { public List<string> Left = new List<string>(), Titles = new List<string>(); public string Name = ""; }

        public class PageParts { public Header Header; public List<string> Body; public Signature Signature; }

        static string CleanSegment(string text) { text = text.Trim(); return AlnumCount(text) >= 3 ? text : null; }

        static Header ParseHeader(List<OcrLine> lines, int width, out int end, out string anchor)
        {
            end = -1; anchor = null;
            int qh = -1;
            for (int i = 0; i < Math.Min(20, lines.Count); i++)
                if (Segments(lines[i], width).Any(s => National.IsMatch(Norm(s.Text)))) { qh = i; break; }
            if (qh < 0) return null;
            for (int i = qh + 1; i < Math.Min(lines.Count, qh + 20); i++)
            {
                var segs = Segments(lines[i], width);
                anchor = segs.Select(s => BodyAnchor(s.Text)).FirstOrDefault(a => a != null);
                if (anchor != null) { end = i; break; }
                if (segs.Count == 1 && lines[i].Words[lines[i].Words.Count - 1].Right - lines[i].Words[0].Left > 0.6 * width
                    && !DocDate.IsMatch(Norm(lines[i].Text)))
                {
                    end = i; anchor = segs[0].Text;
                    break;
                }
            }
            if (end < 0) return null;
            var h = new Header();
            foreach (var line in lines.Take(qh))
                h.Stamp.AddRange(Segments(line, width).Select(s => s.Text).Where(t => CleanSegment(t) != null));
            var left = new List<PosText>(); var right = new List<PosText>();
            SplitColumns(lines.Skip(qh).Take(end - qh), width, left, right);
            foreach (var p in right)
            {
                string text = p.Text, n = Norm(text);
                if (CleanSegment(text) == null) continue;
                if (h.Date.Count > 0 || Stamp.IsMatch(n)) h.Stamp.Add(text);
                else if (DocDate.IsMatch(n)) h.Date.Add(text);
                else h.National.Add(text);
            }
            foreach (var p in left)
            {
                string text = p.Text, n = Norm(text);
                if (CleanSegment(text) == null) continue;
                if (Stamp.IsMatch(n)) h.Stamp.Add(text);
                else if (DocNumber.IsMatch(n) || Subject.IsMatch(n) || h.Number.Count > 0) h.Number.Add(text);
                else if (DocDate.IsMatch(n) && h.Date.Count == 0) h.Date.Add(text);
                else h.Agency.Add(text);
            }
            if (h.National.Count == 0 || (h.Agency.Count == 0 && h.Number.Count == 0)) return null;
            return h;
        }

        static Signature ParseSignature(List<OcrLine> lines, int width, int after, out int start)
        {
            start = -1;
            for (int i = Math.Max(after, lines.Count - 25); i < lines.Count; i++)
                if (Segments(lines[i], width).Any(s => IsSignatureAnchor(s.Text))) { start = i; break; }
            if (start < 0) return null;
            var left = new List<PosText>(); var rightPos = new List<PosText>();
            SplitColumns(lines.Skip(start), width, left, rightPos);
            var sig = new Signature { Left = left.Select(p => CleanSegment(p.Text)).Where(t => t != null).ToList() };
            rightPos = rightPos.Where(p => CleanSegment(p.Text) != null).ToList();
            var right = rightPos.Select(p => p.Text).ToList();
            var titles = new List<string>();
            for (int k = 0; k < rightPos.Count; k++)
            {
                if (UpperRatio(rightPos[k].Text) < 0.7) break;
                if (k > 0 && rightPos[k].Top - rightPos[k - 1].Bottom > 1.2 * (rightPos[k].Bottom - rightPos[k].Top)) break;
                titles.Add(rightPos[k].Text);
            }
            foreach (string t in right.Skip(titles.Count).Reverse())
            {
                var words = Py.Split(t);
                if (words.Length >= 2 && words.Length <= 5 && words.All(Py.IsAlpha)
                    && words.All(w => char.IsUpper(w[0]) && Py.IsLower(w.Substring(1))))
                {
                    sig.Name = t;
                    break;
                }
            }
            sig.Titles = titles.Count > 0 || sig.Name.Length > 0 ? titles : right;
            if (sig.Left.Count == 0 && sig.Titles.Count == 0) return null;
            return sig;
        }

        public static PageParts SplitPage(string text, PageLayout layout)
        {
            var paras = DocxExport.Clean(text ?? "").Split('\n').Select(p => p.Trim()).Where(p => p.Length > 0).ToList();
            var lines = VLines(layout);
            int width = layout != null && layout.Width > 0 ? layout.Width : 1;
            Header header = null; Signature sig = null;
            int[] bodyFrom = { 0, 0 }, bodyTo = { paras.Count, 0 };
            if (lines.Count > 0)
            {
                int end, firstBody = 0; string boundary;
                header = ParseHeader(lines, width, out end, out boundary);
                if (header != null)
                {
                    firstBody = end;
                    var pos = FindInParagraphs(paras, boundary);
                    if (pos == null) header = null; else bodyFrom = pos;
                }
                int start;
                sig = ParseSignature(lines, width, firstBody, out start);
                if (sig != null)
                {
                    var segs = Segments(lines[start], width);
                    string anchor = segs.First(s => IsSignatureAnchor(s.Text)).Text;
                    var pos = FindInParagraphs(paras, segs[0].Text, bodyFrom[0], true) ?? FindInParagraphs(paras, anchor, bodyFrom[0], true);
                    if (pos == null || Cmp(pos, bodyFrom) < 0) sig = null; else bodyTo = pos;
                }
            }
            var placed = new HashSet<string>();
            if (header != null)
                foreach (var t in header.Agency.Concat(header.Number).Concat(header.National).Concat(header.Date).Concat(header.Stamp)) placed.Add(Norm(t));
            if (sig != null)
                foreach (var t in sig.Left.Concat(sig.Titles).Concat(new[] { sig.Name }).Where(t => t.Length > 0)) placed.Add(Norm(t));
            placed.Remove("");
            var body = new List<string>();
            for (int i = bodyFrom[0]; i <= bodyTo[0]; i++)
            {
                if (i >= paras.Count) break;
                string p = paras[i];
                int a = i == bodyFrom[0] ? bodyFrom[1] : 0;
                int b = i == bodyTo[0] ? bodyTo[1] : p.Length;
                if (i == bodyTo[0] && sig == null) b = p.Length;
                string piece = Py.Slice(p, a, b).Trim();
                if (piece.Length > 0 && (AlnumCount(piece) >= 2 || DocxExport.IsTableLine(piece)) && !placed.Contains(Norm(piece))) body.Add(piece);   // giữ dòng «|---|» của bảng
            }
            return new PageParts { Header = header, Body = body, Signature = sig };
        }

        // ------------------------------------------------------------------------------------------------
        // Vai trò từng đoạn
        // ------------------------------------------------------------------------------------------------
        public static List<KeyValuePair<string, string>> Classify(List<string> body)
        {
            var outp = new List<KeyValuePair<string, string>>();
            bool inTitle = false, seenTitle = false, afterGreeting = false;
            int subjectLeft = 0;
            for (int i = 0; i < body.Count; i++)
            {
                if (DocxExport.IsTableLine(body[i])) { outp.Add(new KeyValuePair<string, string>("table", body[i])); continue; }   // hàng bảng
                string text = body[i], n = Norm(text), role = "body";
                if (IsTitle(text))
                {
                    if (seenTitle) { role = "heading"; inTitle = false; }
                    else { role = "title"; inTitle = true; subjectLeft = 4; seenTitle = true; }
                }
                else if (inTitle && subjectLeft > 0 && !(Greeting.IsMatch(n) || LegalBasis.IsMatch(n) || Article.IsMatch(n) || Roman.IsMatch(n) || Regex.IsMatch(n, @"^\d+\s"))
                         && text.Length <= 160 && !text.TrimEnd().EndsWith(".") && !text.TrimEnd().EndsWith(";"))
                {
                    string prev = outp.Count > 0 ? outp[outp.Count - 1].Key : "";
                    if (text.StartsWith("(")) { role = "subtitle_note"; subjectLeft = 0; }
                    else if (prev == "subtitle" && UpperRatio(text) >= 0.9 && UpperRatio(outp[outp.Count - 1].Value) < 0.9) role = "issuer";
                    else if (prev == "issuer") role = "issuer";
                    else role = "subtitle";
                    subjectLeft--;
                }
                else
                {
                    inTitle = false;
                    if (Greeting.IsMatch(n)) { afterGreeting = true; outp.Add(new KeyValuePair<string, string>("greeting", text)); continue; }
                    string lt = text.TrimStart();
                    if (afterGreeting && (lt.StartsWith("-") || lt.StartsWith("+") || lt.StartsWith("–")))
                    {
                        outp.Add(new KeyValuePair<string, string>("greeting_item", text));
                        continue;
                    }
                    afterGreeting = false;
                    if (LegalBasis.IsMatch(n)) role = "basis";
                    else if (Chapter.IsMatch(n) && text.Length <= 80) role = "chapter";
                    else if (Section.IsMatch(n) && text.Length <= 120) role = "section";
                    else if (Article.IsMatch(n)) role = "article";
                    else if (Roman.IsMatch(n) && text.Length <= 160) role = "roman";
                    else if (Regex.IsMatch(Marks.Replace(text, ""), @"^[-–\s]*\d{1,3}[-–\s]*$") && i == 0) role = "page_number";
                }
                outp.Add(new KeyValuePair<string, string>(role, text));
            }
            return outp;
        }

        // ------------------------------------------------------------------------------------------------
        // Dựng Word (thông số lấy từ kiểu văn bản – KieuVanBan.cs)
        // ------------------------------------------------------------------------------------------------
        static readonly Regex OrgHeader = new Regex(@"DANG\s*CONG\s*SAN\s*VIET\s*NAM|DOAN\s*TNCS\s*HO\s*CHI\s*MINH|THANH\s*NIEN\s*CONG\s*SAN\s*HO\s*CHI");

        /// <summary>Dòng tiêu đề «ĐẢNG CỘNG SẢN VIỆT NAM» / «ĐOÀN TNCS HỒ CHÍ MINH» (chỉ dòng đó, không phải câu có cụm này).</summary>
        static bool IsOrgHeader(string text)
        {
            string n = Norm(text);
            var m = OrgHeader.Match(n);
            return m.Success && n.Length - m.Length <= 6;
        }

        /// <summary>spacing null: giãn dòng của nội dung theo kiểu; số: giãn dòng theo lần (1.0 trong bảng tiêu đề, chữ ký).</summary>
        static DocPara Fmt(KieuVanBan k, DocPara p, string align = "both", bool indent = true, double before = 0, double? after = null,
                           double? spacing = null, double leftMm = 0)
        {
            p.Align = align; p.FirstLineMm = indent ? k.N("thut_dau_dong") : 0; p.LeftMm = leftMm; p.BeforePt = before;
            p.AfterPt = after ?? k.N("cach_sau");
            if (spacing == null && k.N("gian_dong_pt") > 0) p.LineExactPt = k.N("gian_dong_pt");
            else p.LineMultiple = spacing ?? k.N("gian_dong");
            p.WidowControl = true;
            return p;
        }

        static void Runs(KieuVanBan k, DocPara p, string text, double? size = null, bool bold = false, bool italic = false, bool underline = false)
        {
            int from = p.Runs.Count;
            DocxExport.AddInline(p, text, bold);
            foreach (var r in p.Runs.Skip(from))
            {
                r.SizePt = size ?? k.N("co_chu");
                r.Font = k.S("phong_chu");
                if (italic) r.Italic = true;
                if (underline) r.Underline = true;
            }
        }

        static DocPara ShortRule(List<object> container, double widthMm, double totalMm)
        {
            double side = Math.Max((totalMm - widthMm) / 2, 0);
            var p = new DocPara { LeftMm = side, RightMm = side, FirstLineMm = 0, BeforePt = 0, AfterPt = 4, LineSingleExact = true, BottomBorder = true };
            p.Runs.Add(new DocRun { Text = "", SizePt = 2 });
            container.Add(p);
            return p;
        }

        /// <summary>Dấu ngăn cách theo kiểu: «gach» đường kẻ ngắn, «*», «***», «-----» chữ ở giữa, «khong» không có.</summary>
        static void Separator(KieuVanBan k, List<object> container, string style, double widthMm, double totalMm, double size, bool bold)
        {
            if (style == "khong") return;
            if (style == "gach" || style.Length == 0) { ShortRule(container, widthMm, totalMm); return; }
            var p = new DocPara();
            container.Add(p);
            Fmt(k, p, "center", false, 0, 0, 1.0);
            p.Runs.Add(new DocRun { Text = style, SizePt = size, Bold = bold, Font = k.S("phong_chu") });   // không qua AddInline («***» là cú pháp in nghiêng)
        }

        static readonly object MeasureLock = new object();

        /// <summary>Chiều rộng (mm) của dòng chữ Times New Roman.</summary>
        static double TextMm(string text, double sizePt, bool bold)
        {
            text = Marks.Replace(text, "");
            try
            {
                lock (MeasureLock)
                    using (var bmp = new Bitmap(1, 1))
                    using (var g = Graphics.FromImage(bmp))
                    using (var font = new Font("Times New Roman", (float)sizePt, bold ? FontStyle.Bold : FontStyle.Regular, GraphicsUnit.Point))
                    {
                        g.PageUnit = GraphicsUnit.Point;
                        return g.MeasureString(text, font, int.MaxValue, StringFormat.GenericTypographic).Width * 25.4 / 72;
                    }
            }
            catch { return text.Length * sizePt * 0.6 * 25.4 / 72; }
        }

        static DocTable Borderless(double[] widths)
        {
            return new DocTable { Grid = false, WidthsMm = widths, ZeroCellMargins = true };
        }

        static DocPara CellPara(DocCell cell) { var p = new DocPara(); cell.Blocks.Add(p); return p; }

        /// <summary>Chữ phần đầu văn bản dùng để tự nhận biết kiểu (quốc hiệu/tiêu đề Đảng, Đoàn, tên cơ quan, số).</summary>
        public static string HeaderText(Header h)
        {
            return string.Join(" ", h.National.Concat(h.Agency).Concat(h.Number).ToArray());
        }

        static void AddHeader(DocxBuilder doc, Header h, KieuVanBan k)
        {
            double dau = k.N("dau_co");
            if (h.Stamp.Count > 0)
                Runs(k, Fmt(k, doc.AddParagraph(), "left", false, 0, 4, 1.0), string.Join(" – ", h.Stamp.ToArray()), 9, false, true);
            var agency = h.Agency.Count > 0 ? h.Agency : new List<string> { "" };
            int unit = 0;
            var units = new List<int>();
            for (int i = 0; i < agency.Count; i++)
            {
                if (i > 0 && !(Norm(agency[i]).StartsWith("VA ") || (agency[i].Length > 0 && char.IsLower(agency[i][0])))) unit++;
                units.Add(unit);
            }
            var style = units.Select(u => unit > 0 && u == 0 ? new KeyValuePair<double, bool>(k.N("co_quan_tren_co"), k.B("co_quan_tren_dam"))
                                                              : new KeyValuePair<double, bool>(dau, true)).ToList();
            var national = h.National.Count > 0 ? h.National : new List<string> { "" };
            var natStyle = national.Select(t => IsOrgHeader(t) ? k.N("tieu_de_to_chuc_co") : dau).ToList();
            double needRight = national.Select((t, i) => TextMm(t, natStyle[i], true)).Concat(h.Date.Select(t => TextMm(t, k.N("ngay_co"), false)))
                .DefaultIfEmpty(0).Max() + 3;
            double rightW = Math.Min(Math.Max(needRight, 95), 110), leftW = k.TextW - rightW;
            Func<List<KeyValuePair<double, bool>>, double> need = st =>
                agency.Select((t, i) => TextMm(t, st[i].Key, st[i].Value)).Concat(h.Number.Take(1).Select(t => TextMm(t, k.N("so_co"), false))).DefaultIfEmpty(0).Max() + 3;
            double needLeft = need(style);
            if (needLeft > leftW + 20)                       // tên cơ quan dài: cỡ 12 (Nghị định 30 cho phép 12–13)
            {
                style = style.Select(s => new KeyValuePair<double, bool>(Math.Min(12, s.Key), s.Value)).ToList();
                needLeft = need(style);
            }
            double shift = 0;
            if (needLeft > leftW) { shift = Math.Min(needLeft - leftW, 20); leftW += shift; }
            var t2 = Borderless(new[] { leftW, rightW });
            t2.IndentMm = -shift;
            var cAgency = new DocCell(); var cNat = new DocCell(); var cNum = new DocCell(); var cDate = new DocCell();
            t2.Rows.Add(new List<DocCell> { cAgency, cNat });
            t2.Rows.Add(new List<DocCell> { cNum, cDate });
            for (int i = 0; i < agency.Count; i++)
                Runs(k, Fmt(k, CellPara(cAgency), "center", false, 0, 0, 1.0), agency[i], style[i].Key, style[i].Value);
            if (h.Agency.Count > 0)
                Separator(k, cAgency.Blocks, k.S("ngan_cach_co_quan"), Math.Min(TextMm(agency[agency.Count - 1], dau, true) * 0.45, leftW * 0.5), leftW, dau, false);
            for (int i = 0; i < national.Count; i++)
            {
                string n = Norm(national[i]);
                Runs(k, Fmt(k, CellPara(cNat), "center", false, 0, 0, 1.0), national[i], natStyle[i], true, false, Motto.IsMatch(n) || IsOrgHeader(national[i]));
            }
            var number = h.Number.Count > 0 ? h.Number : new List<string> { "" };
            if (number.Count > 1 && !Subject.IsMatch(Norm(number[0]))) number = new List<string> { number[0], string.Join(" ", number.Skip(1).ToArray()) };
            else if (number.Count > 1) number = new List<string> { string.Join(" ", number.ToArray()) };
            for (int i = 0; i < number.Count; i++)
            {
                bool isSubject = Subject.IsMatch(Norm(number[i])) || i > 0;
                var p = Fmt(k, CellPara(cNum), "center", false, i == 0 ? 6 : 2, 0, 1.0);
                if (isSubject) Runs(k, p, number[i], k.N("trich_yeu_cv_co"), false, k.B("trich_yeu_cv_nghieng"));
                else Runs(k, p, number[i], k.N("so_co"));
            }
            var date = h.Date.Count > 0 ? h.Date : new List<string> { "" };
            for (int i = 0; i < date.Count; i++)
                Runs(k, Fmt(k, CellPara(cDate), "center", false, i == 0 ? 6 : 0, 0, 1.0), date[i], k.N("ngay_co"), false, k.B("ngay_nghieng"));
            doc.Blocks.Add(t2);
            Fmt(k, doc.AddParagraph(), "both", false, 0, 0, 1.0);
        }

        static void AddBody(DocxBuilder doc, List<KeyValuePair<string, string>> items, KieuVanBan k)
        {
            int ruleAfter = -1;
            for (int i = 0; i < items.Count; i++)
            {
                string role = items[i].Key, text = items[i].Value;
                if (role == "page_number") continue;
                if (role == "table")                             // các hàng bảng liền nhau, cùng số cột thành MỘT bảng
                {
                    Func<int, int, bool> same = (x, y) => items[x].Key == "table" && DocxExport.SplitRowCount(items[x].Value) == DocxExport.SplitRowCount(items[y].Value);
                    if (i > 0 && same(i - 1, i)) continue;
                    int j = i;
                    while (j < items.Count && same(j, i)) j++;
                    DocxExport.AddTable(doc, items.Skip(i).Take(j - i).Select(it => it.Value).ToList(), k.TextW, Math.Max(k.N("co_chu") - 1, 11));
                    continue;
                }
                var p = doc.AddParagraph();
                switch (role)
                {
                    case "title": Runs(k, Fmt(k, p, "center", false, 6, 0), text, k.N("ten_loai_co"), true); ruleAfter = i; break;
                    case "subtitle": Runs(k, Fmt(k, p, "center", false, 0, 0), text, k.N("trich_yeu_co"), true); ruleAfter = i; break;
                    case "subtitle_note": Runs(k, Fmt(k, p, "center", false, 0, 0), text, k.N("trich_yeu_co"), false, true); ruleAfter = i; break;
                    case "issuer":
                    case "heading": Runs(k, Fmt(k, p, "center", false, 6), text, null, true); break;
                    case "greeting": Runs(k, Fmt(k, p, "center", false, 6), text); break;
                    case "greeting_item": Runs(k, Fmt(k, p, "left", false, 0, 0, null, 45), text); break;
                    case "basis": Runs(k, Fmt(k, p), text, null, false, k.B("can_cu_nghieng")); break;
                    case "chapter":
                    case "section": Runs(k, Fmt(k, p, "center", false, 6), text, null, true); break;
                    case "article":
                        Fmt(k, p);
                        if (text.Length <= 160) Runs(k, p, text, null, true);
                        else
                        {
                            var m = Regex.Match(text, @"^\s*\S+\s+\S+?[.:]?\s");
                            string head = m.Success ? m.Value : "";
                            Runs(k, p, head, null, true);
                            Runs(k, p, text.Substring(head.Length));
                        }
                        break;
                    case "roman": Runs(k, Fmt(k, p), text, null, true); break;
                    default: Runs(k, Fmt(k, p), text); break;
                }
                if (ruleAfter == i && (i + 1 >= items.Count || !new[] { "subtitle", "subtitle_note", "title" }.Contains(items[i + 1].Key)))
                {
                    double width = Math.Min(Math.Max(TextMm(Marks.Replace(text, ""), k.N("trich_yeu_co"), true) * 0.4, 30), 60);
                    string sep = k.S("ngan_cach_trich_yeu");
                    Separator(k, doc.Blocks, sep, width, k.TextW, k.N("co_chu"), sep == "-----");
                    ruleAfter = -1;
                }
            }
        }

        static void AddSignature(DocxBuilder doc, Signature sig, KieuVanBan k)
        {
            double leftW = Math.Min(k.N("cot_noi_nhan"), k.TextW - 50);
            var t = Borderless(new[] { leftW, k.TextW - leftW });
            t.CantSplit = true;                                    // không tách khối chữ ký sang hai trang
            var left = new DocCell(); var right = new DocCell();
            t.Rows.Add(new List<DocCell> { left, right });
            var lefts = sig.Left.Count > 0 ? sig.Left : new List<string> { "" };
            for (int i = 0; i < lefts.Count; i++)
            {
                var p = Fmt(k, CellPara(left), "left", false, i == 0 ? 6 : 0, 0, 1.0);
                if (Recipients.IsMatch(Norm(lefts[i])))
                    Runs(k, p, lefts[i], k.N("noi_nhan_tieu_de_co"), k.B("noi_nhan_tieu_de_dam"), k.B("noi_nhan_tieu_de_nghieng"), k.B("noi_nhan_tieu_de_gach_chan"));
                else Runs(k, p, lefts[i], k.N("noi_nhan_co"));
            }
            var titles = sig.Titles.Count > 0 ? sig.Titles : new List<string> { "" };
            for (int i = 0; i < titles.Count; i++)
                Runs(k, Fmt(k, CellPara(right), "center", false, i == 0 ? 6 : 0, 0, 1.0), titles[i], k.N("ky_co"),
                     k.B("chuc_vu_dam") || Authority.IsMatch(Norm(titles[i])));
            if (sig.Name.Length > 0)
            {
                for (int i = 0; i < (int)k.N("dong_trong_chu_ky"); i++) Fmt(k, CellPara(right), "center", false, 0, 0, 1.0);
                Runs(k, Fmt(k, CellPara(right), "center", false, 12, 0, 1.0), sig.Name, k.N("ky_co"), true);
            }
            doc.Blocks.Add(t);
        }

        static DocSection PageSetup(KieuVanBan k)
        {
            string pos = k.S("so_trang");
            return new DocSection
            {
                PageWmm = 210, PageHmm = 297, TopMm = k.N("le_tren"), BottomMm = k.N("le_duoi"), LeftMm = k.N("le_trai"), RightMm = k.N("le_phai"),
                HeaderMm = 10, FooterMm = 10, PageNumbers = pos != "khong", PageNumberPos = pos, TitlePage = !k.B("so_trang_trang_dau"),
                PageNumberStart = 1, PageNumberSizePt = k.N("co_chu"), PageNumberFont = k.S("phong_chu"),
            };
        }

        /// <summary>kieu: id kiểu văn bản hoặc «tu_dong» (theo phần đầu từng văn bản). Mỗi văn bản (trang có khối
        /// tiêu đề) sang phần (section) mới: đánh số trang lại từ 1, lề theo kiểu của văn bản đó.</summary>
        public static string Build(IEnumerable<PageInput> pages, string outPath, string kieu = KieuStore.MacDinh)
        {
            var choose = KieuStore.Resolver(kieu);
            var parsed = pages.Select(pg => SplitPage(pg.Text ?? "", pg.Layout)).ToList();
            var first = parsed.Select(pp => pp.Header).FirstOrDefault(h => h != null);
            var k = choose(first != null ? HeaderText(first) : null);
            var doc = new DocxBuilder { NormalSizePt = k.N("co_chu"), NormalAfterPt = k.N("cach_sau"), FontName = k.S("phong_chu"), Section = PageSetup(k) };
            bool started = false, afterSignature = false;
            var pending = new List<KeyValuePair<string, string>>();
            Action flush = () => { AddBody(doc, pending, k); pending.Clear(); };
            foreach (var parts in parsed)
            {
                var items = Classify(parts.Body);
                if (parts.Header != null)
                {
                    if (started)                                               // văn bản mới: sang trang, đánh số lại
                    {
                        flush();
                        k = choose(HeaderText(parts.Header));
                        doc.NewSection(PageSetup(k));
                    }
                    AddHeader(doc, parts.Header, k);
                }
                else
                {
                    items = items.Where(it => it.Key != "page_number").ToList();
                    if (afterSignature) doc.AddPageBreak();                    // phụ lục sau chữ ký: sang trang mới
                    else if (pending.Count > 0 && items.Count > 0 && items[0].Key == "body")
                    {
                        var last = pending[pending.Count - 1];
                        string firstText = items[0].Value, lastClean = Marks.Replace(last.Value, "").TrimEnd(), firstClean = Marks.Replace(firstText, "");
                        if (last.Key == "body" && lastClean.Length > 0 && ".:;!?".IndexOf(lastClean[lastClean.Length - 1]) < 0
                            && firstClean.Length > 0 && char.IsLower(firstClean[0]))
                        {
                            pending[pending.Count - 1] = new KeyValuePair<string, string>(last.Key, last.Value.TrimEnd() + " " + firstText.TrimStart());
                            items = items.Skip(1).ToList();
                        }
                    }
                }
                pending.AddRange(items);
                if (parts.Signature != null) { flush(); AddSignature(doc, parts.Signature, k); }
                afterSignature = parts.Signature != null;
                started = true;
            }
            flush();
            doc.Save(outPath);
            return outPath;
        }
    }
}
