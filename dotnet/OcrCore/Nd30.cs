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
    /// tự tạo. Chỉ định dạng, không sửa nội dung (ngoại lệ theo cấu hình: xem nd30_docx.py). Sửa một bên thì sửa cả bên kia
    /// rồi chạy kiem_tra_dong_bo.py.</summary>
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
            "BANG KE", "BANG TONG HOP", "DU AN", "QUY TRINH", "NOI QUY", "DIEU LE", "GIAY BIEN NHAN", "GIAY DI DUONG",
        };
        static readonly Regex Title = new Regex(@"^(" + string.Join("|", DocTypes.Select(t => Regex.Escape(t.Trim())).ToArray()) + @")\b");
        static readonly Regex Greeting = new Regex(@"^KINH\s*G\w{0,3}\b");
        static readonly Regex LegalBasis = new Regex(@"^(CAN\s*CU|XET\s+DE\s+NGHI|THEO\s+DE\s+NGHI)\b");
        static readonly Regex Issues = new Regex(@"^(TONG GIAM DOC|GIAM DOC|HOI DONG|CHU TICH|TRUONG BAN)\b.*\bBAN HANH\b");      // «Tổng Giám đốc ban hành …» sau các căn cứ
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
                    if (LegalBasis.IsMatch(n) || outp.Count > 0 && outp[outp.Count - 1].Key == "basis" && Issues.IsMatch(n)) role = "basis";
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
        /// <summary>spacing null: đoạn nội dung, giãn dòng và cách trước đoạn theo kiểu; số: giãn dòng theo lần (1.0 trong bảng
        /// tiêu đề, chữ ký).</summary>
        static DocPara Fmt(KieuVanBan k, DocPara p, string align = "both", bool indent = true, double before = 0, double? after = null,
                           double? spacing = null, double leftMm = 0)
        {
            double multiple, exact;
            k.Spacing(out multiple, out exact);
            p.Align = align; p.FirstLineMm = indent ? k.N("thut_dau_dong_cm") * 10 : 0; p.LeftMm = leftMm;
            p.BeforePt = spacing == null ? Math.Max(before, k.N("cach_truoc")) : before;
            p.AfterPt = after ?? k.N("cach_sau");
            if (spacing == null && exact > 0) p.LineExactPt = exact;
            else p.LineMultiple = spacing ?? multiple;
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
            var p = new DocPara { LeftMm = side, RightMm = side, FirstLineMm = 0, BeforePt = 0, AfterPt = 4, LineSingleExact = true, BottomBorder = true, MarkSizePt = 2 };
            p.Runs.Add(new DocRun { Text = "", SizePt = 2 });
            container.Add(p);
            return p;
        }

        /// <summary>Dấu ngăn cách theo kiểu: «gach» đường kẻ ngắn (widthMm), «*», «***», «-----» chữ ở giữa, «khong» không có.</summary>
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

        /// <summary>Chữ trong cấu hình nếu dòng OCR là chính dòng đó (từ 60% số từ giống nhau, không kể dấu), không thì giữ nguyên.</summary>
        static string AsConfigured(string text, string target)
        {
            var have = new HashSet<string>(Py.Split(Norm(text)));
            var want = Py.Split(Norm(target));
            return want.Length > 0 && want.Count(w => have.Contains(w)) >= 0.6 * want.Length && have.Count <= want.Length + 2 ? target : text;
        }

        /// <summary>Ô phải của khối tiêu đề: (là tiêu ngữ?, chữ). Tắt «co_tieu_ngu» thì bỏ dòng tiêu ngữ; bật mà bản OCR chỉ đọc
        /// được dòng quốc hiệu thì thêm tiêu ngữ.</summary>
        static List<KeyValuePair<bool, string>> NationalLines(List<string> lines, KieuVanBan k)
        {
            string title = k.S("quoc_hieu_chu"), motto = k.S("tieu_ngu_chu");
            var o = new List<KeyValuePair<bool, string>>();
            int mottoAt = lines.FindIndex(x => Motto.IsMatch(Norm(x)));
            for (int i = 0; i < lines.Count; i++)
            {
                string text = lines[i];
                if (mottoAt >= 0 && i > mottoAt && Norm(text).Length <= 8) continue;      // nét gạch dưới tiêu ngữ bị đọc thành vài ký tự rác
                if (!Motto.IsMatch(Norm(text))) o.Add(new KeyValuePair<bool, string>(false, AsConfigured(text, title)));
                else if (k.B("co_tieu_ngu")) o.Add(new KeyValuePair<bool, string>(true, AsConfigured(text, motto)));
            }
            if (lines.Count == 1 && o.Count == 1 && k.B("co_tieu_ngu") && motto.Length > 0 && !o[0].Key && o[0].Value == title) o.Add(new KeyValuePair<bool, string>(true, motto));
            return o;
        }

        static readonly Regex Bullet = new Regex(@"^\s*[-–—−+•*]+\s*");

        /// <summary>Cột nơi nhận: (là dòng «Nơi nhận:»?, chữ) với chữ tiêu đề, dấu đầu dòng, dấu cuối mỗi mục theo kiểu. Mục có thể
        /// kéo dài nhiều dòng: dấu cuối đặt ở dòng cuối của mục, mục cuối cùng kết thúc bằng dấu chấm.</summary>
        static List<KeyValuePair<bool, string>> RecipientLines(List<string> lines, KieuVanBan k)
        {
            var o = new List<KeyValuePair<bool, string>>();
            var starts = new List<int>();
            foreach (string line in lines)
            {
                string text = line, n = Norm(text);
                if (Recipients.IsMatch(n)) { o.Add(new KeyValuePair<bool, string>(true, n == "NOI NHAN" ? k.S("noi_nhan_tieu_de_chu") : text)); continue; }
                if (Bullet.IsMatch(text)) { starts.Add(o.Count); text = k.S("noi_nhan_dau_dong") + " " + Bullet.Replace(text, ""); }
                o.Add(new KeyValuePair<bool, string>(false, text));
            }
            for (int j = 0; j < starts.Count; j++)
            {
                bool last = j + 1 == starts.Count;
                int end = (last ? o.Count : starts[j + 1]) - 1;
                string text = o[end].Value, tail = text.TrimEnd();
                if (o[end].Key || new[] { "...", "…", "/.", "./." }.Any(s => tail.EndsWith(s, StringComparison.Ordinal))) continue;
                o[end] = new KeyValuePair<bool, string>(false, Regex.Replace(text, @"[\s;,.:]+$", "") + (last ? "." : k.S("noi_nhan_ket_thuc")));
            }
            return o;
        }

        /// <summary>Cỡ chữ, đậm, nghiêng của một thành phần (các thông số ma_co, ma_dam, ma_nghieng).</summary>
        struct Look
        {
            public double Size; public bool Bold, Italic;
            public Look(KieuVanBan k, string ma) { Size = k.N(ma + "_co"); Bold = k.B(ma + "_dam"); Italic = k.B(ma + "_nghieng"); }
        }

        static void AddHeader(DocxBuilder doc, Header h, KieuVanBan k)
        {
            if (h.Stamp.Count > 0)
                Runs(k, Fmt(k, doc.AddParagraph(), "left", false, 0, 4, 1.0), string.Join(" – ", h.Stamp.ToArray()), 9, false, true);
            int upper;
            var agency = KieuStore.BreakAgency(h.Agency.ToList(), k.S("co_quan_tren_chu"), out upper);
            if (agency.Count == 0) agency.Add("");
            int unit = 0;
            var units = new List<int>();
            for (int i = 0; i < agency.Count; i++)
            {
                if (i > 0 && !(Norm(agency[i]).StartsWith("VA ") || (agency[i].Length > 0 && char.IsLower(agency[i][0])))) unit++;
                units.Add(unit);
            }
            var style = new List<Look>();
            for (int i = 0; i < agency.Count; i++)
            {
                bool parent = upper > 0 ? i < upper && upper < agency.Count : unit > 0 && units[i] == 0;
                if (k.B(parent ? "co_quan_tren_hoa" : "co_quan_hoa")) agency[i] = agency[i].ToUpperInvariant();
                style.Add(new Look(k, parent ? "co_quan_tren" : "co_quan"));
            }
            var national = NationalLines(h.National, k);
            if (national.Count == 0) national.Add(new KeyValuePair<bool, string>(false, ""));
            var natStyle = national.Select(t => new Look(k, t.Key ? "tieu_ngu" : "quoc_hieu")).ToList();
            Look dateStyle = new Look(k, "ngay"), numStyle = new Look(k, "so"), subjectStyle = new Look(k, "trich_yeu_cv");
            double needRight = national.Select((t, i) => TextMm(t.Value, natStyle[i].Size, natStyle[i].Bold)).Concat(h.Date.Select(t => TextMm(t, dateStyle.Size, dateStyle.Bold)))
                .DefaultIfEmpty(0).Max() + 3;
            double rightW = Math.Min(Math.Min(Math.Max(needRight, 95), 110), k.TextW * 0.65), leftW = k.TextW - rightW;
            Func<List<Look>, double> need = st =>
                agency.Select((t, i) => TextMm(t, st[i].Size, st[i].Bold)).Concat(h.Number.Take(1).Select(t => TextMm(t, numStyle.Size, numStyle.Bold))).DefaultIfEmpty(0).Max() + 3;
            double needLeft = need(style);
            if (needLeft > leftW + 20)                       // tên cơ quan dài: cỡ 12 (Nghị định 30 cho phép 12–13)
            {
                style = style.Select(s => { s.Size = Math.Min(12, s.Size); return s; }).ToList();
                needLeft = need(style);
            }
            if (needLeft > leftW)                            // cột phải chỉ giữ vừa đủ chữ
            {
                rightW = Math.Min(rightW, Math.Max(needRight, k.TextW - needLeft));
                leftW = k.TextW - rightW;
            }
            double shift = 0;
            if (needLeft > leftW) { shift = Math.Min(needLeft - leftW, 20); leftW += shift; }
            var t2 = Borderless(new[] { leftW, rightW });
            t2.IndentMm = -shift;
            var cAgency = new DocCell(); var cNat = new DocCell(); var cNum = new DocCell(); var cDate = new DocCell();
            t2.Rows.Add(new List<DocCell> { cAgency, cNat });
            t2.Rows.Add(new List<DocCell> { cNum, cDate });
            for (int i = 0; i < agency.Count; i++)
                Runs(k, Fmt(k, CellPara(cAgency), "center", false, 0, 0, 1.0), agency[i], style[i].Size, style[i].Bold, style[i].Italic);
            if (h.Agency.Count > 0)
            {
                var last = style[style.Count - 1];
                double nameW = TextMm(agency[agency.Count - 1], last.Size, last.Bold);
                string sep = k.S("ngan_cach_co_quan");
                if (sep == "gach_dai") Separator(k, cAgency.Blocks, "gach", Math.Min(nameW, leftW), leftW, k.N("co_quan_co"), false);
                else Separator(k, cAgency.Blocks, sep, Math.Min(nameW * 0.45, leftW * 0.5), leftW, k.N("co_quan_co"), false);
            }
            string line = k.S("ke_quoc_hieu");
            for (int i = 0; i < national.Count; i++)
                Runs(k, Fmt(k, CellPara(cNat), "center", false, 0, 0, 1.0), national[i].Value, natStyle[i].Size, natStyle[i].Bold, natStyle[i].Italic,
                     line == "gach_dai" && i == national.Count - 1);
            if (h.National.Count > 0 && line != "gach_dai")
            {
                var last = natStyle[natStyle.Count - 1];
                Separator(k, cNat.Blocks, line, Math.Min(TextMm(national[national.Count - 1].Value, last.Size, last.Bold) * 0.45, rightW * 0.5), rightW, last.Size, false);
            }
            var number = h.Number.Count > 0 ? h.Number : new List<string> { "" };
            if (number.Count > 1 && !Subject.IsMatch(Norm(number[0]))) number = new List<string> { number[0], string.Join(" ", number.Skip(1).ToArray()) };
            else if (number.Count > 1) number = new List<string> { string.Join(" ", number.ToArray()) };
            for (int i = 0; i < number.Count; i++)
            {
                var st = Subject.IsMatch(Norm(number[i])) || i > 0 ? subjectStyle : numStyle;
                Runs(k, Fmt(k, CellPara(cNum), "center", false, 6, 0, 1.0), number[i], st.Size, st.Bold, st.Italic);
            }
            var date = h.Date.Count > 0 ? h.Date : new List<string> { "" };
            for (int i = 0; i < date.Count; i++)
                Runs(k, Fmt(k, CellPara(cDate), "center", false, i == 0 ? 6 : 0, 0, 1.0), date[i], dateStyle.Size, dateStyle.Bold, dateStyle.Italic);
            doc.Blocks.Add(t2);
            Fmt(k, doc.AddParagraph(), "both", false, 0, 0, 1.0);
        }

        /// <summary>Điều, khoản có tiêu đề (một cụm từ, không kết thúc bằng dấu câu): in đậm cả dòng. Điều mà sau số là nội dung thì
        /// chỉ đậm «Điều N.».</summary>
        static bool IsHeadingText(string text)
        {
            string t = Marks.Replace(text, "").Trim();
            return t.Length > 0 && t.Length <= 160 && ".;,:".IndexOf(t[t.Length - 1]) < 0;
        }

        static readonly Regex Clause = new Regex(@"^[0-9]{1,2}\.\s+[^.;:!?]{2,80}$");

        /// <summary>Khoản có tiêu đề, vd «1. Phạm vi điều chỉnh»: ngắn, không có dấu câu; đoạn sau không phải phần chữ còn lại của nó.</summary>
        static bool IsClauseTitle(string text, string following)
        {
            string tail = Marks.Replace(following, "").Trim();
            return Clause.IsMatch(Marks.Replace(text, "").Trim()) && IsHeadingText(text) && !(tail.Length > 0 && char.IsLower(tail[0]) && !(tail.Length > 1 && tail[1] == ')'));
        }

        static bool IsTable(string role) { return role == "table" || role == "table_next"; }

        static void AddBody(DocxBuilder doc, List<KeyValuePair<string, string>> items, KieuVanBan k, bool nested)
        {
            int ruleAfter = -1;
            bool titled = items.Any(it => it.Key == "article" && IsHeadingText(it.Value));     // văn bản có Điều mang tiêu đề: khoản có tiêu đề cũng đậm
            for (int i = 0; i < items.Count; i++)
            {
                string role = items[i].Key, text = items[i].Value;
                if (role == "page_number") continue;
                if (IsTable(role))            // các hàng bảng liền nhau, cùng số cột thành MỘT bảng; bảng kéo sang trang sau được nối
                {
                    if (i > 0 && IsTable(items[i - 1].Key)) continue;
                    var blocks = new List<List<string>>();
                    for (int j = i; j < items.Count && IsTable(items[j].Key); j++)
                    {
                        var last = blocks.Count > 0 ? blocks[blocks.Count - 1] : null;
                        if (last == null || items[j].Key == "table_next" || DocxExport.SplitRowCount(items[j].Value) != DocxExport.SplitRowCount(last[last.Count - 1])) blocks.Add(last = new List<string>());
                        last.Add(items[j].Value);
                    }
                    var tables = new List<DocxExport.TableData>();
                    foreach (var t in blocks.Select(b => DocxExport.ReadTable(b, nested)).Where(t => t != null))
                        if (tables.Count == 0 || !DocxExport.JoinTable(tables[tables.Count - 1], t)) tables.Add(t);
                    foreach (var t in tables) DocxExport.DrawTable(doc, t, k.TextW, Math.Max(k.N("co_chu") - 1, 11), k.B("bang_giua"), k.B("bang_lap_tieu_de"));
                    continue;
                }
                var p = doc.AddParagraph();
                switch (role)
                {
                    case "title": Runs(k, Fmt(k, p, "center", false, 6, 0), text, k.N("ten_loai_co"), k.B("ten_loai_dam"), k.B("ten_loai_nghieng")); ruleAfter = i; break;
                    case "subtitle": Runs(k, Fmt(k, p, "center", false, 0, 0), text, k.N("trich_yeu_co"), k.B("trich_yeu_dam"), k.B("trich_yeu_nghieng")); ruleAfter = i; break;
                    case "subtitle_note": Runs(k, Fmt(k, p, "center", false, 0, 0), text, k.N("trich_yeu_co"), false, true); ruleAfter = i; break;
                    case "issuer":
                    case "heading": Runs(k, Fmt(k, p, "center", false, 6), text, null, true); break;
                    case "greeting":
                        if (i + 1 < items.Count && items[i + 1].Key == "greeting_item" && text.TrimEnd().EndsWith(":"))     // gửi nhiều nơi: gạch đầu dòng thẳng dưới dấu hai chấm
                            Fmt(k, p, "left", false, 6, null, null, Math.Max(45 - TextMm(text.Trim(), k.N("co_chu"), false), 0));
                        else Fmt(k, p, "center", false, 6);
                        Runs(k, p, text);
                        break;
                    case "greeting_item": Runs(k, Fmt(k, p, "left", false, 0, 0, null, 45), text); break;
                    case "basis": Runs(k, Fmt(k, p), text, null, false, k.B("can_cu_nghieng")); break;
                    case "chapter":
                    case "section": Runs(k, Fmt(k, p, "center", false, 6), text, null, true); break;
                    case "article":
                        Fmt(k, p);
                        if (IsHeadingText(text)) Runs(k, p, text, null, true);
                        else
                        {
                            var m = Regex.Match(text, @"^\s*\S+\s+\S+?[.:]?\s");
                            string head = m.Success ? m.Value : "";
                            Runs(k, p, head, null, true);
                            Runs(k, p, text.Substring(head.Length));
                        }
                        break;
                    case "roman": Runs(k, Fmt(k, p), text, null, true); break;
                    default: Runs(k, Fmt(k, p), text, null, titled && IsClauseTitle(text, i + 1 < items.Count ? items[i + 1].Value : "")); break;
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
            double leftW = Math.Max(Math.Min(k.N("cot_noi_nhan"), k.TextW - 50), 30);
            var t = Borderless(new[] { leftW, k.TextW - leftW });
            t.CantSplit = true;                                    // không tách khối chữ ký sang hai trang
            var left = new DocCell(); var right = new DocCell();
            t.Rows.Add(new List<DocCell> { left, right });
            var lefts = RecipientLines(sig.Left, k);
            if (lefts.Count == 0) lefts.Add(new KeyValuePair<bool, string>(false, ""));
            Look head = new Look(k, "noi_nhan_tieu_de"), item = new Look(k, "noi_nhan"), name = new Look(k, "ky");
            for (int i = 0; i < lefts.Count; i++)
            {
                var st = lefts[i].Key ? head : item;
                Runs(k, Fmt(k, CellPara(left), "left", false, i == 0 ? 6 : 0, 0, 1.0), lefts[i].Value, st.Size, st.Bold, st.Italic, lefts[i].Key && k.B("noi_nhan_tieu_de_gach_chan"));
            }
            var titles = sig.Titles.Count > 0 ? sig.Titles : new List<string> { "" };
            for (int i = 0; i < titles.Count; i++)
            {
                string ma = Authority.IsMatch(Norm(titles[i])) ? "quyen_han" : "chuc_vu";
                Runs(k, Fmt(k, CellPara(right), "center", false, i == 0 ? 6 : 0, 0, 1.0), titles[i], k.N("quyen_han_co"), k.B(ma + "_dam"), k.B(ma + "_nghieng"));
            }
            if (sig.Name.Length > 0)
            {
                for (int i = 0; i < (int)k.N("dong_trong_chu_ky"); i++) Fmt(k, CellPara(right), "center", false, 0, 0, 1.0).MarkSizePt = name.Size;
                Runs(k, Fmt(k, CellPara(right), "center", false, 0, 0, 1.0), sig.Name, name.Size, name.Bold, name.Italic);
            }
            doc.Blocks.Add(t);
        }

        static DocSection PageSetup(KieuVanBan k)
        {
            string pos = k.S("so_trang_vi_tri");
            return new DocSection
            {
                PageWmm = k.PageW, PageHmm = k.PageH, Landscape = k.Ngang, TopMm = k.N("le_tren"), BottomMm = k.N("le_duoi"), LeftMm = k.N("le_trai"), RightMm = k.N("le_phai"),
                GutterMm = k.N("le_gay"), HeaderMm = 10, FooterMm = 10, PageNumbers = pos != "khong", PageNumberFooter = pos == "cuoi", PageNumberRight = k.S("so_trang_can") == "phai",
                TitlePage = k.B("an_so_trang_dau"), PageNumberStart = 1, PageNumberSizePt = k.N("co_chu"), PageNumberFont = k.S("phong_chu"),
            };
        }

        /// <summary>kieu: id kiểu văn bản hoặc «tu_dong» (theo phần đầu từng văn bản). Mỗi văn bản (trang có khối
        /// tiêu đề) sang phần (section) mới: đánh số trang lại từ 1, lề theo kiểu của văn bản đó. nested = false: bảng con
        /// chung lưới với bảng ngoài (để xuất Excel).</summary>
        public static string Build(IEnumerable<PageInput> pages, string outPath, string kieu = KieuStore.MacDinh, bool nested = true)
        {
            return Build(pages, outPath, KieuStore.Resolver(kieu), nested);
        }

        public static string Build(IEnumerable<PageInput> pages, string outPath, Func<string, KieuVanBan> choose, bool nested = true)
        {
            var parsed = pages.Select(pg => SplitPage(pg.Text ?? "", pg.Layout)).ToList();
            var first = parsed.Select(pp => pp.Header).FirstOrDefault(h => h != null);
            var k = choose(first != null ? HeaderText(first) : null);
            var doc = new DocxBuilder { NormalSizePt = k.N("co_chu"), NormalAfterPt = k.N("cach_sau"), FontName = k.S("phong_chu"), FootnoteSizePt = k.N("co_chu_thich"), MirrorMargins = k.B("in_doi_xung"), Section = PageSetup(k) };
            bool started = false, afterSignature = false;
            var pending = new List<KeyValuePair<string, string>>();
            Action flush = () => { AddBody(doc, pending, k, nested); pending.Clear(); };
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
                if (pending.Count > 0 && items.Count > 0 && IsTable(pending[pending.Count - 1].Key) && items[0].Key == "table")
                    items[0] = new KeyValuePair<string, string>("table_next", items[0].Value);      // bảng ở đầu trang sau: có thể là phần tiếp của bảng cuối trang trước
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
