using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace OcrTiengViet
{
    /// <summary>File Word vừa dựng (Nd30.cs, DocxExport.cs) -> file Excel .xlsx: cả văn bản trên MỘT trang tính, đúng thứ tự và vị trí
    /// như trang giấy. Bản C# của xlsx_export.py (cách làm, đơn vị đo: xem ở đó). Hai bản phải ghi ra XML giống hệt nhau từ cùng
    /// một file Word; kiem_tra_dong_bo.py so từng phần.</summary>
    public static class XlsxExport
    {
        const string SheetName = "Văn bản";
        const int MaxText = 32767, MaxRow = 8000;
        static readonly Regex Grouped = new Regex(@"^([1-9][0-9]{0,2}(?:\.[0-9]{3})+)(?:,([0-9]{1,4}))?$");
        static readonly Regex GroupedEn = new Regex(@"^([1-9][0-9]{0,2}(?:,[0-9]{3}){2,})(?:\.([0-9]{1,4}))?$");
        static readonly Regex Decimal = new Regex(@"^(0|[1-9][0-9]{0,8}),([0-9]{1,2}|[0-9]{4})$");
        static readonly Regex Percent = new Regex(@"^([0-9]{1,4})(?:[.,]([0-9]{1,4}))?\s?%$");
        static readonly Regex Integer = new Regex(@"^(0|[1-9][0-9]{0,8})$");
        static readonly Regex MoneyUnit = new Regex(@"^(.*[0-9])\s?(đồng|đ|VNĐ|VND)$");
        static readonly Regex DateRe = new Regex(@"^([0-9]{1,2})/([0-9]{1,2})/([0-9]{4})$");

        /// <summary>Chữ trong ô -> {giá trị ghi vào XML, định dạng số của Excel}; null nếu là chữ.</summary>
        public static string[] ValueOf(string text)
        {
            string s = text.Trim(), unit = "";
            var m = MoneyUnit.Match(s);
            if (m.Success) { s = m.Groups[1].Value; unit = "\" " + m.Groups[2].Value + "\""; }
            string sign = "";
            if (s.Length > 2 && s[0] == '(' && s[s.Length - 1] == ')' && Grouped.IsMatch(s.Substring(1, s.Length - 2))) { s = s.Substring(1, s.Length - 2); sign = "-"; }
            else if (s.Length > 1 && "-–−".IndexOf(s[0]) >= 0) { s = s.Substring(1); sign = "-"; }
            m = Grouped.Match(s);
            if (!m.Success) m = GroupedEn.Match(s);
            if (m.Success)
            {
                string whole = Regex.Replace(m.Groups[1].Value, "[.,]", ""), frac = m.Groups[2].Value;
                if (whole.Length + frac.Length > 15) return null;
                return new[] { sign + whole + (frac.Length > 0 ? "." + frac : ""), "#,##0" + (frac.Length > 0 ? "." + new string('0', frac.Length) : "") + unit };
            }
            if (unit.Length > 0) return null;
            m = Decimal.Match(s);
            if (m.Success) return new[] { sign + m.Groups[1].Value + "." + m.Groups[2].Value, "0." + new string('0', m.Groups[2].Length) };
            m = Percent.Match(s);
            if (m.Success)
            {
                string frac = m.Groups[2].Value, digits = (m.Groups[1].Value + frac).PadLeft(frac.Length + 3, '0');
                int cut = digits.Length - frac.Length - 2;
                string whole = digits.Substring(0, cut).TrimStart('0');
                return new[] { sign + (whole.Length > 0 ? whole : "0") + "." + digits.Substring(cut), "0" + (frac.Length > 0 ? "." + new string('0', frac.Length) : "") + "%" };
            }
            m = Integer.Match(s);
            if (m.Success && !(sign.Length > 0 && s == "0")) return new[] { sign + s, "0" };
            m = DateRe.Match(s);
            if (sign.Length == 0 && m.Success)
            {
                int d = int.Parse(m.Groups[1].Value), mo = int.Parse(m.Groups[2].Value), y = int.Parse(m.Groups[3].Value);
                if (y >= 1901 && y <= 2199 && mo >= 1 && mo <= 12 && d >= 1 && d <= DateTime.DaysInMonth(y, mo))
                    return new[] { (new DateTime(y, mo, d) - new DateTime(1899, 12, 30)).Days.ToString(), "dd/mm/yyyy" };
            }
            return null;
        }

        // ---------------------------------------------------------------------------------------------- đọc file Word
        static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        sealed class Font
        {
            public string Name = "Times New Roman", Color = "";      // màu: "" | "green" | "yellow"
            public int Size = 22;                                    // nửa pt
            public bool Bold, Italic, Underline;
            public Font With(int? size = null, bool? bold = null, string color = null)
            {
                return new Font { Name = Name, Color = color ?? Color, Size = size ?? Size, Bold = bold ?? Bold, Italic = Italic, Underline = Underline };
            }
            public string Key { get { return Name + "|" + Size + "|" + Bold + "|" + Italic + "|" + Underline + "|" + Color; } }
        }

        sealed class Run { public string Text; public Font Font; public Run(string text, Font font) { Text = text; Font = font; } }

        sealed class Para
        {
            public List<Run> Runs;
            public string Align;                         // left | center | right | justify
            public int Left, Right, Space, Size;         // lề trái, phải; cách trước + sau; cỡ chữ của đoạn
            public bool Rule;                            // đường kẻ ngang ngắn
        }

        sealed class Cell { public int Col, Span; public string Merge; public List<Para> Paras; }

        sealed class Row { public bool Head; public List<Cell> Cells; }

        sealed class Table { public bool Framed, Center, Fixed; public int Indent; public List<int> Widths; public List<Row> Rows; public List<int> At; }

        sealed class Section { public int PageW, PageH, Top, Bottom, Left, Right, TextW; public List<object> Blocks; }     // Para | Table | "page"

        static string Get(XElement el, string path, string attr = "val")
        {
            foreach (string tag in path.Split('/')) el = el == null ? null : el.Element(W + tag);
            return el == null ? null : (string)el.Attribute(W + attr);
        }

        static string Some(string s) { return string.IsNullOrEmpty(s) ? null : s; }
        static int Num(XElement el, string path, string attr = "val", int none = 0) { string s = Some(Get(el, path, attr)); return s == null ? none : int.Parse(s); }

        static bool On(XElement rpr, string tag)
        {
            var el = rpr == null ? null : rpr.Element(W + tag);
            string v = el == null ? null : (string)el.Attribute(W + "val");
            return el != null && v != "0" && v != "false" && v != "none";
        }

        static Para ReadPara(XElement p, Font basis, out bool page, out XElement sect)
        {
            var ppr = p.Element(W + "pPr");
            string style = Get(ppr, "pStyle") ?? "";
            if (style.StartsWith("Heading", StringComparison.Ordinal))
            {
                string level = style.Substring(7);
                basis = basis.With(level == "1" ? 32 : level == "2" ? 30 : level == "3" ? 28 : 26, true);
            }
            var runs = new List<Run>();
            if (style == "ListBullet") runs.Add(new Run("• ", basis));
            page = false;
            foreach (var r in p.Elements(W + "r"))
            {
                var rpr = r.Element(W + "rPr");
                string mark = Get(rpr, "highlight");
                var font = new Font { Name = Some(Get(rpr, "rFonts", "ascii")) ?? basis.Name, Size = Num(rpr, "sz", "val", basis.Size), Bold = basis.Bold || On(rpr, "b"), Italic = On(rpr, "i"),
                                      Underline = On(rpr, "u"), Color = mark == "green" || mark == "yellow" ? mark : "" };
                var sb = new StringBuilder();
                foreach (var el in r.Elements())
                {
                    if (el.Name == W + "t") sb.Append(el.Value);
                    else if (el.Name == W + "tab") sb.Append("    ");
                    else if (el.Name == W + "br") { if ((string)el.Attribute(W + "type") == "page") page = true; else sb.Append('\n'); }
                }
                string text = sb.ToString();
                if (text.Length == 0) continue;
                if (runs.Count > 0 && runs[runs.Count - 1].Font.Key == font.Key) runs[runs.Count - 1].Text += text;
                else runs.Add(new Run(text, font));
            }
            string jc = Get(ppr, "jc");
            int size = runs.Count > 0 ? runs.Max(r => r.Font.Size) : Num(ppr, "rPr/sz", "val", basis.Size), first = Num(ppr, "ind", "firstLine");
            if (first > 0 && runs.Count > 0)                 // thụt dòng đầu: Excel không có, thay bằng dấu cách
            {
                int unit = CharWidth(' ', runs[0].Font);
                runs[0].Text = new string(' ', (first * 10 + unit / 2) / unit) + runs[0].Text;
            }
            sect = ppr == null ? null : ppr.Element(W + "sectPr");
            return new Para
            {
                Runs = runs, Align = jc == "both" ? "justify" : jc == "center" ? "center" : jc == "right" || jc == "end" ? "right" : "left",
                Left = Math.Max(Num(ppr, "ind", "left"), 0), Right = Math.Max(Num(ppr, "ind", "right"), 0),
                Space = Math.Min(Num(ppr, "spacing", "before"), 160) + Math.Min(Num(ppr, "spacing", "after"), 160), Rule = ppr != null && ppr.Element(W + "pBdr") != null, Size = size,
            };
        }

        static Para ReadPara(XElement p, Font basis) { bool page; XElement sect; return ReadPara(p, basis, out page, out sect); }

        static Table ReadTable(XElement t, Font basis)
        {
            var pr = t.Element(W + "tblPr");
            var rows = new List<Row>();
            foreach (var tr in t.Elements(W + "tr"))
            {
                var cells = new List<Cell>();
                int col = 0;
                foreach (var tc in tr.Elements(W + "tc"))
                {
                    var tcpr = tc.Element(W + "tcPr");
                    var el = tcpr == null ? null : tcpr.Element(W + "vMerge");
                    var cell = new Cell { Col = col, Span = Num(tcpr, "gridSpan", "val", 1), Merge = el == null ? "" : (string)el.Attribute(W + "val") == "restart" ? "restart" : "continue",
                                          Paras = tc.Elements(W + "p").Select(p => ReadPara(p, basis)).ToList() };
                    cells.Add(cell);
                    col += cell.Span;
                }
                var trpr = tr.Element(W + "trPr");
                rows.Add(new Row { Head = trpr != null && trpr.Element(W + "tblHeader") != null, Cells = cells });
            }
            return new Table { Framed = pr.Element(W + "tblBorders") == null, Center = Get(pr, "jc") == "center", Fixed = Get(pr, "tblLayout", "type") == "fixed", Indent = Num(pr, "tblInd", "w"),
                               Widths = t.Element(W + "tblGrid").Elements().Select(c => int.Parse(Some((string)c.Attribute(W + "w")) ?? "0")).ToList(), Rows = rows };
        }

        static XElement Part(ZipArchive z, string name)
        {
            using (var s = z.GetEntry(name).Open()) return XDocument.Load(s, LoadOptions.PreserveWhitespace).Root;
        }

        static List<Section> ReadDocx(string path)
        {
            XElement body, styles;
            using (var f = File.OpenRead(path))
            using (var z = new ZipArchive(f, ZipArchiveMode.Read))
            {
                body = Part(z, "word/document.xml").Element(W + "body");
                styles = Part(z, "word/styles.xml");
            }
            var normal = styles.Elements(W + "style").FirstOrDefault(s => (string)s.Attribute(W + "styleId") == "Normal");
            var basis = new Font { Name = Some(Get(normal, "rPr/rFonts", "ascii")) ?? Some(Get(styles, "docDefaults/rPrDefault/rPr/rFonts", "ascii")) ?? "Times New Roman",
                                   Size = Num(normal, "rPr/sz", "val", Num(styles, "docDefaults/rPrDefault/rPr/sz", "val", 26)) };
            var sections = new List<Section>();
            var blocks = new List<object>();
            Action<XElement> end = sect =>
            {
                var s = new Section { PageW = Num(sect, "pgSz", "w"), PageH = Num(sect, "pgSz", "h"), Top = Num(sect, "pgMar", "top"), Bottom = Num(sect, "pgMar", "bottom"),
                                      Left = Num(sect, "pgMar", "left") + Num(sect, "pgMar", "gutter"), Right = Num(sect, "pgMar", "right"), Blocks = blocks };
                s.TextW = s.PageW - s.Left - s.Right;
                sections.Add(s);
                blocks = new List<object>();
            };
            foreach (var el in body.Elements())
            {
                if (el.Name == W + "tbl") blocks.Add(ReadTable(el, basis));
                else if (el.Name == W + "sectPr") end(el);
                else if (el.Name == W + "p")
                {
                    bool page;
                    XElement sect;
                    var para = ReadPara(el, basis, out page, out sect);
                    if (sect != null) end(sect);
                    else blocks.Add(page ? (object)"page" : para);
                }
            }
            return sections;
        }

        // ---------------------------------------------------------------------------------------------- đo chữ
        static readonly int[] RegularW = {
            25, 33, 41, 50, 50, 83, 78, 18, 33, 33, 50, 56, 25, 33, 25, 28, 50, 50, 50, 50, 50, 50, 50, 50, 50, 50, 28, 28, 56, 56, 56, 44, 92, 72, 67, 67, 72, 61,
            56, 72, 72, 33, 39, 72, 61, 89, 72, 72, 56, 72, 67, 56, 61, 72, 72, 94, 72, 72, 61, 33, 28, 33, 47, 50, 33, 44, 50, 44, 50, 44, 33, 50, 50, 28, 28, 50,
            28, 78, 50, 50, 50, 50, 33, 39, 28, 50, 50, 72, 50, 50, 44, 48, 20, 48, 54,
        };
        static readonly int[] BoldW = {
            25, 33, 56, 50, 50, 100, 83, 28, 33, 33, 50, 57, 25, 33, 25, 28, 50, 50, 50, 50, 50, 50, 50, 50, 50, 50, 33, 33, 57, 57, 57, 50, 93, 72, 67, 72, 72, 67,
            61, 78, 78, 39, 50, 78, 67, 94, 72, 78, 61, 78, 72, 56, 67, 72, 72, 100, 72, 72, 67, 33, 28, 33, 58, 50, 33, 50, 56, 44, 56, 44, 33, 50, 56, 28, 33, 56,
            28, 83, 56, 50, 56, 56, 44, 39, 33, 56, 50, 72, 50, 50, 44, 39, 22, 39, 52,
        };

        /// <summary>Bề rộng một ký tự, đơn vị 1/10 twip.</summary>
        static int CharWidth(char ch, Font font)
        {
            int n = ch;
            if (char.IsLowSurrogate(ch)) return 0;
            if (n > 126 && !char.IsHighSurrogate(ch))
            {
                int k = "đĐưƯ…—".IndexOf(ch);
                n = k >= 0 ? new[] { 100, 68, 119, 87, 87, 87 }[k] : ch.ToString().Normalize(NormalizationForm.FormD)[0];
            }
            return (font.Bold ? BoldW : RegularW)[n >= 32 && n <= 126 ? n - 32 : 16] * font.Size;
        }

        static int Width(List<Run> runs)
        {
            int best = 0, x = 0;
            foreach (var r in runs)
                foreach (char ch in r.Text) { x = ch == '\n' ? 0 : x + CharWidth(ch, r.Font); best = Math.Max(best, x); }
            return best / 10;
        }

        static int LinesNeeded(List<Run> runs, int width)
        {
            int avail = Math.Max(width - 90, 100) * 94 / 10, lines = 1, x = 0, word = 0;
            foreach (var r in runs)
                foreach (char ch in r.Text)
                {
                    if (ch == '\n') { lines++; x = word = 0; }
                    else if (ch == ' ') { x += word + CharWidth(ch, r.Font); word = 0; }
                    else
                    {
                        word += CharWidth(ch, r.Font);
                        if (x + word > avail && x > 0) { lines++; x = 0; }
                        while (word > avail) { lines++; word -= avail; }
                    }
                }
            return lines;
        }

        static bool Fits(Para p, int width) { return Width(p.Runs) * 100L <= (width - p.Left - 90) * 115L && !p.Runs.Any(r => r.Text.Contains("\n")); }

        static int Height(Para p, int width, bool side = false)
        {
            return p.Rule ? 160 : (side && Fits(p, width) ? 1 : LinesNeeded(p.Runs, width - p.Left)) * p.Size * 133 / 10 + p.Space;
        }

        // ---------------------------------------------------------------------------------------------- lưới cột chung
        static List<Run> Flat(List<Para> paras)
        {
            var o = new List<Run>();
            foreach (var p in paras)
            {
                if (o.Count > 0 && p.Runs.Count > 0) o.Add(new Run("\n", p.Runs[0].Font));
                o.AddRange(p.Runs);
            }
            return o;
        }

        static string[] Number(Cell c)
        {
            string text = string.Concat(Flat(c.Paras).Select(r => r.Text)).Trim();
            return text.Length > 0 ? ValueOf(text) : null;
        }

        static List<int> Edges(Table t, int textW)
        {
            var widths = t.Widths.ToArray();
            if (!t.Fixed)
            {
                for (int i = 0; i < widths.Length; i++) widths[i] = 567;
                foreach (var c in t.Rows.SelectMany(r => r.Cells).Where(c => c.Span == 1)) widths[c.Col] = Math.Min(Math.Max(widths[c.Col], Width(Flat(c.Paras)) * 21 / 20 + 200), 5000);
                int total = widths.Sum();
                if (total > textW) widths = widths.Select(w => Math.Max(w * textW / total, 200)).ToArray();
            }
            int x = t.Center ? Math.Max((textW - widths.Sum()) / 2, 0) : t.Indent;
            var o = new List<int> { Math.Max(x, 0) };
            foreach (int w in widths) { x += w; o.Add(Math.Max(x, o[o.Count - 1] + 100)); }
            return o;
        }

        static int Snap(List<int> grid, int x, int after, int near, Func<int, bool> ok = null)
        {
            foreach (int g in grid.Where(g => g > after && Math.Abs(g - x) <= near).OrderBy(g => Math.Abs(g - x)).ThenBy(g => g).ToList())
                if (ok == null || ok(g)) return g;
            x = Math.Max(x, after + 100);
            if (!grid.Contains(x)) grid.Add(x);
            return x;
        }

        static List<int> Layout(List<Section> sections, Dictionary<int, int> right)
        {
            var grid = new List<int> { 0 };
            var tables = sections.SelectMany(s => s.Blocks.OfType<Table>().Select(t => new KeyValuePair<Table, int>(t, s.TextW)))
                .OrderBy(x => x.Key.Framed ? 0 : 1).ThenBy(x => x.Key.Framed ? -x.Key.Rows.Count : 0).ToList();
            foreach (var x in tables.Where(x => x.Key.Framed))
            {
                var at = new List<int>();
                int old = 0;
                foreach (int e in Edges(x.Key, x.Value))
                {
                    int before = old, last = at.Count > 0 ? at[at.Count - 1] : -1;
                    at.Add(at.Count > 0 ? Snap(grid, e, last, 200, g => (g - last) * 5 >= (e - before) * 4) : Snap(grid, e, -1, 300));
                    old = e;
                }
                x.Key.At = at;
            }
            foreach (var s in sections) if (!right.ContainsKey(s.TextW)) right[s.TextW] = Snap(grid, s.TextW, 0, 300);
            foreach (var x in tables.Where(x => !x.Key.Framed))
            {
                var t = x.Key;
                int end = right[x.Value], mid = Math.Min(Edges(t, x.Value)[1], end - 100);
                Func<int, int> need = at => t.Rows.SelectMany(r => r.Cells).Sum(c => c.Paras.Sum(p => Height(p, c.Col == 0 ? at : end - at, true)));
                if (t.Indent < 0)
                {
                    var w = t.Rows[0].Cells.Take(2).Select(c => c.Paras.Where(p => !p.Rule).Select(p => Width(p.Runs)).Concat(new[] { 1 }).Max()).ToList();
                    mid = end * w[0] / (w[0] + w[1]);
                }
                int limit = need(mid);
                t.At = new List<int> { 0, Snap(grid, mid, 0, 900, g => g < end && need(g) <= limit), end };
            }
            grid.Sort();
            return grid;
        }

        // ---------------------------------------------------------------------------------------------- ghi .xlsx
        const string Ns = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"", Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

        static string Esc(string s) { return s.Replace("&", "&amp;").Replace(">", "&gt;").Replace("<", "&lt;"); }
        static string Attr(string s) { return Esc(s).Replace("\"", "&quot;"); }
        static string Hundredths(int n) { return n / 100 + "." + (n % 100).ToString("00"); }

        static string Col(int i)
        {
            string s = "";
            for (i++; i > 0; i = (i - 1) / 26) s = (char)(65 + (i - 1) % 26) + s;
            return s;
        }

        static string FontXml(Font f, string nameTag)
        {
            return (f.Bold ? "<b/>" : "") + (f.Italic ? "<i/>" : "") + (f.Underline ? "<u/>" : "") + "<sz val=\"" + f.Size / 2 + (f.Size % 2 == 1 ? ".5" : "") + "\"/><color rgb=\""
                + (f.Color == "green" ? "FF00803C" : f.Color == "yellow" ? "FFC55A11" : "FF000000") + "\"/><" + nameTag + " val=\"" + Attr(f.Name) + "\"/><family val=\"1\"/>";
        }

        sealed class Look { public string Fmt = "General", Fill = "", H = "", V = "center"; public bool Border; public int Indent; }

        /// <summary>Trang tính đang dựng: hàng, ô gộp, kiểu ô (đánh số theo thứ tự gặp).</summary>
        sealed class Sheet
        {
            readonly List<int> grid;
            public readonly List<int> Widths, Heights = new List<int>(), Breaks = new List<int>();
            public readonly List<Font> Fonts = new List<Font>();
            readonly List<SortedDictionary<int, string>> cells = new List<SortedDictionary<int, string>>();
            readonly List<string> merges = new List<string>(), styleKeys = new List<string>(), fontKeys = new List<string>();
            readonly List<KeyValuePair<Look, int>> styles = new List<KeyValuePair<Look, int>>();

            public Sheet(List<int> grid)
            {
                this.grid = grid;
                Widths = grid.Skip(1).Select((b, i) => b - grid[i]).ToList();
                Style(new Font(), new Look { V = "" });
            }

            /// <summary>Hai mép -> {cột đầu, cột sau cột cuối, bề rộng}.</summary>
            public int[] Span(int a, int b)
            {
                int i = grid.IndexOf(a), j = grid.IndexOf(b);
                return new[] { i, j, Widths.Skip(i).Take(j - i).Sum() };
            }

            public int Row(int height)
            {
                Heights.Add(Math.Min(height, MaxRow));
                cells.Add(new SortedDictionary<int, string>());
                return Heights.Count - 1;
            }

            int Style(Font font, Look k)
            {
                int f = fontKeys.IndexOf(font.Key);
                if (f < 0) { f = Fonts.Count; Fonts.Add(font); fontKeys.Add(font.Key); }
                string key = k.Fmt + "|" + f + "|" + k.Fill + "|" + k.Border + "|" + k.H + "|" + k.V + "|" + k.Indent;
                int i = styleKeys.IndexOf(key);
                if (i >= 0) return i;
                styleKeys.Add(key);
                styles.Add(new KeyValuePair<Look, int>(k, f));
                return styles.Count - 1;
            }

            /// <summary>Ghi ô gộp rows hàng x (j - i) cột, từ hàng r, cột i.</summary>
            public void Put(int r, int rows, int i, int j, List<Run> runs, Look look, string number = null)
            {
                int sid = Style(runs.Count > 0 ? runs[0].Font : Fonts[0], look), left = MaxText;
                var cut = new List<Run>();
                foreach (var run in runs)
                {
                    if (left > 0) cut.Add(new Run(run.Text.Length > left ? run.Text.Substring(0, left) : run.Text, run.Font));
                    left -= run.Text.Length;
                }
                string at = Col(i) + (r + 1), xml = "<c r=\"" + at + "\" s=\"" + sid + "\"";
                if (number != null) xml += "><v>" + number + "</v></c>";
                else if (cut.Count == 0) xml += "/>";
                else if (cut.Count == 1) xml += " t=\"inlineStr\"><is><t xml:space=\"preserve\">" + Esc(cut[0].Text) + "</t></is></c>";
                else xml += " t=\"inlineStr\"><is>" + string.Concat(cut.Select(x => "<r><rPr>" + FontXml(x.Font, "rFont") + "</rPr><t xml:space=\"preserve\">" + Esc(x.Text) + "</t></r>")) + "</is></c>";
                if (look.Border)
                    for (int rr = r; rr < r + rows; rr++)
                        for (int cc = i; cc < j; cc++) cells[rr][cc] = "<c r=\"" + Col(cc) + (rr + 1) + "\" s=\"" + sid + "\"/>";
                cells[r][i] = xml;
                if (rows > 1 || j - i > 1) merges.Add(at + ":" + Col(j - 1) + (r + rows));
            }

            public string StylesXml()
            {
                var fmts = styles.Select(k => k.Key.Fmt).Where(f => f != "General").Distinct().ToList();
                var sb = new StringBuilder(Head + "<styleSheet " + Ns + ">");
                if (fmts.Count > 0) sb.Append("<numFmts count=\"" + fmts.Count + "\">" + string.Concat(fmts.Select((f, i) => "<numFmt numFmtId=\"" + (164 + i) + "\" formatCode=\"" + Attr(f) + "\"/>")) + "</numFmts>");
                sb.Append("<fonts count=\"" + Fonts.Count + "\">" + string.Concat(Fonts.Select(f => "<font>" + FontXml(f, "name") + "</font>")) + "</fonts>");
                sb.Append("<fills count=\"4\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill>" + string.Concat(
                    new[] { "FFC6EFCE", "FFFFF2AB" }.Select(c => "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"" + c + "\"/><bgColor indexed=\"64\"/></patternFill></fill>")) + "</fills>");
                sb.Append("<borders count=\"2\"><border><left/><right/><top/><bottom/><diagonal/></border><border>" + string.Concat(
                    new[] { "left", "right", "top", "bottom" }.Select(s => "<" + s + " style=\"thin\"><color rgb=\"FF000000\"/></" + s + ">")) + "<diagonal/></border></borders>");
                sb.Append("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"" + styles.Count + "\">");
                foreach (var s in styles)
                {
                    var k = s.Key;
                    string align = (k.H.Length > 0 ? " horizontal=\"" + k.H.Replace("-fit", "") + "\"" : "") + (k.V.Length > 0 ? " vertical=\"" + k.V + "\"" : "")
                        + (k.H.EndsWith("-fit", StringComparison.Ordinal) ? " shrinkToFit=\"1\"" : " wrapText=\"1\"") + (k.Indent > 0 ? " indent=\"" + k.Indent + "\"" : "");
                    sb.Append("<xf numFmtId=\"" + (k.Fmt == "General" ? 0 : 164 + fmts.IndexOf(k.Fmt)) + "\" fontId=\"" + s.Value + "\" fillId=\"" + (k.Fill == "green" ? 2 : k.Fill == "yellow" ? 3 : 0)
                        + "\" borderId=\"" + (k.Border ? 1 : 0) + "\" xfId=\"0\" applyNumberFormat=\"1\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment" + align + "/></xf>");
                }
                return sb.Append("</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>").ToString();
            }

            public string Xml(Section page)
            {
                while (cells.Count > 0 && cells[cells.Count - 1].Count == 0) cells.RemoveAt(cells.Count - 1);
                var sb = new StringBuilder(Head + "<worksheet " + Ns + "><sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr><sheetViews><sheetView showGridLines=\"0\" tabSelected=\"1\" workbookViewId=\"0\"/></sheetViews>"
                    + "<sheetFormatPr defaultRowHeight=\"15\"/><cols>");
                for (int i = 0; i < Widths.Count; i++) sb.Append("<col min=\"" + (i + 1) + "\" max=\"" + (i + 1) + "\" width=\"" + Hundredths(Widths[i] * 100 / 105) + "\" customWidth=\"1\"/>");
                sb.Append("</cols><sheetData>");
                for (int r = 0; r < cells.Count; r++)
                {
                    sb.Append("<row r=\"" + (r + 1) + "\" ht=\"" + Hundredths(Heights[r] * 5) + "\" customHeight=\"1\">");
                    foreach (string c in cells[r].Values) sb.Append(c);
                    sb.Append("</row>");
                }
                sb.Append("</sheetData>");
                if (merges.Count > 0)
                {
                    sb.Append("<mergeCells count=\"" + merges.Count + "\">");
                    foreach (string m in merges) sb.Append("<mergeCell ref=\"" + m + "\"/>");
                    sb.Append("</mergeCells>");
                }
                int small = Math.Min(page.PageW, page.PageH);
                Func<int, string> inch = v => Hundredths(v * 100 / 1440);
                sb.Append("<pageMargins left=\"" + inch(page.Left) + "\" right=\"" + inch(page.Right) + "\" top=\"" + inch(page.Top) + "\" bottom=\"" + inch(page.Bottom) + "\" header=\"0.3\" footer=\"0.3\"/>"
                    + "<pageSetup paperSize=\"" + (small > 14000 ? 8 : small < 10000 ? 11 : 9) + "\" fitToWidth=\"1\" fitToHeight=\"0\" orientation=\"" + (page.PageW > page.PageH ? "landscape" : "portrait") + "\"/>");
                var breaks = Breaks.Where(b => b > 0 && b < cells.Count).Distinct().OrderBy(b => b).ToList();
                if (breaks.Count > 0)
                    sb.Append("<rowBreaks count=\"" + breaks.Count + "\" manualBreakCount=\"" + breaks.Count + "\">" + string.Concat(breaks.Select(b => "<brk id=\"" + b + "\" max=\"16383\" man=\"1\"/>")) + "</rowBreaks>");
                return sb.Append("</worksheet>").ToString();
            }
        }

        static void PutPara(Sheet sh, Para p, int r, int rows, int[] at, bool side = false)
        {
            int width = at[2];
            string v = side ? "top" : "center";
            if (p.Rule)                                      // đường kẻ ngắn: dãy gạch dưới cỡ 6 ở giữa
            {
                var font = sh.Fonts[0].With(12);
                string line = new string('_', Math.Max((width - p.Left - p.Right) * 10 / CharWidth('_', font), 1));
                sh.Put(r, 1, at[0], at[1], new List<Run> { new Run(line, font) }, new Look { H = "center-fit", V = v });
                return;
            }
            if (p.Runs.Count == 0) return;
            bool one = p.Align != "justify" && ((side && Fits(p, width)) || LinesNeeded(p.Runs, width - p.Left) == 1);
            sh.Put(r, rows, at[0], at[1], p.Runs, new Look { H = p.Align + (one ? "-fit" : ""), V = v, Indent = p.Align == "left" || p.Align == "justify" ? (p.Left + 67) / 135 : 0 });
        }

        sealed class Place { public int Row, Col, Rows, Height; public List<Run> Runs; }

        /// <summary>Bảng kẻ khung: mỗi hàng của bảng là một hàng Excel (nhiều hàng gộp lại nếu cao quá mức Excel cho).</summary>
        static void PutTable(Sheet sh, Table t)
        {
            var need = t.Rows.Select(r => 379).ToArray();
            var places = new Dictionary<Cell, Place>();
            var order = new List<Place>();
            Func<int, int, bool> continues = (r, col) => r < t.Rows.Count && t.Rows[r].Cells.Any(c => c.Col == col && c.Merge == "continue");
            for (int r = 0; r < t.Rows.Count; r++)
                foreach (var c in t.Rows[r].Cells.Where(c => c.Merge != "continue"))
                {
                    int n = 1;
                    while (c.Merge.Length > 0 && continues(r + n, c.Col)) n++;
                    var runs = Flat(c.Paras);
                    var x = new Place { Row = r, Col = c.Col, Rows = n, Runs = runs,
                                        Height = LinesNeeded(runs, sh.Span(t.At[c.Col], t.At[c.Col + c.Span])[2]) * runs.Select(u => u.Font.Size).Concat(new[] { 24 }).Max() * 133 / 10 + 60 };
                    places[c] = x;
                    order.Add(x);
                    if (n == 1) need[r] = Math.Max(need[r], x.Height);
                }
            foreach (var x in order) need[x.Row + x.Rows - 1] += Math.Max(x.Height - need.Skip(x.Row).Take(x.Rows).Sum(), 0);     // ô gộp nhiều hàng thiếu chỗ: hàng cuối cao thêm
            var start = new List<int>();
            foreach (int h in need)
            {
                int k = (h + MaxRow - 1) / MaxRow;
                start.Add(sh.Heights.Count);
                for (int i = 0; i < k; i++) sh.Row((h + k - 1) / k);
            }
            start.Add(sh.Heights.Count);
            for (int r = 0; r < t.Rows.Count; r++)
                foreach (var c in t.Rows[r].Cells)
                {
                    Place x;
                    if (!places.TryGetValue(c, out x))
                    {
                        if (order.Any(q => q.Col == c.Col && q.Row < r && r < q.Row + q.Rows)) continue;
                        x = new Place { Row = r, Col = c.Col, Rows = 1, Runs = new List<Run>() };          // «^^» lẻ: ô trống
                        order.Add(x);
                    }
                    var at = sh.Span(t.At[c.Col], t.At[c.Col + c.Span]);
                    var runs = x.Runs.Select(u => new Run(u.Text, u.Font.With(color: ""))).ToList();
                    if (runs.Select(u => u.Font.Key).Distinct().Count() == 1) runs = new List<Run> { new Run(string.Concat(runs.Select(u => u.Text)), runs[0].Font) };
                    var val = Number(c);
                    bool head = t.Rows[r].Head || (r == 0 && runs.Count > 0 && runs.All(u => u.Font.Bold));
                    string align = c.Paras.Count > 0 ? c.Paras[0].Align : "left";
                    sh.Put(start[r], start[r + x.Rows] - start[r], at[0], at[1], runs, new Look
                    {
                        Fmt = val != null ? val[1] : "General", Fill = x.Runs.Any(u => u.Font.Color == "yellow") ? "yellow" : x.Runs.Any(u => u.Font.Color == "green") ? "green" : "", Border = true,
                        V = start[r + x.Rows] - start[r] > x.Rows ? "top" : "center",           // ô dài quá một hàng Excel: chữ bắt đầu từ trên
                        H = head || (val != null && c.Col == 0 && val[1] == "0") ? "center" : align != "left" ? align : val != null ? "" : "left",      // cột đầu: số thứ tự
                    }, val != null ? val[0] : null);
                }
        }

        /// <summary>Căn chỉnh theo kiểu văn bản như «Word căn chỉnh» rồi trải ra một trang tính. Trả về số bảng kẻ khung.</summary>
        public static int Build(OcrJob job, string outPath, string kieu = KieuStore.TuDong)
        {
            string docx = Path.Combine(Path.GetTempPath(), "ocr_excel_" + Guid.NewGuid().ToString("N") + ".docx");
            try
            {
                OcrPipeline.BuildNd30(job, docx, kieu, false);
                return FromDocx(docx, outPath);
            }
            finally { try { File.Delete(docx); } catch (IOException) { } }
        }

        public static int FromDocx(string docxPath, string outPath)
        {
            var sections = ReadDocx(docxPath);
            var right = new Dictionary<int, int>();
            var sh = new Sheet(Layout(sections, right));
            var tables = sections.SelectMany(s => s.Blocks.OfType<Table>()).Where(t => t.Framed).ToList();
            foreach (var t in tables)                        // số, ngày không xuống dòng được: cột hẹp thì Excel hiện ####
                foreach (var c in t.Rows.SelectMany(r => r.Cells).Where(c => c.Merge != "continue" && Number(c) != null))
                {
                    var at = sh.Span(t.At[c.Col], t.At[c.Col + c.Span]);
                    sh.Widths[at[1] - 1] += Math.Max(Width(Flat(c.Paras)) * 21 / 20 + 200 - at[2], 0);
                }
            for (int n = 0; n < sections.Count; n++)
            {
                var s = sections[n];
                if (n > 0) sh.Breaks.Add(sh.Heights.Count);
                foreach (object b in s.Blocks)
                {
                    var p = b as Para;
                    var t = b as Table;
                    if (p != null)
                    {
                        var at = sh.Span(0, right[s.TextW]);
                        int h = Height(p, at[2]), k = (h + MaxRow - 1) / MaxRow, r = sh.Heights.Count;
                        for (int i = 0; i < k; i++) sh.Row((h + k - 1) / k);
                        PutPara(sh, p, r, k, at);
                    }
                    else if (t == null) sh.Breaks.Add(sh.Heights.Count);
                    else if (t.Framed) PutTable(sh, t);
                    else
                        foreach (var row in t.Rows)          // khối tiêu đề, chữ ký: mỗi đoạn một hàng, hai cột song song
                            for (int k = 0; k < row.Cells.Max(c => c.Paras.Count); k++)
                            {
                                var todo = row.Cells.Where(c => k < c.Paras.Count).Select(c => new KeyValuePair<Para, int[]>(c.Paras[k], sh.Span(t.At[c.Col], t.At[c.Col + c.Span]))).ToList();
                                int r = sh.Row(todo.Max(x => Height(x.Key, x.Value[2], true)));
                                foreach (var x in todo) PutPara(sh, x.Key, r, 1, x.Value, true);
                            }
                }
            }
            string sheet = sh.Xml(sections[0]);

            const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", ct = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(outPath)));
            using (var pkg = Package.Open(outPath, FileMode.Create))
            {
                Action<string, string, string> add = (name, type, xml) =>
                {
                    using (var s = pkg.CreatePart(new Uri(name, UriKind.Relative), type, CompressionOption.Normal).GetStream(FileMode.Create))
                    {
                        byte[] b = new UTF8Encoding(false).GetBytes(xml);
                        s.Write(b, 0, b.Length);
                    }
                };
                add("/xl/workbook.xml", ct + "sheet.main+xml", Head + "<workbook " + Ns + " xmlns:r=\"" + rel + "\"><bookViews><workbookView/></bookViews><sheets><sheet name=\"" + SheetName + "\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
                pkg.CreateRelationship(new Uri("/xl/workbook.xml", UriKind.Relative), TargetMode.Internal, rel + "/officeDocument", "rId1");
                var part = pkg.GetPart(new Uri("/xl/workbook.xml", UriKind.Relative));
                add("/xl/worksheets/sheet1.xml", ct + "worksheet+xml", sheet);
                part.CreateRelationship(new Uri("/xl/worksheets/sheet1.xml", UriKind.Relative), TargetMode.Internal, rel + "/worksheet", "rId1");
                add("/xl/styles.xml", ct + "styles+xml", sh.StylesXml());
                part.CreateRelationship(new Uri("/xl/styles.xml", UriKind.Relative), TargetMode.Internal, rel + "/styles", "rId2");
            }
            return tables.Count;
        }
    }
}
