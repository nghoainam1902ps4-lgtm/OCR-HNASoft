using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OcrTiengViet
{
    /// <summary>Kết quả OCR -> file Excel .xlsx – bản C# của xlsx_export.py (cách chia trang tính, đổi số, nối bảng: xem ở đó).
    /// Hai bản phải ghi ra XML giống hệt nhau; kiem_tra_dong_bo.py so từng phần.</summary>
    public static class XlsxExport
    {
        const string TextSheet = "Văn bản", Left = DocxExport.MergeLeft, Up = DocxExport.MergeUp;
        const int MaxText = 32767;
        const char GreenOpen = '\ue000', YellowOpen = '\ue002';
        static readonly Regex MarkRe = new Regex("[\ue000-\ue003]");
        static readonly Regex Grouped = new Regex(@"^([1-9][0-9]{0,2}(?:\.[0-9]{3})+)(?:,([0-9]{1,4}))?$");
        static readonly Regex GroupedEn = new Regex(@"^([1-9][0-9]{0,2}(?:,[0-9]{3}){2,})(?:\.([0-9]{1,4}))?$");
        static readonly Regex Decimal = new Regex(@"^(0|[1-9][0-9]{0,8}),([0-9]{1,2}|[0-9]{4})$");
        static readonly Regex Percent = new Regex(@"^([0-9]{1,4})(?:[.,]([0-9]{1,4}))?\s?%$");
        static readonly Regex Integer = new Regex(@"^(0|[1-9][0-9]{0,8})$");
        static readonly Regex MoneyUnit = new Regex(@"^(.*[0-9])\s?(đồng|đ|VNĐ|VND)$");
        static readonly Regex DateRe = new Regex(@"^([0-9]{1,2})/([0-9]{1,2})/([0-9]{4})$");
        static readonly Regex PageNo = new Regex(@"^[-–\s]*[0-9]{1,4}[-–\s]*$");

        sealed class Item
        {
            public int Page, Last, Header;               // chữ: chỉ dùng Page
            public string Text;                          // null = bảng
            public List<List<string>> Rows;
            public List<int> Dashes;
            public string Name;
            public bool IsTable { get { return Text == null; } }
        }

        sealed class CellText { public string Text = ""; public bool Bold; public string Color; }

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

        static CellText Plain(string text)
        {
            var o = new CellText { Color = text.IndexOf(YellowOpen) >= 0 ? "yellow" : text.IndexOf(GreenOpen) >= 0 ? "green" : null };
            text = MarkRe.Replace(DocxExport.BrRe.Replace(text, "\n"), "");
            var sb = new StringBuilder();
            bool boldAll = true, any = false;
            foreach (string raw in DocxExport.InlineRe.Split(text))
            {
                string part = raw;
                if (part.Length == 0) continue;
                bool bold = false;
                if (part.Length > 6 && part.StartsWith("***", StringComparison.Ordinal) && part.EndsWith("***", StringComparison.Ordinal)) { part = part.Substring(3, part.Length - 6); bold = true; }
                else if (part.Length > 4 && ((part.StartsWith("**", StringComparison.Ordinal) && part.EndsWith("**", StringComparison.Ordinal)) || (part.StartsWith("__", StringComparison.Ordinal) && part.EndsWith("__", StringComparison.Ordinal)))) { part = part.Substring(2, part.Length - 4); bold = true; }
                else if (part.Length > 2 && part[0] == '*' && part[part.Length - 1] == '*') part = part.Substring(1, part.Length - 2);
                else if (part.Length > 2 && part[0] == '`' && part[part.Length - 1] == '`') part = part.Substring(1, part.Length - 2);
                if (part.Trim().Length > 0) { any = true; boldAll = boldAll && bold; }
                sb.Append(part);
            }
            string t = sb.ToString().Trim();
            o.Text = t.Length > MaxText ? t.Substring(0, MaxText) : t;
            o.Bold = boldAll && any;
            return o;
        }

        static bool Merged(string c) { return c == Left || c == Up; }

        static Item Table(List<string> lines, int page)
        {
            bool hasHeader = lines.Count > 1 && DocxExport.IsTableSep(lines[1]);
            string sep = lines.Take(2).FirstOrDefault(DocxExport.IsTableSep);
            var rows = lines.Where(l => !DocxExport.IsTableSep(l)).Select(DocxExport.SplitRow)
                .Select(r => r.Select(c => Regex.IsMatch(c, @"^[*_\s]*$") ? "" : c).ToList())
                .Where(r => r.Any(c => c.Length > 0 && !Merged(c))).ToList();
            if (rows.Count == 0) return null;
            int n = rows.Max(r => r.Count);
            foreach (var r in rows) while (r.Count < n) r.Add("");
            var dashes = sep != null ? DocxExport.SplitRow(sep).Select(c => c.Count(ch => ch == '-')).ToList() : new List<int>();
            if (dashes.Count != n || dashes.Max() < 4) dashes = new List<int>();
            int header = 0;
            if (hasHeader && rows.Count > 1) { header = 1; while (header < rows.Count - 1 && rows[header].Contains(Up)) header++; }
            return new Item { Rows = rows, Dashes = dashes, Header = header, Page = page, Last = page };
        }

        static List<Item> Parse(IEnumerable<string> pages)
        {
            var items = new List<Item>();
            int no = 0;
            foreach (string page in pages)
            {
                no++;
                var lines = DocxExport.Clean(page ?? "").Split('\n').ToList();
                int i = 0;
                while (i < lines.Count)
                {
                    string line = lines[i], stripped = line.Trim();
                    if (stripped.Length == 0 || DocxExport.FenceRe.IsMatch(line) || DocxExport.HrRe.IsMatch(line)) { i++; continue; }
                    if (DocxExport.StartsTable(lines, i))
                    {
                        var block = new List<string>();
                        while (i < lines.Count && lines[i].Trim().Length > 0 && lines[i].Contains("|")) block.Add(lines[i++]);
                        var t = Table(block, no);
                        if (t != null) items.Add(t);
                        continue;
                    }
                    var m = DocxExport.HeadingRe.Match(stripped);
                    if (m.Success) stripped = m.Groups[2].Length > 0 ? "**" + m.Groups[2].Value.Replace("**", "") + "**" : "";
                    else
                    {
                        m = DocxExport.BulletRe.Match(line);
                        if (m.Success) stripped = "• " + m.Groups[2].Value;
                    }
                    if (stripped.Length > 0) items.Add(new Item { Page = no, Text = stripped });
                    i++;
                }
            }
            return items;
        }

        static string NormRow(List<string> row) { return string.Join("|", row.Select(c => Regex.Replace(Plain(c).Text, @"\s+", "").ToLowerInvariant())); }

        static bool Continues(Item a, Item b)
        {
            if (b.Page != a.Last + 1 || a.Rows[0].Count != b.Rows[0].Count) return false;
            if (a.Dashes.Count > 0 && b.Dashes.Count > 0) return a.Dashes.Zip(b.Dashes, (x, y) => Math.Abs(x - y)).Sum() * 100 <= 12 * Math.Max(a.Dashes.Sum(), b.Dashes.Sum());
            return a.Header > 0 && NormRow(a.Rows[0]) == NormRow(b.Rows[0]);
        }

        static List<Item> Join(List<Item> items)
        {
            var o = new List<Item>();
            foreach (var it in items)
            {
                if (it.IsTable)
                {
                    int k = o.Count - 1;
                    while (k >= 0 && !o[k].IsTable && o[k].Page >= it.Page - 1 && PageNo.IsMatch(Plain(o[k].Text).Text)) k--;
                    if (k >= 0 && o[k].IsTable && Continues(o[k], it))
                    {
                        var a = o[k];
                        var head = a.Rows.Take(Math.Max(a.Header, 1)).Select(NormRow).ToList();
                        a.Rows.AddRange(it.Rows.Take(head.Count).Select(NormRow).SequenceEqual(head) ? it.Rows.Skip(head.Count) : it.Rows);
                        a.Last = it.Last;
                        continue;
                    }
                }
                o.Add(it);
            }
            return o;
        }

        // ---------------------------------------------------------------------------------------------- ghi .xlsx
        const string Ns = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"", Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

        static string Esc(string s) { return s.Replace("&", "&amp;").Replace(">", "&gt;").Replace("<", "&lt;"); }
        static string Attr(string s) { return Esc(s).Replace("\"", "&quot;"); }

        sealed class Styles
        {
            sealed class Key { public string Fmt, Fill, Align; public bool Bold, Border; }
            readonly List<Key> keys = new List<Key> { new Key { Fmt = "General", Align = "" } };

            public int Id(string fmt = "General", bool bold = false, string fill = null, bool border = false, string align = "")
            {
                int i = keys.FindIndex(k => k.Fmt == fmt && k.Bold == bold && k.Fill == fill && k.Border == border && k.Align == align);
                if (i >= 0) return i;
                keys.Add(new Key { Fmt = fmt, Bold = bold, Fill = fill, Border = border, Align = align });
                return keys.Count - 1;
            }

            public string Xml()
            {
                var fmts = keys.Select(k => k.Fmt).Where(f => f != "General").Distinct().ToList();
                var sb = new StringBuilder(Head + "<styleSheet " + Ns + ">");
                if (fmts.Count > 0) sb.Append("<numFmts count=\"" + fmts.Count + "\">" + string.Concat(fmts.Select((f, i) => "<numFmt numFmtId=\"" + (164 + i) + "\" formatCode=\"" + Attr(f) + "\"/>")) + "</numFmts>");
                const string font = "<sz val=\"11\"/><color rgb=\"FF000000\"/><name val=\"Times New Roman\"/><family val=\"1\"/>";
                sb.Append("<fonts count=\"3\"><font>" + font + "</font><font><b/>" + font + "</font><font><u/><sz val=\"11\"/><color rgb=\"FF0563C1\"/><name val=\"Times New Roman\"/><family val=\"1\"/></font></fonts>");
                sb.Append("<fills count=\"5\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill>" + string.Concat(
                    new[] { "FFF1F3F5", "FFC6EFCE", "FFFFF2AB" }.Select(c => "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"" + c + "\"/><bgColor indexed=\"64\"/></patternFill></fill>")) + "</fills>");
                sb.Append("<borders count=\"2\"><border><left/><right/><top/><bottom/><diagonal/></border><border>" + string.Concat(
                    new[] { "left", "right", "top", "bottom" }.Select(s => "<" + s + " style=\"thin\"><color rgb=\"FF8A94A6\"/></" + s + ">")) + "<diagonal/></border></borders>");
                sb.Append("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"" + keys.Count + "\">");
                foreach (var k in keys)
                {
                    int fid = k.Fmt == "General" ? 0 : 164 + fmts.IndexOf(k.Fmt), fontId = k.Align == "link" ? 2 : k.Bold ? 1 : 0;
                    int fillId = k.Fill == "head" ? 2 : k.Fill == "green" ? 3 : k.Fill == "yellow" ? 4 : 0;
                    string h = k.Align.Length > 0 && k.Align != "link" ? " horizontal=\"" + k.Align + "\"" : "";
                    sb.Append("<xf numFmtId=\"" + fid + "\" fontId=\"" + fontId + "\" fillId=\"" + fillId + "\" borderId=\"" + (k.Border ? 1 : 0) + "\" xfId=\"0\" applyNumberFormat=\"1\" applyFont=\"1\" "
                        + "applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment" + h + " vertical=\"center\" wrapText=\"1\"/></xf>");
                }
                return sb.Append("</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>").ToString();
            }
        }

        static string Col(int i)
        {
            string s = "";
            for (i++; i > 0; i = (i - 1) / 26) s = (char)(65 + (i - 1) % 26) + s;
            return s;
        }

        static string Cell(string at, int style, string text = "", string number = null)
        {
            if (number != null) return "<c r=\"" + at + "\" s=\"" + style + "\"><v>" + number + "</v></c>";
            if (text.Length == 0) return "<c r=\"" + at + "\" s=\"" + style + "\"/>";
            return "<c r=\"" + at + "\" s=\"" + style + "\" t=\"inlineStr\"><is><t xml:space=\"preserve\">" + Esc(text) + "</t></is></c>";
        }

        static int LinesNeeded(string text, int width) { return text.Split('\n').Sum(p => Math.Max(1, (p.Length + width - 1) / width)); }

        static string TableSheet(Item t, Styles st, bool active)
        {
            int nRows = t.Rows.Count, n = t.Rows[0].Count;
            // vùng gộp: origin[r, c] = ô gốc (r * n + c), -1 = ô «<<» / «^^» lẻ; span = {số hàng, số cột}
            var origin = new int[nRows, n];
            for (int r = 0; r < nRows; r++) for (int c = 0; c < n; c++) origin[r, c] = -1;
            var span = new Dictionary<int, int[]>();
            for (int r = 0; r < nRows; r++)
                for (int c = 0; c < n; c++)
                {
                    if (Merged(t.Rows[r][c]) || origin[r, c] >= 0) continue;
                    int cEnd = c, rEnd = r;
                    while (cEnd + 1 < n && t.Rows[r][cEnd + 1] == Left) cEnd++;
                    while (rEnd + 1 < nRows && t.Rows[rEnd + 1][c] == Up) rEnd++;
                    bool free = true;
                    for (int rr = r; rr <= rEnd; rr++) for (int cc = c; cc <= cEnd; cc++) if (origin[rr, cc] >= 0) free = false;
                    if (!free) { cEnd = c; rEnd = r; }
                    span[r * n + c] = new[] { rEnd - r + 1, cEnd - c + 1 };
                    for (int rr = r; rr <= rEnd; rr++) for (int cc = c; cc <= cEnd; cc++) origin[rr, cc] = r * n + c;
                }
            Func<int, int, int> colSpan = (r, c) => { int[] s; return span.TryGetValue(r * n + c, out s) ? s[1] : 1; };
            var cells = t.Rows.Select(r => r.Select(c => Merged(c) ? new CellText() : Plain(c)).ToArray()).ToArray();
            var widths = new int[n];
            for (int c = 0; c < n; c++)
            {
                if (t.Dashes.Count > 0) widths[c] = Math.Min(70, Math.Max(7, t.Dashes[c] * 21 / 20 + 1));
                else
                {
                    int w = 7;
                    for (int r = 0; r < nRows; r++) if (colSpan(r, c) == 1) foreach (string p in cells[r][c].Text.Split('\n')) w = Math.Max(w, p.Length + 2);
                    widths[c] = Math.Min(60, w);
                }
                for (int r = 0; r < nRows; r++) if (colSpan(r, c) == 1 && ValueOf(cells[r][c].Text) != null) widths[c] = Math.Max(widths[c], cells[r][c].Text.Length + 3);
            }
            var body = new StringBuilder();
            var merges = new List<string>();
            for (int r = 0; r < nRows; r++)
            {
                var row = new StringBuilder();
                int need = 1;
                for (int c = 0; c < n; c++)
                {
                    bool loose = origin[r, c] < 0;
                    int o = loose ? r * n + c : origin[r, c];
                    var ct = loose ? new CellText() : cells[o / n][o % n];
                    bool head = o / n < t.Header;
                    var val = ValueOf(ct.Text);
                    int sid = st.Id(val != null ? val[1] : "General", ct.Bold || head, ct.Color ?? (head ? "head" : null), true, head ? "center" : "");
                    string at = Col(c) + (r + 1);
                    if (o == r * n + c)
                    {
                        int[] s;
                        if (!span.TryGetValue(o, out s)) s = new[] { 1, 1 };
                        if (s[0] > 1 || s[1] > 1) merges.Add(at + ":" + Col(c + s[1] - 1) + (r + s[0]));
                        if (s[0] == 1) need = Math.Max(need, LinesNeeded(ct.Text, widths.Skip(c).Take(s[1]).Sum()));
                        row.Append(Cell(at, sid, ct.Text, val != null ? val[0] : null));
                    }
                    else row.Append(Cell(at, sid));
                }
                body.Append("<row r=\"" + (r + 1) + "\" ht=\"" + Math.Min(400, need * 15 + 3) + "\" customHeight=\"1\">").Append(row).Append("</row>");
            }
            string view = "<sheetView" + (active ? " tabSelected=\"1\"" : "") + " workbookViewId=\"0\">";
            if (t.Header > 0 && t.Header < nRows)
                view += "<pane ySplit=\"" + t.Header + "\" topLeftCell=\"A" + (t.Header + 1) + "\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\"/>";
            string cols = string.Concat(widths.Select((w, i) => "<col min=\"" + (i + 1) + "\" max=\"" + (i + 1) + "\" width=\"" + w + "\" customWidth=\"1\"/>"));
            string merge = merges.Count > 0 ? "<mergeCells count=\"" + merges.Count + "\">" + string.Concat(merges.Select(m => "<mergeCell ref=\"" + m + "\"/>")) + "</mergeCells>" : "";
            return Head + "<worksheet " + Ns + "><sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr><sheetViews>" + view + "</sheetView></sheetViews>"
                + "<sheetFormatPr defaultRowHeight=\"18\"/><cols>" + cols + "</cols><sheetData>" + body + "</sheetData>" + merge + Margins
                + "<pageSetup paperSize=\"9\" orientation=\"" + (widths.Sum() > 95 ? "landscape" : "portrait") + "\" fitToWidth=\"1\" fitToHeight=\"0\"/></worksheet>";
        }

        const string Margins = "<pageMargins left=\"0.5\" right=\"0.5\" top=\"0.6\" bottom=\"0.6\" header=\"0.3\" footer=\"0.3\"/>";

        static string TextSheetXml(List<Item> items, IList<int> numbers, Styles st, bool active)
        {
            int head = st.Id(bold: true, fill: "head", border: true, align: "center"), r = 1;
            var body = new StringBuilder("<row r=\"1\" ht=\"18\" customHeight=\"1\">" + Cell("A1", head, "Trang") + Cell("B1", head, "Nội dung") + "</row>");
            var links = new StringBuilder();
            foreach (var it in items)
            {
                r++;
                string text;
                int sid;
                if (it.IsTable)
                {
                    text = "→ " + it.Name; sid = st.Id(align: "link");
                    links.Append("<hyperlink ref=\"B" + r + "\" location=\"" + Attr("'" + it.Name + "'!A1") + "\"/>");
                }
                else { var ct = Plain(it.Text); text = ct.Text; sid = st.Id(bold: ct.Bold, fill: ct.Color); }
                body.Append("<row r=\"" + r + "\" ht=\"" + Math.Min(400, LinesNeeded(text, 100) * 15 + 3) + "\" customHeight=\"1\">" + Cell("A" + r, st.Id(align: "center"), number: numbers[it.Page - 1].ToString()) + Cell("B" + r, sid, text) + "</row>");
            }
            return Head + "<worksheet " + Ns + "><sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr><sheetViews><sheetView" + (active ? " tabSelected=\"1\"" : "") + " workbookViewId=\"0\">"
                + "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\"/></sheetView></sheetViews>"
                + "<sheetFormatPr defaultRowHeight=\"18\"/><cols><col min=\"1\" max=\"1\" width=\"7\" customWidth=\"1\"/><col min=\"2\" max=\"2\" width=\"105\" customWidth=\"1\"/></cols>"
                + "<sheetData>" + body + "</sheetData>" + (links.Length > 0 ? "<hyperlinks>" + links + "</hyperlinks>" : "") + Margins
                + "<pageSetup paperSize=\"9\" orientation=\"portrait\" fitToWidth=\"1\" fitToHeight=\"0\"/></worksheet>";
        }

        public static int Build(OcrJob job, string outPath)
        {
            return Build(job.Pages.Select(p => p.Status == "error" ? "" : OcrPipeline.MarkedText(p)), outPath, job.Pages.Select(p => new KeyValuePair<string, int>(Regex.Split(p.Label, " – trang ")[0], p.PageIndex + 1)).ToList());
        }

        /// <summary>pages: văn bản từng trang (đã chèn ký tự đánh dấu chính tả nếu có); sources: tên file, số trang trong file của từng
        /// trang, để ghi đúng số trang khi chỉ OCR vài trang hoặc nhiều file (mỗi file có dòng tên riêng). Trả về số bảng.</summary>
        public static int Build(IEnumerable<string> pages, string outPath, IList<KeyValuePair<string, int>> sources = null)
        {
            var texts = pages.Select(p => p ?? "").ToList();
            var numbers = sources != null ? sources.Select(s => s.Value).ToList() : Enumerable.Range(1, texts.Count).ToList();
            if (sources != null && sources.Select(s => s.Key).Distinct().Count() > 1)
                texts = texts.Select((p, i) => i == 0 || sources[i - 1].Key != sources[i].Key ? "**" + sources[i].Key + "**\n" + p : p).ToList();
            var items = Join(Parse(texts));
            var tables = items.Where(i => i.IsTable).ToList();
            for (int i = 0; i < tables.Count; i++) tables[i].Name = "Bảng " + (i + 1) + " - tr " + numbers[tables[i].Page - 1] + (tables[i].Last > tables[i].Page ? "-" + numbers[tables[i].Last - 1] : "");
            int active = tables.Count == 1 ? 1 : 0;
            var st = new Styles();
            var sheets = new List<KeyValuePair<string, string>> { new KeyValuePair<string, string>(TextSheet, TextSheetXml(items, numbers, st, active == 0)) };
            foreach (var t in tables) sheets.Add(new KeyValuePair<string, string>(t.Name, TableSheet(t, st, active == 1)));

            const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", ct = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
            string book = Head + "<workbook " + Ns + " xmlns:r=\"" + rel + "\"><bookViews><workbookView activeTab=\"" + active + "\"/></bookViews><sheets>"
                + string.Concat(sheets.Select((s, i) => "<sheet name=\"" + Attr(s.Key) + "\" sheetId=\"" + (i + 1) + "\" r:id=\"rId" + (i + 1) + "\"/>")) + "</sheets></workbook>";
            string dir = Path.GetDirectoryName(Path.GetFullPath(outPath));
            Directory.CreateDirectory(dir);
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
                add("/xl/workbook.xml", ct + "sheet.main+xml", book);
                pkg.CreateRelationship(new Uri("/xl/workbook.xml", UriKind.Relative), TargetMode.Internal, rel + "/officeDocument", "rId1");
                var part = pkg.GetPart(new Uri("/xl/workbook.xml", UriKind.Relative));
                for (int i = 0; i < sheets.Count; i++)
                {
                    string name = "/xl/worksheets/sheet" + (i + 1) + ".xml";
                    add(name, ct + "worksheet+xml", sheets[i].Value);
                    part.CreateRelationship(new Uri(name, UriKind.Relative), TargetMode.Internal, rel + "/worksheet", "rId" + (i + 1));
                }
                add("/xl/styles.xml", ct + "styles+xml", st.Xml());
                part.CreateRelationship(new Uri("/xl/styles.xml", UriKind.Relative), TargetMode.Internal, rel + "/styles", "rId" + (sheets.Count + 1));
            }
            return tables.Count;
        }
    }
}
