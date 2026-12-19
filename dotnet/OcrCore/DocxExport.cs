using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace OcrTiengViet
{
    /// <summary>Kết quả OCR (markdown đơn giản, bảng, ký tự đánh dấu chính tả) -> .docx – bản C# của docx_export.py.</summary>
    public static class DocxExport
    {
        public const double FontSize = 13;

        static readonly Regex CtrlRe = new Regex("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]");
        internal static readonly Regex InlineRe = new Regex(
            @"(\*\*\*[^*\n]+?\*\*\*|\*\*[^*\n]+?\*\*|__[^_\n]+?__|(?<![\w*])\*[^*\s][^*\n]*?\*(?![\w*])|`[^`\n]+`)");
        internal static readonly Regex HeadingRe = new Regex(@"^(#{1,6})\s+(.*?)\s*#*\s*$");
        internal static readonly Regex BulletRe = new Regex(@"^(\s*)[*+•]\s+(.*)$");
        internal static readonly Regex HrRe = new Regex(@"^\s*([-*_])\s*(\1\s*){2,}$");
        internal static readonly Regex FenceRe = new Regex(@"^\s*```");
        static readonly Regex MarkSplit = new Regex("([-])");
        internal static readonly Regex BrRe = new Regex(@"<br\s*/?>", RegexOptions.IgnoreCase);

        public static string Clean(string text) { return CtrlRe.Replace(text.Replace("\r\n", "\n").Replace("\r", "\n"), ""); }

        /// <summary>Thêm chữ có **đậm**, *nghiêng*, `code`, &lt;br&gt; và ký tự đánh dấu chính tả (tô xanh / vàng) vào đoạn.</summary>
        public static void AddInline(DocPara par, string text, bool bold = false)
        {
            text = BrRe.Replace(text, "\n");
            string color = null;
            foreach (string raw in InlineRe.Split(text))
            {
                string part = raw;
                if (part.Length == 0) continue;
                bool b = bold, i = false;
                if (part.Length > 6 && part.StartsWith("***") && part.EndsWith("***")) { part = part.Substring(3, part.Length - 6); b = true; i = true; }
                else if (part.Length > 4 && ((part.StartsWith("**") && part.EndsWith("**")) || (part.StartsWith("__") && part.EndsWith("__")))) { part = part.Substring(2, part.Length - 4); b = true; }
                else if (part.Length > 2 && part.StartsWith("*") && part.EndsWith("*")) { part = part.Substring(1, part.Length - 2); i = true; }
                else if (part.Length > 2 && part.StartsWith("`") && part.EndsWith("`")) part = part.Substring(1, part.Length - 2);
                foreach (string piece in MarkSplit.Split(part))
                {
                    if (piece.Length == 1 && piece[0] >= '' && piece[0] <= '')
                    {
                        color = piece[0] == '' ? "green" : piece[0] == '' ? "yellow" : null;
                        continue;
                    }
                    if (piece.Length == 0) continue;
                    var run = par.Add(piece, b, i);
                    run.Highlight = color;
                }
            }
        }

        internal static List<string> SplitRow(string line)
        {
            line = line.Trim();
            if (line.StartsWith("|")) line = line.Substring(1);
            if (line.EndsWith("|")) line = line.Substring(0, line.Length - 1);
            return line.Split('|').Select(c => c.Trim()).ToList();
        }

        internal static bool IsTableSep(string line)
        {
            string s = line.Trim();
            return s.Contains("|") && s.Contains("--") && Regex.IsMatch(s, @"^[\s|:\-]+$");
        }

        public static int SplitRowCount(string line) { return SplitRow(line).Count; }

        public static bool IsTableLine(string line) { string s = line.Trim(); return s.StartsWith("|") && s.Count(c => c == '|') >= 2; }

        internal static bool StartsTable(List<string> lines, int i)
        {
            if (IsTableLine(lines[i])) return true;
            return lines[i].Contains("|") && i + 1 < lines.Count && IsTableSep(lines[i + 1]);
        }

        public const string MergeLeft = "<<", MergeUp = "^^";   // ô gộp vào ô bên trái / phía trên (BangBieu)

        /// <summary>Độ rộng cột (mm): mỗi cột ít nhất leasts[k]; bảng rộng hơn limit thì co phần vượt least (như _fit_widths).</summary>
        static double[] FitWidths(IEnumerable<double> raw, double limit, double[] leasts)
        {
            var mm = raw.Select((v, k) => Math.Max(v, leasts[k])).ToArray();
            double total = mm.Sum();
            if (total <= limit) return mm;
            double extra = mm.Select((v, k) => v - leasts[k]).Sum();
            if (extra > total - limit)
            {
                double f = 1 - (total - limit) / extra;
                return mm.Select((v, k) => leasts[k] + (v - leasts[k]) * f).ToArray();
            }
            return mm.Select(v => v * limit / total).ToArray();
        }

        /// <summary>Như _least_widths: độ rộng tối thiểu từng cột theo từ dài nhất trong các ô một cột, 10-15 mm.</summary>
        static double[] LeastWidths(List<List<string>> rows, double fontPt)
        {
            int n = rows[0].Count;
            var o = new double[n];
            for (int k = 0; k < n; k++)
            {
                int longest = 0;
                foreach (var r in rows)
                {
                    string c = r[k];
                    if (c == MergeLeft || c == MergeUp || (k + 1 < r.Count && r[k + 1] == MergeLeft)) continue;
                    foreach (var wd in Regex.Split(Regex.Replace(c, "[*_]", ""), @"\s+|<br>"))
                        longest = Math.Max(longest, wd.Length);           // như len() của Python (chữ Việt dựng sẵn)
                }
                o[k] = Math.Min(15.0, Math.Max(10.0, longest * 0.65 * fontPt * 0.3528 + 4.2));
            }
            return o;
        }

        /// <summary>Bảng markdown -> bảng Word (như _add_table): dòng phân cách sau hàng đầu = hàng tiêu đề in đậm, trước
        /// hàng đầu = chỉ mang độ rộng cột (số gạch x 2 mm, bảng dựng từ ảnh); ô "&lt;&lt;" / "^^" gộp vào ô bên trái / trên.
        /// center: bảng ở giữa trang; repeatHeader: hàng đầu (và các hàng tiêu đề gộp xuống) lặp lại ở mỗi trang.</summary>
        public static void AddTable(DocxBuilder doc, List<string> lines, double? widthsMm = null, double? fontPt = null, bool center = false, bool repeatHeader = false)
        {
            bool hasHeader = lines.Count > 1 && IsTableSep(lines[1]);
            var seps = lines.Take(2).Where(IsTableSep).ToList();
            var rows = lines.Where(l => !IsTableSep(l)).Select(SplitRow)
                .Select(r => r.Select(c => Regex.IsMatch(c, @"^[*_\s]*$") ? "" : c).ToList())
                .Where(r => r.Any(c => c.Length > 0 && c != MergeLeft && c != MergeUp)).ToList();
            if (rows.Count == 0) return;
            int nCols = rows.Max(r => r.Count);
            foreach (var r in rows) while (r.Count < nCols) r.Add("");
            var dashes = seps.Count > 0 ? SplitRow(seps[0]).Select(c => c.Count(ch => ch == '-')).ToList() : new List<int>();
            bool fromImage = dashes.Count == nCols && dashes.Max() >= 4;
            var t = new DocTable { Grid = true, Center = center };
            if (repeatHeader && rows.Count > 1)
            {
                t.HeaderRows = 1;
                while (t.HeaderRows < rows.Count - 1 && rows[t.HeaderRows].Contains(MergeUp)) t.HeaderRows++;
            }
            if (fromImage)
            {
                double limit = widthsMm ?? (doc.Section.PageWmm - doc.Section.LeftMm - doc.Section.RightMm);
                t.WidthsMm = FitWidths(dashes.Select(d => d * 2.0), limit, LeastWidths(rows, fontPt ?? 12));
            }
            // vùng gộp: từ ô gốc kéo sang phải qua "<<", xuống dưới qua "^^"
            var spanOf = new Dictionary<int, int[]>();            // ô gốc (r * nCols + c) -> [số hàng, số cột]
            var coveredBy = new int[rows.Count, nCols];
            for (int r = 0; r < rows.Count; r++) for (int c = 0; c < nCols; c++) coveredBy[r, c] = -1;
            for (int r = 0; r < rows.Count; r++)
                for (int c = 0; c < nCols; c++)
                {
                    if (rows[r][c] == MergeLeft || rows[r][c] == MergeUp || coveredBy[r, c] >= 0) continue;
                    int cEnd = c, rEnd = r;
                    while (cEnd + 1 < nCols && rows[r][cEnd + 1] == MergeLeft) cEnd++;
                    while (rEnd + 1 < rows.Count && rows[rEnd + 1][c] == MergeUp) rEnd++;
                    bool free = true;
                    for (int rr = r; rr <= rEnd && free; rr++) for (int cc = c; cc <= cEnd; cc++) if ((rr != r || cc != c) && coveredBy[rr, cc] >= 0) { free = false; break; }
                    if (!free) { cEnd = c; rEnd = r; }
                    spanOf[r * nCols + c] = new[] { rEnd - r + 1, cEnd - c + 1 };
                    for (int rr = r; rr <= rEnd; rr++) for (int cc = c; cc <= cEnd; cc++) coveredBy[rr, cc] = r * nCols + c;
                }
            for (int ri = 0; ri < rows.Count; ri++)
            {
                var row = new List<DocCell>();
                for (int c = 0; c < nCols;)
                {
                    int origin = coveredBy[ri, c];
                    int[] span;
                    if (origin < 0 || !spanOf.TryGetValue(origin, out span))     // ô "<<" / "^^" lẻ (bảng sửa tay): ô trống
                    {
                        row.Add(new DocCell { Blocks = { new DocPara { AfterPt = 0 } } });
                        c++;
                        continue;
                    }
                    int r0 = origin / nCols, c0 = origin % nCols;
                    var cell = new DocCell { GridSpan = span[1], VMerge = span[0] > 1 ? (r0 == ri ? "restart" : "continue") : null };
                    var par = new DocPara { AfterPt = 0 };
                    if (r0 == ri && c0 == c)
                    {
                        AddInline(par, rows[ri][c], hasHeader && ri == 0);
                        if (fromImage || fontPt.HasValue) foreach (var run in par.Runs) run.SizePt = fontPt ?? 12;
                    }
                    cell.Blocks.Add(par);
                    row.Add(cell);
                    c = c0 + span[1];
                }
                t.Rows.Add(row);
            }
            doc.Blocks.Add(t);
            doc.AddParagraph();
        }

        public static void AddMarkdown(DocxBuilder doc, string text)
        {
            var lines = Clean(text).Split('\n').ToList();
            int i = 0;
            while (i < lines.Count)
            {
                string line = lines[i], stripped = line.Trim();
                if (stripped.Length == 0 || FenceRe.IsMatch(line) || HrRe.IsMatch(line)) { i++; continue; }
                if (StartsTable(lines, i))
                {
                    var block = new List<string>();
                    while (i < lines.Count && lines[i].Trim().Length > 0 && lines[i].Contains("|")) block.Add(lines[i++]);
                    AddTable(doc, block);
                    continue;
                }
                var m = HeadingRe.Match(stripped);
                if (m.Success)
                {
                    var par = doc.AddParagraph();
                    par.Style = "Heading" + Math.Min(m.Groups[1].Value.Length, 6);
                    AddInline(par, m.Groups[2].Value.Replace("**", ""));
                    i++;
                    continue;
                }
                m = BulletRe.Match(line);
                if (m.Success)
                {
                    var par = doc.AddParagraph();
                    par.LeftMm = m.Groups[1].Value.Length >= 2 ? 21.4 : 6.4;
                    par.FirstLineMm = -6.4;
                    par.Add("•\t");
                    AddInline(par, m.Groups[2].Value);
                    i++;
                    continue;
                }
                AddInline(doc.AddParagraph(), stripped);       // giữ nguyên số thứ tự gốc ("1. …", "a) …")
                i++;
            }
        }

        /// <summary>pages: văn bản của từng trang (đã chèn ký tự đánh dấu chính tả nếu có).</summary>
        public static string Build(IEnumerable<string> pages, string outPath, bool pageBreak = true)
        {
            var doc = new DocxBuilder { NormalSizePt = FontSize, NormalAfterPt = 6 };
            doc.Section = new DocSection { PageWmm = 210, PageHmm = 297, LeftMm = 30, RightMm = 20, TopMm = 20, BottomMm = 20 };
            bool first = true;
            foreach (string text in pages)
            {
                if (!first && pageBreak) doc.AddPageBreak();
                AddMarkdown(doc, text ?? "");
                first = false;
            }
            doc.Save(outPath);
            return outPath;
        }
    }
}
