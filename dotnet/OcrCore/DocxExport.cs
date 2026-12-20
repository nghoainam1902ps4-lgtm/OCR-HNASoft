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

        public const string Nest = "▣";        // hai đầu hàng đầu của ô ngoài có bảng con; xem NestRegions
        const char Hole = '\ue010';             // trong lưới đã thu gọn: chỗ của ô có bảng con, theo sau là số thứ tự
        static readonly Regex Numbers = new Regex(@"^[\d\s.,%()/+\-–:]*$");

        static bool Merged(string c) { return c == MergeLeft || c == MergeUp; }

        /// <summary>Như _origins: {hàng, cột, số hàng, số cột} của từng ô gốc, theo thứ tự trên xuống, trái sang.</summary>
        static List<int[]> Origins(List<List<string>> rows)
        {
            int n = rows[0].Count;
            var taken = new bool[rows.Count, n];
            var o = new List<int[]>();
            for (int r = 0; r < rows.Count; r++)
                for (int c = 0; c < n; c++)
                {
                    if (Merged(rows[r][c]) || taken[r, c]) continue;
                    int cEnd = c, rEnd = r;
                    while (cEnd + 1 < n && rows[r][cEnd + 1] == MergeLeft) cEnd++;
                    while (rEnd + 1 < rows.Count && rows[rEnd + 1][c] == MergeUp) rEnd++;
                    bool free = true;
                    for (int rr = r; rr <= rEnd; rr++) for (int cc = c; cc <= cEnd; cc++) if (taken[rr, cc]) free = false;
                    if (!free) { cEnd = c; rEnd = r; }
                    for (int rr = r; rr <= rEnd; rr++) for (int cc = c; cc <= cEnd; cc++) taken[rr, cc] = true;
                    o.Add(new[] { r, c, rEnd - r + 1, cEnd - c + 1 });
                }
            return o;
        }

        /// <summary>Như nest_regions: các ô ngoài có bảng con {hàng đầu, cột đầu, hàng cuối, cột cuối}.</summary>
        internal static List<int[]> NestRegions(List<List<string>> rows)
        {
            var spans = Origins(rows);
            var found = new List<int[]>();
            for (int r = 0; r < rows.Count; r++)
            {
                int start = -1;
                for (int c = 0; c < rows[r].Count; c++)
                {
                    string text = rows[r][c];
                    if (start < 0 && text.StartsWith(Nest, StringComparison.Ordinal)) { start = c; text = text.Substring(Nest.Length); }
                    if (start < 0 || !text.EndsWith(Nest, StringComparison.Ordinal)) continue;
                    var a = spans.FirstOrDefault(s => s[0] == r && s[1] == start);
                    var b = spans.FirstOrDefault(s => s[0] == r && s[1] == c);
                    if (a == null || b == null) continue;
                    var beside = spans.Where(s => s[0] == r && !(start <= s[1] && s[1] <= c)).Select(s => s[2]).ToList();
                    if (beside.Count > 0) found.Add(new[] { r, start, r + beside.Min() - 1, c + b[3] - 1 });
                    start = -1;
                }
            }
            return found.Where(q =>
            {
                int r0 = q[0], c0 = q[1], r1 = q[2], c1 = q[3];
                if (r1 <= r0) return false;
                foreach (var s in spans)
                {
                    int r = s[0], c = s[1], rEnd = r + s[2] - 1, cEnd = c + s[3] - 1;
                    bool hit = r <= r1 && rEnd >= r0 && c <= c1 && cEnd >= c0;
                    if (hit && !(r0 <= r && rEnd <= r1 && c0 <= c && cEnd <= c1)) return false;         // vắt qua mép vùng
                    if (!hit && ((r0 < r && r <= r1) || (r0 <= rEnd && rEnd < r1))                     // ô bên cạnh bắt đầu / hết giữa chừng
                        && !found.Any(f => f[0] == r0 && f[2] == r1 && f[0] <= r && r <= f[2] && f[1] <= c && c <= f[3])) return false;
                }
                return true;
            }).ToList();
        }

        /// <summary>Một bảng con: lưới chữ và độ rộng cột / 2 mm.</summary>
        internal sealed class SubGrid { public List<List<string>> Rows; public List<int> Dashes; }

        /// <summary>Bảng đọc từ markdown (như _read_table). Dashes: độ rộng cột / 2 mm, rỗng nếu bảng không dựng từ ảnh; Holes: các bảng con.</summary>
        internal sealed class TableData
        {
            public List<List<string>> Rows;
            public List<int> Dashes;
            public List<SubGrid> Holes = new List<SubGrid>();
            public bool Header;
        }

        /// <summary>Như _squeeze: bỏ các cột không có ô nào bắt đầu, độ rộng cộng vào cột bên trái.</summary>
        static SubGrid Squeeze(List<List<string>> rows, List<int> dashes)
        {
            int n = rows[0].Count;
            var starts = new HashSet<int>(Origins(rows).Select(s => s[1])) { 0 };
            var keep = Enumerable.Range(0, n).Where(starts.Contains).ToList();
            return new SubGrid
            {
                Rows = rows.Select(r => keep.Select(c => r[c]).ToList()).ToList(),
                Dashes = dashes.Count == 0 ? dashes : keep.Select((c, i) => dashes.Skip(c).Take((i + 1 < keep.Count ? keep[i + 1] : n) - c).Sum()).ToList(),
            };
        }

        /// <summary>Như _read_table: dòng phân cách sau hàng đầu = hàng tiêu đề in đậm, trước hàng đầu = chỉ mang độ rộng cột (số gạch x 2 mm);
        /// nested: bảng con (giữa hai dấu "▣") tách ra để dựng thành bảng nằm trong ô, không thì chung lưới (Excel).</summary>
        internal static TableData ReadTable(List<string> lines, bool nested = true)
        {
            bool hasHeader = lines.Count > 1 && IsTableSep(lines[1]);
            string sep = lines.Take(2).FirstOrDefault(IsTableSep);
            var rows = lines.Where(l => !IsTableSep(l)).Select(SplitRow)
                .Select(r => r.Select(c => Regex.IsMatch(c, @"^[*_\s]*$") ? "" : c).ToList())
                .Where(r => r.Any(c => c.Length > 0 && !Merged(c))).ToList();
            if (rows.Count == 0) return null;
            int nCols = rows.Max(r => r.Count);
            foreach (var r in rows) while (r.Count < nCols) r.Add("");
            var dashes = sep != null ? SplitRow(sep).Select(c => c.Count(ch => ch == '-')).ToList() : new List<int>();
            if (dashes.Count != nCols || dashes.Max() < 4) dashes = new List<int>();
            var t = new TableData { Header = hasHeader, Rows = rows, Dashes = dashes };
            var regions = nested && dashes.Count > 0 ? NestRegions(rows) : new List<int[]>();
            foreach (var r in rows)
                for (int c = 0; c < nCols; c++)
                    if (r[c].StartsWith(Nest, StringComparison.Ordinal) || r[c].EndsWith(Nest, StringComparison.Ordinal)) r[c] = r[c].Trim(Nest[0], ' ');
            foreach (var q in regions)
            {
                int width = q[3] - q[1] + 1;
                t.Holes.Add(new SubGrid { Rows = rows.Skip(q[0]).Take(q[2] - q[0] + 1).Select(r => r.Skip(q[1]).Take(width).ToList()).ToList(), Dashes = dashes.Skip(q[1]).Take(width).ToList() });
                for (int r = q[0]; r <= q[2]; r++) for (int c = q[1]; c <= q[3]; c++) rows[r][c] = r > q[0] ? MergeUp : MergeLeft;
                rows[q[0]][q[1]] = Hole + (t.Holes.Count - 1).ToString();
            }
            if (regions.Count > 0)
            {
                var g = Squeeze(rows.Where((r, i) => !regions.Any(q => q[0] < i && i <= q[2])).ToList(), dashes);
                t.Rows = g.Rows;
                t.Dashes = g.Dashes;
            }
            return t;
        }

        /// <summary>Như _join_table: nối b (đầu trang sau) vào a (cuối trang trước) nếu là một bảng: cùng số cột, độ rộng các cột gần giống.</summary>
        internal static bool JoinTable(TableData a, TableData b)
        {
            if (a.Rows[0].Count != b.Rows[0].Count) return false;
            if (a.Dashes.Count > 0 && b.Dashes.Count > 0 && a.Dashes.Zip(b.Dashes, (x, y) => Math.Abs(x - y)).Sum() * 100 > 12 * Math.Max(a.Dashes.Sum(), b.Dashes.Sum())) return false;
            int n = a.Holes.Count;
            a.Rows.AddRange(b.Rows.Select(r => r.Select(c => c.Length > 0 && c[0] == Hole ? Hole + (int.Parse(c.Substring(1)) + n).ToString() : c).ToList()));
            a.Holes.AddRange(b.Holes);
            return true;
        }

        /// <summary>Lưới chữ -> các hàng ô Word; fill ghi nội dung ô gốc (hàng, cột, số cột) vào ô.</summary>
        static List<List<DocCell>> CellRows(List<List<string>> rows, Action<DocCell, int, int, int> fill)
        {
            int nCols = rows[0].Count;
            var by = new int[rows.Count, nCols];
            for (int r = 0; r < rows.Count; r++) for (int c = 0; c < nCols; c++) by[r, c] = -1;
            var spans = Origins(rows);
            for (int i = 0; i < spans.Count; i++)
                for (int r = spans[i][0]; r < spans[i][0] + spans[i][2]; r++) for (int c = spans[i][1]; c < spans[i][1] + spans[i][3]; c++) by[r, c] = i;
            var o = new List<List<DocCell>>();
            for (int r = 0; r < rows.Count; r++)
            {
                var row = new List<DocCell>();
                for (int c = 0; c < nCols;)
                {
                    if (by[r, c] < 0) { row.Add(new DocCell { Blocks = { new DocPara { AfterPt = 0 } } }); c++; continue; }      // ô "<<" / "^^" lẻ (bảng sửa tay): ô trống
                    var s = spans[by[r, c]];
                    var cell = new DocCell { GridSpan = s[3], VMerge = s[2] > 1 ? (s[0] == r ? "restart" : "continue") : null };
                    if (s[0] == r) fill(cell, r, c, s[3]);
                    if (cell.Blocks.Count == 0) cell.Blocks.Add(new DocPara { AfterPt = 0 });
                    row.Add(cell);
                    c = s[1] + s[3];
                }
                o.Add(row);
            }
            return o;
        }

        static DocPara CellPara(string text, bool bold, double? sizePt)
        {
            var p = new DocPara { AfterPt = 0 };
            AddInline(p, text, bold);
            if (sizePt.HasValue) foreach (var run in p.Runs) run.SizePt = sizePt;
            return p;
        }

        /// <summary>Như _draw_table: bảng đã đọc -> bảng Word. center: bảng ở giữa trang; repeatHeader: hàng đầu (và các hàng tiêu đề gộp xuống)
        /// lặp lại ở mỗi trang.</summary>
        internal static void DrawTable(DocxBuilder doc, TableData d, double? widthsMm = null, double? fontPt = null, bool center = false, bool repeatHeader = false)
        {
            var rows = d.Rows;
            bool fromImage = d.Dashes.Count > 0;
            var t = new DocTable { Grid = true, Center = center };
            if (repeatHeader && rows.Count > 1)
            {
                t.HeaderRows = 1;
                while (t.HeaderRows < rows.Count - 1 && rows[t.HeaderRows].Contains(MergeUp)) t.HeaderRows++;
            }
            if (fromImage)
            {
                double limit = widthsMm ?? (doc.Section.PageWmm - doc.Section.LeftMm - doc.Section.RightMm);
                t.WidthsMm = FitWidths(d.Dashes.Select(x => x * 2.0), limit, LeastWidths(rows, fontPt ?? 12));
            }
            double? size = fromImage || fontPt.HasValue ? fontPt ?? 12 : (double?)null;
            t.Rows = CellRows(rows, (cell, r, c, span) =>
            {
                string text = rows[r][c];
                if (text.Length > 0 && text[0] == Hole) AddNested(cell, d.Holes[int.Parse(text.Substring(1))], t.WidthsMm.Skip(c).Take(span).Sum(), fontPt ?? 12);
                else cell.Blocks.Add(CellPara(text, d.Header && r == 0, size));
            });
            doc.Blocks.Add(t);
            doc.AddParagraph();
        }

        /// <summary>Như _add_nested: hàng gộp hết bề ngang là đoạn chữ trên / giữa / dưới, các hàng liền nhau còn lại là một bảng con.</summary>
        static void AddNested(DocCell cell, SubGrid hole, double widthMm, double fontPt)
        {
            var rows = hole.Rows;
            var spans = Origins(rows);
            var parts = new List<object>();                          // string = đoạn chữ, int[] {từ hàng, đến hàng} = bảng con
            for (int r = 0; r < rows.Count; r++)
            {
                var last = parts.Count > 0 ? parts[parts.Count - 1] as int[] : null;
                if (spans.Any(s => s[0] == r && s[1] == 0 && s[2] == 1 && s[3] == rows[r].Count)) { if (rows[r][0].Length > 0) parts.Add(rows[r][0]); }
                else if (last != null && last[1] == r) last[1] = r + 1;
                else parts.Add(new[] { r, r + 1 });
            }
            Action thin = () => cell.Blocks.Add(new DocPara { AfterPt = 0, LineExactPt = 4 });      // khe giữa kẻ ô ngoài và kẻ bảng con
            bool empty = true;                                       // chưa có đoạn nào ngay trước
            foreach (object part in parts)
            {
                var text = part as string;
                if (text != null) { cell.Blocks.Add(CellPara(text, false, fontPt)); empty = false; continue; }
                if (empty) thin();
                else ((DocPara)cell.Blocks[cell.Blocks.Count - 1]).AfterPt = 3;
                var range = (int[])part;
                var sub = Squeeze(rows.Skip(range[0]).Take(range[1] - range[0]).ToList(), hole.Dashes);
                var first = sub.Rows[0].Where(x => !Merged(x)).ToList();
                var filled = first.Where(x => x.Length > 0).ToList();
                bool head = sub.Rows.Count > 1 && filled.Count * 2 >= first.Count && !filled.Any(x => Numbers.IsMatch(x));
                cell.Blocks.Add(new DocTable
                {
                    Grid = true, Center = true, CellMarginTwips = 57,       // hở mỗi bên 2 mm như trên giấy, lề ô 1 mm
                    WidthsMm = FitWidths(sub.Dashes.Select(x => x * 2.0), widthMm - 4, LeastWidths(sub.Rows, fontPt)),
                    Rows = CellRows(sub.Rows, (c, r, k, span) => c.Blocks.Add(CellPara(sub.Rows[r][k], head && r == 0, fontPt))),
                });
                empty = true;
            }
            if (empty) thin();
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
                    var t = ReadTable(block);
                    if (t != null) DrawTable(doc, t);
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
