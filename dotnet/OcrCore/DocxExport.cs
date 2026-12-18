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
        static readonly Regex InlineRe = new Regex(
            @"(\*\*\*[^*\n]+?\*\*\*|\*\*[^*\n]+?\*\*|__[^_\n]+?__|(?<![\w*])\*[^*\s][^*\n]*?\*(?![\w*])|`[^`\n]+`)");
        static readonly Regex HeadingRe = new Regex(@"^(#{1,6})\s+(.*?)\s*#*\s*$");
        static readonly Regex BulletRe = new Regex(@"^(\s*)[*+•]\s+(.*)$");
        static readonly Regex HrRe = new Regex(@"^\s*([-*_])\s*(\1\s*){2,}$");
        static readonly Regex FenceRe = new Regex(@"^\s*```");
        static readonly Regex MarkSplit = new Regex("([-])");
        static readonly Regex BrRe = new Regex(@"<br\s*/?>", RegexOptions.IgnoreCase);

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

        static List<string> SplitRow(string line)
        {
            line = line.Trim();
            if (line.StartsWith("|")) line = line.Substring(1);
            if (line.EndsWith("|")) line = line.Substring(0, line.Length - 1);
            return line.Split('|').Select(c => c.Trim()).ToList();
        }

        static bool IsTableSep(string line)
        {
            string s = line.Trim();
            return s.Contains("|") && s.Contains("--") && Regex.IsMatch(s, @"^[\s|:\-]+$");
        }

        public static int SplitRowCount(string line) { return SplitRow(line).Count; }

        public static bool IsTableLine(string line) { string s = line.Trim(); return s.StartsWith("|") && s.Count(c => c == '|') >= 2; }

        static bool StartsTable(List<string> lines, int i)
        {
            if (IsTableLine(lines[i])) return true;
            return lines[i].Contains("|") && i + 1 < lines.Count && IsTableSep(lines[i + 1]);
        }

        public const string MergeLeft = "<<", MergeUp = "^^";   // ô gộp vào ô bên trái / phía trên (BangBieu)

        /// <summary>Độ rộng cột (mm): mỗi cột ít nhất least; bảng rộng hơn limit thì co phần vượt least (như _fit_widths).</summary>
        static double[] FitWidths(IEnumerable<double> raw, double limit, double least = 10.0)
        {
            var mm = raw.Select(v => Math.Max(v, least)).ToArray();
            double total = mm.Sum();
            if (total <= limit) return mm;
            double extra = mm.Sum(v => v - least);
            if (extra > total - limit)
            {
                double k = 1 - (total - limit) / extra;
                return mm.Select(v => least + (v - least) * k).ToArray();
            }
            return mm.Select(v => v * limit / total).ToArray();
        }

        /// <summary>Bảng markdown -> bảng Word (như _add_table): dòng phân cách sau hàng đầu = hàng tiêu đề in đậm, trước
        /// hàng đầu = chỉ mang độ rộng cột (số gạch x 2 mm, bảng dựng từ ảnh); ô "&lt;&lt;" / "^^" gộp vào ô bên trái / trên.</summary>
        public static void AddTable(DocxBuilder doc, List<string> lines, double? widthsMm = null, double? fontPt = null)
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
            var t = new DocTable { Grid = true };
            if (fromImage)
            {
                double limit = widthsMm ?? (doc.Section.PageWmm - doc.Section.LeftMm - doc.Section.RightMm);
                t.WidthsMm = FitWidths(dashes.Select(d => d * 2.0), limit);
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
