using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace OcrTiengViet
{
    /// <summary>Từ của bảng TSV Tesseract: vị trí, chữ, khoá dòng (block|par|line|word-line).</summary>
    public class TsvWord
    {
        public int Left, Top, Right, Bottom;
        public string Text, Key;
    }

    public class BangCell
    {
        public int R, C, Rs, Cs;
        public int X0, Y0, X1, Y1;              // vùng trong ô (điểm ảnh của trang)
    }

    public class BangTable
    {
        public int X0, Y0, X1, Y1;              // khung bảng
        public List<int> Cols = new List<int>(), Rows = new List<int>();
        public List<BangCell> Cells = new List<BangCell>();
        public double Dpi = 300;
        public int NRows { get { return Rows.Count - 1; } }
        public int NCols { get { return Cols.Count - 1; } }

        public BangTable Scaled(double f)
        {
            Func<int, int> s = v => (int)Math.Round(v * f);
            return new BangTable
            {
                X0 = s(X0), Y0 = s(Y0), X1 = s(X1), Y1 = s(Y1), Cols = Cols.Select(s).ToList(), Rows = Rows.Select(s).ToList(),
                Cells = Cells.Select(c => new BangCell { R = c.R, C = c.C, Rs = c.Rs, Cs = c.Cs, X0 = s(c.X0), Y0 = s(c.Y0), X1 = s(c.X1), Y1 = s(c.Y1) }).ToList(),
                Dpi = Dpi * f,
            };
        }
    }

    /// <summary>Tìm bảng KẺ KHUNG trên ảnh trang và dựng lại thành bảng markdown – bản C# của bang_bieu.py (cùng thuật
    /// toán, cùng thông số; xem chú thích ở đó).</summary>
    public static class BangBieu
    {
        public const string MergeLeft = "<<", MergeUp = "^^";
        static readonly Regex Numeric = new Regex(@"^[\d\s.,%()/+\-–:]*$");

        // ------------------------------------------------------------------------------------------------
        // Mặt nạ: tiện ích byte
        // ------------------------------------------------------------------------------------------------
        static byte[] Transpose(byte[] d, int w, int h)
        {
            var o = new byte[d.Length];
            for (int y = 0; y < h; y++)
                for (int x = 0; x < w; x++) o[x * h + y] = d[y * w + x];
            return o;
        }

        /// <summary>Như Pillow MaxFilter(size): giá trị lớn nhất trong ô vuông size x size (tách hai chiều, mép lặp).</summary>
        static byte[] MaxFilter(byte[] d, int w, int h, int size)
        {
            int r = size / 2;
            var tmp = new byte[d.Length];
            for (int y = 0; y < h; y++)
                for (int x = 0; x < w; x++)
                {
                    byte m = 0;
                    for (int k = Math.Max(0, x - r); k <= Math.Min(w - 1, x + r); k++) if (d[y * w + k] > m) m = d[y * w + k];
                    tmp[y * w + x] = m;
                }
            var o = new byte[d.Length];
            for (int y = 0; y < h; y++)
                for (int x = 0; x < w; x++)
                {
                    byte m = 0;
                    for (int k = Math.Max(0, y - r); k <= Math.Min(h - 1, y + r); k++) if (tmp[k * w + x] > m) m = tmp[k * w + x];
                    o[y * w + x] = m;
                }
            return o;
        }

        /// <summary>Các đoạn kẻ theo từng hàng (như _long_runs): đen dài từ minLen, khe hở trắng tới gap nếu đen chiếm &gt;= 75%.</summary>
        static IEnumerable<int[]> LongRuns(byte[] data, int w, int h, int minLen, int gap)
        {
            int probe = Math.Max(minLen / 6, 3);
            for (int y = 0; y < h; y++)
            {
                int o = y * w;
                bool hasProbe = false;
                for (int x = 0, run = 0; x < w; x++)
                {
                    run = data[o + x] != 0 ? run + 1 : 0;
                    if (run >= probe) { hasProbe = true; break; }
                }
                if (!hasProbe) continue;
                int i = 0;
                while (i < w)
                {
                    if (data[o + i] == 0) { i++; continue; }
                    int a = i, black = 0;
                    while (i < w && data[o + i] != 0) { i++; black++; }
                    while (true)                                       // \x00{1,gap}\xff+ lặp lại (tham lam)
                    {
                        int z = i;
                        while (z < w && data[o + z] == 0 && z - i < gap + 1) z++;
                        int zeros = z - i;
                        if (zeros >= 1 && zeros <= gap && z < w && data[o + z] != 0)
                        {
                            i = z;
                            while (i < w && data[o + i] != 0) { i++; black++; }
                        }
                        else break;
                    }
                    int b = i;
                    if (b - a >= minLen && black >= 0.75 * (b - a)) yield return new[] { y, a, b };
                }
            }
        }

        static byte[] Bridge(byte[] src, int w, int h, int gap, int seg)
        {
            var d = (byte[])src.Clone();
            for (int y = 0; y < h; y++)
            {
                int o = y * w, prevEnd = -1, x = 0;
                while (x < w)
                {
                    if (src[o + x] == 0) { x++; continue; }
                    int a = x;
                    while (x < w && src[o + x] != 0) x++;
                    if (x - a < seg) continue;
                    if (prevEnd >= 0 && a - prevEnd > 0 && a - prevEnd <= gap)
                        for (int k = prevEnd; k < a; k++) d[o + k] = 255;
                    prevEnd = x;
                }
            }
            return d;
        }

        static byte[] Snap(byte[] src, byte[] other, int w, int h, int dd)
        {
            var d = (byte[])src.Clone();
            for (int y = 0; y < h; y++)
            {
                int o = y * w, x = 0;
                var runs = new List<int[]>();
                while (x < w)
                {
                    if (src[o + x] == 0) { x++; continue; }
                    int a0 = x;
                    while (x < w && src[o + x] != 0) x++;
                    runs.Add(new[] { a0, x });
                }
                // Python duyệt các đoạn của hàng đã sửa dần (bytes(data) chụp lúc đầu hàng) – đoạn lấy từ hàng gốc của
                // lần duyệt này; các hàng trước đã sửa không ảnh hưởng vì mỗi hàng chỉ sửa chính nó.
                foreach (var r in runs)
                {
                    int a = r[0], b = r[1];
                    if (b - a < 2 * dd) continue;
                    foreach (int yy in new[] { y, y - 1, y + 1 })
                    {
                        if (yy < 0 || yy >= h) continue;
                        int end = Math.Min(b + dd, w), k = -1;
                        for (int t = b; t < end; t++) if (other[yy * w + t] != 0) { k = t - b; break; }
                        if (k > 0) { for (int t = 0; t <= k; t++) d[o + b + t] = 255; break; }
                    }
                    foreach (int yy in new[] { y, y - 1, y + 1 })
                    {
                        if (yy < 0 || yy >= h) continue;
                        int st = Math.Max(a - dd, 0), len = a - st, k = -1;
                        for (int t = a - 1; t >= st; t--) if (other[yy * w + t] != 0) { k = t - st; break; }
                        if (k >= 0 && k < len - 1) { for (int t = st + k; t < a; t++) d[o + t] = 255; break; }
                    }
                }
            }
            return d;
        }

        /// <summary>Thành phần liên thông 4 hướng của điểm bật (on) / tắt trong vùng; [trái, trên, phải, dưới, số điểm].</summary>
        static List<int[]> Components(byte[] mask, int w, int bx0, int by0, int bx1, int by1, bool on)
        {
            var parent = new List<int>();
            var runs = new List<int[]>();
            Func<int, int> find = null;
            find = i => { while (parent[i] != i) { parent[i] = parent[parent[i]]; i = parent[i]; } return i; };
            var prev = new List<int>();
            for (int y = by0; y < by1; y++)
            {
                var cur = new List<int>();
                int j = 0, x = bx0;
                while (x < bx1)
                {
                    bool v = mask[y * w + x] != 0;
                    if (v != on) { x++; continue; }
                    int a = x;
                    while (x < bx1 && (mask[y * w + x] != 0) == on) x++;
                    int b = x, i = runs.Count;
                    runs.Add(new[] { y, a, b });
                    parent.Add(i);
                    while (j < prev.Count && runs[prev[j]][2] <= a) j++;
                    for (int k = j; k < prev.Count && runs[prev[k]][1] < b; k++)
                    {
                        int ra = find(i), rb = find(prev[k]);
                        if (ra != rb) parent[Math.Max(ra, rb)] = Math.Min(ra, rb);
                    }
                    cur.Add(i);
                }
                prev = cur;
            }
            var comps = new Dictionary<int, int[]>();
            var order = new List<int>();
            for (int i = 0; i < runs.Count; i++)
            {
                int r = find(i), y = runs[i][0], a = runs[i][1], b = runs[i][2];
                int[] c;
                if (!comps.TryGetValue(r, out c)) { comps[r] = new[] { a, y, b, y + 1, b - a }; order.Add(r); }
                else { c[0] = Math.Min(c[0], a); c[1] = Math.Min(c[1], y); c[2] = Math.Max(c[2], b); c[3] = Math.Max(c[3], y + 1); c[4] += b - a; }
            }
            return order.Select(r => comps[r]).ToList();
        }

        static List<List<double>> Cluster(IEnumerable<double> values, double tol)
        {
            var o = new List<List<double>>();
            foreach (double v in values.OrderBy(x => x))
            {
                if (o.Count > 0 && v - o[o.Count - 1][o[o.Count - 1].Count - 1] <= tol) o[o.Count - 1].Add(v);
                else o.Add(new List<double> { v });
            }
            return o;
        }

        static int Index(List<List<double>> groups, double v)
        {
            for (int i = 0; i < groups.Count; i++) if (groups[i][0] <= v && v <= groups[i][groups[i].Count - 1]) return i;
            int best = 0; double bd = double.MaxValue;
            for (int i = 0; i < groups.Count; i++)
            {
                double d = groups[i].Min(g => Math.Abs(v - g));
                if (d < bd) { bd = d; best = i; }
            }
            return best;
        }

        // ------------------------------------------------------------------------------------------------
        // Tìm bảng
        // ------------------------------------------------------------------------------------------------
        public static List<BangTable> Detect(GrayImage gray, double dpi)
        {
            int W = gray.Width, H = gray.Height;
            if (dpi <= 0) dpi = 300;
            int f = Math.Max(1, (int)Math.Round(dpi / 100));
            int w = (W + f - 1) / f, h = (H + f - 1) / f;
            var black = new byte[W * H];
            for (int i = 0; i < black.Length; i++) black[i] = gray.Data[i] < 150 ? (byte)255 : (byte)0;
            int minLen = Math.Max((int)(dpi * 0.3), 30), minLenV = Math.Max((int)(dpi * 0.25), 20), gap = Math.Max((int)(dpi * 0.04), 2);
            var hmask = new byte[w * h];
            foreach (var r in LongRuns(black, W, H, minLen, gap))
            {
                int y = r[0] / f, a = r[1] / f, b = (r[2] - 1) / f;
                for (int x = a; x <= b; x++) hmask[y * w + x] = 255;
            }
            var vmask = new byte[w * h];                       // theo ảnh đã xoay: hàng = cột của trang (h điểm mỗi hàng)
            foreach (var r in LongRuns(Transpose(black, W, H), H, W, minLenV, gap))
            {
                int x = r[0] / f, a = r[1] / f, b = (r[2] - 1) / f;
                for (int y = a; y <= b; y++) vmask[x * h + y] = 255;
            }
            if (!hmask.Any(v => v != 0) || !vmask.Any(v => v != 0)) return new List<BangTable>();
            int bridge = Math.Max((int)(dpi * 0.5 / f), 4), snap = Math.Max((int)(dpi * 0.1 / f), 3);
            var hl = Bridge(hmask, w, h, bridge, Math.Max((int)(dpi * 0.3 / f), 4));
            var vl = Bridge(vmask, h, w, bridge, Math.Max((int)(dpi * 0.2 / f), 4));
            var hl2 = Snap(hl, Transpose(vl, h, w), w, h, snap);
            vl = Snap(vl, Transpose(hl, w, h), h, w, snap);
            var vlN = Transpose(vl, h, w);
            var lines = new byte[w * h];
            for (int i = 0; i < lines.Length; i++) lines[i] = Math.Max(hl2[i], vlN[i]);
            var closed = MaxFilter(lines, w, h, 5);
            double tol = Math.Max(3.0, dpi * 0.08 / f);
            var tables = new List<BangTable>();
            foreach (var comp in Components(closed, w, 0, 0, w, h, true))
            {
                int bx0 = comp[0], by0 = comp[1], bx1 = comp[2], by1 = comp[3];
                if (bx1 - bx0 < dpi * 0.8 / f || by1 - by0 < dpi * 0.25 / f) continue;
                var cells = new List<int[]>();
                foreach (var c in Components(closed, w, bx0, by0, bx1, by1, false))
                {
                    if (c[0] == bx0 || c[1] == by0 || c[2] == bx1 || c[3] == by1) continue;
                    if (c[2] - c[0] < 3 || c[3] - c[1] < 3) continue;
                    cells.Add(new[] { c[0], c[1], c[2], c[3] });
                }
                if (cells.Count < 2) continue;
                if (cells.Any(c => (c[3] - c[1]) * f > 0.5 * H)) continue;
                var colg = Cluster(cells.SelectMany(c => new double[] { c[0], c[2] }), tol);
                var rowg = Cluster(cells.SelectMany(c => new double[] { c[1], c[3] }), tol);
                if (colg.Count < 2 || rowg.Count < 2) continue;
                int ncols = colg.Count - 1, nrows = rowg.Count - 1;
                if (ncols < 2) continue;
                int ux0 = cells.Min(c => c[0]), uy0 = cells.Min(c => c[1]), ux1 = cells.Max(c => c[2]), uy1 = cells.Max(c => c[3]);
                long area = cells.Sum(c => (long)(c[2] - c[0]) * (c[3] - c[1]));
                if (area < 0.6 * (ux1 - ux0) * (uy1 - uy0)) continue;
                if ((ux1 - ux0) * f < 2.5 * dpi && nrows <= 3) continue;
                var cols = colg.Select(g => (int)Math.Round(g.Sum() / g.Count * f)).ToList();
                var rows = rowg.Select(g => (int)Math.Round(g.Sum() / g.Count * f)).ToList();
                var taken = new bool[nrows, ncols];
                var outCells = new List<BangCell>();
                foreach (var c in cells.OrderBy(c => c[1]).ThenBy(c => c[0]))
                {
                    int c0 = Index(colg, c[0]), c1 = Index(colg, c[2]), r0 = Index(rowg, c[1]), r1 = Index(rowg, c[3]);
                    bool clash = c1 <= c0 || r1 <= r0;
                    for (int r = r0; !clash && r < r1; r++) for (int k = c0; k < c1; k++) if (taken[r, k]) { clash = true; break; }
                    if (clash) continue;
                    for (int r = r0; r < r1; r++) for (int k = c0; k < c1; k++) taken[r, k] = true;
                    outCells.Add(new BangCell { R = r0, C = c0, Rs = r1 - r0, Cs = c1 - c0, X0 = c[0] * f, Y0 = c[1] * f, X1 = c[2] * f, Y1 = c[3] * f });
                }
                int covered = 0;
                foreach (bool t in taken) if (t) covered++;
                if (covered < 0.7 * nrows * ncols) continue;
                for (int r = 0; r < nrows; r++)
                    for (int k = 0; k < ncols; k++)
                        if (!taken[r, k]) outCells.Add(new BangCell { R = r, C = k, Rs = 1, Cs = 1, X0 = cols[k], Y0 = rows[r], X1 = cols[k + 1], Y1 = rows[r + 1] });
                outCells = outCells.OrderBy(c => c.R).ThenBy(c => c.C).ToList();
                const int pad = 3;
                var tb = new BangTable
                {
                    X0 = Math.Max(ux0 - pad, 0) * f, Y0 = Math.Max(uy0 - pad, 0) * f, X1 = Math.Min((ux1 + pad) * f, W), Y1 = Math.Min((uy1 + pad) * f, H),
                    Cols = cols, Rows = rows, Cells = outCells, Dpi = dpi,
                };
                tables.Add(tb);
            }
            return tables.OrderBy(t => t.Y0).ThenBy(t => t.X0).ToList();
        }

        // ------------------------------------------------------------------------------------------------
        // Gán chữ vào ô, viết bảng dạng markdown
        // ------------------------------------------------------------------------------------------------
        static BangCell CellOf(BangTable t, double cx, double cy)
        {
            BangCell best = null; double dist = 0;
            foreach (var c in t.Cells)
            {
                double d = Math.Max(Math.Max(c.X0 - cx, 0), cx - c.X1) + Math.Max(Math.Max(c.Y0 - cy, 0), cy - c.Y1);
                if (best == null || d < dist) { best = c; dist = d; }
            }
            return best;
        }

        /// <summary>{chỉ số từ: chỉ số bảng} và các dòng markdown của từng bảng (như page_text_parts). ocrStrip(ảnh) -> các từ:
        /// đọc lại ô trống.</summary>
        public static Dictionary<int, int> PageTextParts(List<BangTable> tablesIn, List<TsvWord> words, GrayImage image,
                                                         Func<GrayImage, List<TsvWord>> ocrStrip, out List<List<string>> markdown)
        {
            var tables = tablesIn.Select(t => t.Scaled(1.0)).ToList();    // bản sao: SplitRows sửa ô (đọc kỹ chạy song song)
            for (int ti = 0; ti < tables.Count; ti++) tables[ti].Dpi = tablesIn[ti].Dpi;
            var owner = new Dictionary<int, KeyValuePair<int, BangCell>>();
            var ownerOrder = new List<int>();
            for (int i = 0; i < words.Count; i++)
            {
                var wd = words[i];
                double cx = (wd.Left + wd.Right) / 2.0, cy = (wd.Top + wd.Bottom) / 2.0;
                for (int ti = 0; ti < tables.Count; ti++)
                {
                    var t = tables[ti];
                    if (t.X0 - 4 <= cx && cx <= t.X1 + 4 && t.Y0 - 4 <= cy && cy <= t.Y1 + 4)
                    {
                        owner[i] = new KeyValuePair<int, BangCell>(ti, CellOf(t, cx, cy));
                        ownerOrder.Add(i);
                        break;
                    }
                }
            }
            for (int ti = 0; ti < tables.Count; ti++) SplitRows(tables[ti], ti, words, owner, ownerOrder);
            List<Dictionary<BangCell, int>> numeric;
            var texts = CellTexts(tables, words, owner, ownerOrder, out numeric);
            var bad = new HashSet<int>(Enumerable.Range(0, tables.Count).Where(ti => numeric[ti].Values.Any(n => n >= 3)));
            if (bad.Count > 0)                                  // bảng thiếu kẻ hàng: các từ của nó ra dòng chữ như cũ
            {
                var keep = Enumerable.Range(0, tables.Count).Where(ti => !bad.Contains(ti)).ToList();
                var renum = keep.Select((old, nw) => new KeyValuePair<int, int>(old, nw)).ToDictionary(kv => kv.Key, kv => kv.Value);
                ownerOrder = ownerOrder.Where(i => !bad.Contains(owner[i].Key)).ToList();
                owner = ownerOrder.ToDictionary(i => i, i => new KeyValuePair<int, BangCell>(renum[owner[i].Key], owner[i].Value));
                tables = keep.Select(ti => tables[ti]).ToList();
                texts = keep.Select(ti => texts[ti]).ToList();
            }
            if (image != null && ocrStrip != null) FillEmpty(tables, texts, image, ocrStrip);
            markdown = tables.Select((t, i) => Markdown(t, texts[i])).ToList();
            return ownerOrder.ToDictionary(i => i, i => owner[i].Key);
        }

        static readonly Regex Item = new Regex(@"^([-–+•]\s|\d{1,2}[.)]\s|[a-zđ][.)]\s)");
        static readonly Regex LineJunk = new Regex(@"^[|\[\]!lI1/\\]{1,3}$");
        static readonly Regex Digit = new Regex(@"\d");

        /// <summary>Như split_rows: tách ô gộp nhiều hàng do kẻ hàng in mờ / mất.</summary>
        static void SplitRows(BangTable t, int ti, List<TsvWord> words, Dictionary<int, KeyValuePair<int, BangCell>> owner, List<int> ownerOrder)
        {
            var newCells = new List<BangCell>();
            foreach (var c in t.Cells)
            {
                if (c.Rs < 2) { newCells.Add(c); continue; }
                var ids = ownerOrder.Where(i => owner[i].Key == ti && owner[i].Value == c).ToList();
                var ws = ids.Select(i => words[i]).ToList();
                var cuts = new List<int>();
                if (ws.Count > 0)
                {
                    int hgt = ws.Select(w => w.Bottom - w.Top).OrderBy(x => x).ElementAt(ws.Count / 2);
                    for (int r = c.R + 1; r < c.R + c.Rs; r++)
                    {
                        int b = t.Rows[r];
                        var above = ws.Where(w => (w.Top + w.Bottom) / 2.0 < b).ToList();
                        var below = ws.Where(w => (w.Top + w.Bottom) / 2.0 >= b).ToList();
                        if (above.Count > 0 && below.Count > 0 && !ws.Any(w => w.Top < b && b < w.Bottom)
                            && below.Min(w => w.Top) - above.Max(w => w.Bottom) >= hgt)
                            cuts.Add(r);
                    }
                }
                if (cuts.Count == 0) { newCells.Add(c); continue; }
                var bounds = new List<int> { c.R };
                bounds.AddRange(cuts);
                bounds.Add(c.R + c.Rs);
                var pieces = new List<BangCell>();
                for (int k = 0; k < bounds.Count - 1; k++)
                {
                    int r0 = bounds[k], r1 = bounds[k + 1];
                    pieces.Add(new BangCell
                    {
                        R = r0, C = c.C, Rs = r1 - r0, Cs = c.Cs, X0 = c.X0, X1 = c.X1,
                        Y0 = r0 == c.R ? c.Y0 : t.Rows[r0], Y1 = r1 == c.R + c.Rs ? c.Y1 : t.Rows[r1],
                    });
                }
                foreach (int i in ids)
                {
                    double cy = (words[i].Top + words[i].Bottom) / 2.0;
                    var p = pieces.FirstOrDefault(pc => cy < t.Rows[pc.R + pc.Rs] || pc == pieces[pieces.Count - 1]) ?? pieces[pieces.Count - 1];
                    owner[i] = new KeyValuePair<int, BangCell>(ti, p);
                }
                newCells.AddRange(pieces);
            }
            t.Cells = newCells.OrderBy(c => c.R).ThenBy(c => c.C).ToList();
        }

        static List<Dictionary<BangCell, string>> CellTexts(List<BangTable> tables, List<TsvWord> words, Dictionary<int, KeyValuePair<int, BangCell>> owner,
                                                            List<int> ownerOrder, out List<Dictionary<BangCell, int>> numeric)
        {
            var texts = tables.Select(_ => new Dictionary<BangCell, string>()).ToList();
            numeric = tables.Select(_ => new Dictionary<BangCell, int>()).ToList();
            var groups = new Dictionary<BangCell, List<TsvWord>>();
            var groupOrder = new List<KeyValuePair<int, BangCell>>();
            foreach (int i in ownerOrder)
            {
                var kv = owner[i];
                List<TsvWord> l;
                if (!groups.TryGetValue(kv.Value, out l)) { groups[kv.Value] = l = new List<TsvWord>(); groupOrder.Add(kv); }
                l.Add(words[i]);
            }
            foreach (var kv in groupOrder)
            {
                var cell = kv.Value;
                var ws = groups[cell].Where(w => !(LineJunk.IsMatch(w.Text) && !(cell.X0 <= (w.Left + w.Right) / 2.0 && (w.Left + w.Right) / 2.0 <= cell.X1))).ToList();
                var lines = new Dictionary<string, List<TsvWord>>();
                var lineOrder = new List<string>();
                foreach (var wd in ws)
                {
                    List<TsvWord> l;
                    if (!lines.TryGetValue(wd.Key, out l)) { lines[wd.Key] = l = new List<TsvWord>(); lineOrder.Add(wd.Key); }
                    l.Add(wd);
                }
                var ordered = lineOrder.Select(k => lines[k]).OrderBy(l => l.Min(x => x.Top)).ToList();
                var textsLn = ordered.Select(l => string.Join(" ", l.OrderBy(x => x.Left).Select(x => x.Text).ToArray())).ToList();
                var sb = new System.Text.StringBuilder();
                for (int k = 0; k < textsLn.Count; k++)
                {
                    if (k > 0) sb.Append(Item.IsMatch(textsLn[k]) ? "<br>" : " ");
                    sb.Append(textsLn[k]);
                }
                texts[kv.Key][cell] = sb.ToString().Replace("|", "/").Trim();
                numeric[kv.Key][cell] = textsLn.Count(t => Digit.IsMatch(t) && Numeric.IsMatch(t));
            }
            return texts;
        }

        static void FillEmpty(List<BangTable> tables, List<Dictionary<BangCell, string>> texts, GrayImage gray, Func<GrayImage, List<TsvWord>> ocrStrip)
        {
            var crops = new List<Tuple<int, BangCell, GrayImage>>();
            for (int ti = 0; ti < tables.Count; ti++)
                foreach (var c in tables[ti].Cells)
                {
                    string s;
                    if (texts[ti].TryGetValue(c, out s) && s.Length > 0) continue;
                    if (c.X1 - c.X0 < 8 || c.Y1 - c.Y0 < 8) continue;
                    var crop = Crop(gray, c.X0 + 2, c.Y0 + 2, c.X1 - 2, c.Y1 - 2);
                    if (!crop.Data.Any(v => v < 128)) continue;
                    crops.Add(Tuple.Create(ti, c, crop));
                }
            if (crops.Count == 0) return;
            int gap = crops.Max(x => x.Item3.Height) / 2 + 20;
            int width = crops.Max(x => x.Item3.Width) + 40;
            int height = crops.Sum(x => x.Item3.Height + gap) + gap;
            var strip = new GrayImage(width, height);
            for (int i = 0; i < strip.Data.Length; i++) strip.Data[i] = 255;
            var spans = new List<Tuple<int, int, int, BangCell>>();
            int yy = gap;
            foreach (var x in crops)
            {
                var cr = x.Item3;
                for (int r = 0; r < cr.Height; r++) Buffer.BlockCopy(cr.Data, r * cr.Width, strip.Data, (yy + r) * width + 20, cr.Width);
                spans.Add(Tuple.Create(yy, yy + cr.Height, x.Item1, x.Item2));
                yy += cr.Height + gap;
            }
            var found = new Dictionary<BangCell, List<Tuple<int, int, string>>>();
            var foundOrder = new List<Tuple<int, BangCell>>();
            foreach (var wd in ocrStrip(strip))
            {
                double cy = (wd.Top + wd.Bottom) / 2.0;
                foreach (var sp in spans)
                    if (sp.Item1 - gap / 2.0 <= cy && cy <= sp.Item2 + gap / 2.0)
                    {
                        List<Tuple<int, int, string>> l;
                        if (!found.TryGetValue(sp.Item4, out l)) { found[sp.Item4] = l = new List<Tuple<int, int, string>>(); foundOrder.Add(Tuple.Create(sp.Item3, sp.Item4)); }
                        l.Add(Tuple.Create(wd.Top, wd.Left, wd.Text));
                        break;
                    }
            }
            foreach (var k in foundOrder)
            {
                var ws = found[k.Item2].OrderBy(t => t.Item1).ThenBy(t => t.Item2).ThenBy(t => t.Item3, StringComparer.Ordinal);
                texts[k.Item1][k.Item2] = string.Join(" ", ws.Select(t => t.Item3).ToArray()).Replace("|", "/").Trim();
            }
        }

        /// <summary>Như Pillow crop: ngoài ảnh là 0 (đen).</summary>
        static GrayImage Crop(GrayImage g, int x0, int y0, int x1, int y1)
        {
            int cw = Math.Max(x1 - x0, 0), ch = Math.Max(y1 - y0, 0);
            var o = new GrayImage(cw, ch);
            for (int y = 0; y < ch; y++)
                for (int x = 0; x < cw; x++)
                {
                    int sx = x0 + x, sy = y0 + y;
                    o.Data[y * cw + x] = sx >= 0 && sy >= 0 && sx < g.Width && sy < g.Height ? g.Data[sy * g.Width + sx] : (byte)0;
                }
            return o;
        }

        static List<string> Markdown(BangTable t, Dictionary<BangCell, string> texts)
        {
            var grid = new string[t.NRows, t.NCols];
            for (int r = 0; r < t.NRows; r++) for (int k = 0; k < t.NCols; k++) grid[r, k] = "";
            foreach (var c in t.Cells)
            {
                for (int r = c.R; r < c.R + c.Rs; r++)
                    for (int k = c.C; k < c.C + c.Cs; k++)
                        grid[r, k] = r > c.R ? MergeUp : k > c.C ? MergeLeft : "";
                string s;
                grid[c.R, c.C] = texts.TryGetValue(c, out s) ? s : "";
            }
            var dashes = Enumerable.Range(0, t.NCols).Select(k => new string('-', Math.Max(3, (int)Math.Round((t.Cols[k + 1] - t.Cols[k]) / t.Dpi * 25.4 / 2))));
            string sep = "|" + string.Join("|", dashes.ToArray()) + "|";
            var rows = Enumerable.Range(0, t.NRows).Select(r => "| " + string.Join(" | ", Enumerable.Range(0, t.NCols).Select(k => grid[r, k]).ToArray()) + " |").ToList();
            var first = Enumerable.Range(0, t.NCols).Select(k => grid[0, k]).Where(x => x != MergeLeft && x != MergeUp).ToList();
            var filled = first.Where(x => x.Length > 0).ToList();
            bool header = t.NRows >= 2 && filled.Count * 2 >= first.Count && !filled.Any(x => Numeric.IsMatch(x));
            var res = new List<string>();
            if (header) { res.Add(rows[0]); res.Add(sep); res.AddRange(rows.Skip(1)); }
            else { res.Add(sep); res.AddRange(rows); }
            return res;
        }
    }
}
