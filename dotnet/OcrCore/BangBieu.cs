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
        public int Nest;                        // > 0: thuộc ô ngoài có bảng con, số thứ tự ô ngoài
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
                Cells = Cells.Select(c => new BangCell { R = c.R, C = c.C, Rs = c.Rs, Cs = c.Cs, X0 = s(c.X0), Y0 = s(c.Y0), X1 = s(c.X1), Y1 = s(c.Y1), Nest = c.Nest }).ToList(),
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

        static byte[] Bridge(byte[] src, int w, int h, int gap, int seg, Func<int, int, int, bool> ok = null)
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
                    if (prevEnd >= 0 && a - prevEnd > 0 && a - prevEnd <= gap && (ok == null || ok(y, prevEnd, a)))
                        for (int k = prevEnd; k < a; k++) d[o + k] = 255;
                    prevEnd = x;
                }
            }
            return d;
        }

        static byte[] Snap(byte[] src, byte[] other, int w, int h, int dd, int far = 0, Func<int, int, int, bool> ok = null)
        {
            var d = (byte[])src.Clone();
            // như _snap: thử trong dd; không tới thì thử xa tới far nếu ok(hàng, đầu, cuối) – chỗ hở còn vết mực
            var tries = new List<KeyValuePair<int, Func<int, int, int, bool>>> { new KeyValuePair<int, Func<int, int, int, bool>>(dd, null) };
            if (far > dd && ok != null) tries.Add(new KeyValuePair<int, Func<int, int, int, bool>>(far, ok));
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
                    bool done = false;
                    foreach (var tr in tries)
                        foreach (int yy in new[] { y, y - 1, y + 1 })
                        {
                            if (done || yy < 0 || yy >= h) continue;
                            int end = Math.Min(b + tr.Key, w), k = -1;
                            for (int t = b; t < end; t++) if (other[yy * w + t] != 0) { k = t - b; break; }
                            if (k > 0 && (tr.Value == null || tr.Value(y, b, b + k))) { for (int t = 0; t <= k; t++) d[o + b + t] = 255; done = true; }
                        }
                    done = false;
                    foreach (var tr in tries)
                        foreach (int yy in new[] { y, y - 1, y + 1 })
                        {
                            if (done || yy < 0 || yy >= h) continue;
                            int st = Math.Max(a - tr.Key, 0), len = a - st, k = -1;
                            for (int t = a - 1; t >= st; t--) if (other[yy * w + t] != 0) { k = t - st; break; }
                            if (k >= 0 && k < len - 1 && (tr.Value == null || tr.Value(y, st + k + 1, a)))
                            {
                                for (int t = st + k; t < a; t++) d[o + t] = 255;
                                done = true;
                            }
                        }
                }
            }
            return d;
        }

        /// <summary>Như _thicken: mặt nạ kẻ (theo hàng, w×h) dày thêm một hàng mỗi bên.</summary>
        static byte[] Thicken(byte[] src, int w, int h)
        {
            var d = (byte[])src.Clone();
            for (int y = 0; y < h; y++)
                for (int x = 0; x < w; x++)
                {
                    if (y + 1 < h && src[(y + 1) * w + x] > d[y * w + x]) d[y * w + x] = src[(y + 1) * w + x];
                    if (y > 0 && src[(y - 1) * w + x] > d[y * w + x]) d[y * w + x] = src[(y - 1) * w + x];
                }
            return d;
        }

        /// <summary>Thành phần liên thông 4 hướng của điểm bật (on) / tắt trong vùng; [trái, trên, phải, dưới, số điểm].</summary>
        static List<int[]> Components(byte[] mask, int w, int bx0, int by0, int bx1, int by1, bool on)
        {
            List<Dictionary<int, int>> unused;
            return Components(mask, w, bx0, by0, bx1, by1, on, false, out unused);
        }

        /// <summary>Như trên; profile: thêm cho mỗi thành phần {hàng: đoạn dài nhất}.</summary>
        static List<int[]> Components(byte[] mask, int w, int bx0, int by0, int bx1, int by1, bool on, bool profile,
            out List<Dictionary<int, int>> profiles)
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
            var profs = new Dictionary<int, Dictionary<int, int>>();
            var order = new List<int>();
            for (int i = 0; i < runs.Count; i++)
            {
                int r = find(i), y = runs[i][0], a = runs[i][1], b = runs[i][2];
                int[] c;
                if (!comps.TryGetValue(r, out c)) { comps[r] = new[] { a, y, b, y + 1, b - a }; order.Add(r); profs[r] = new Dictionary<int, int>(); }
                else { c[0] = Math.Min(c[0], a); c[1] = Math.Min(c[1], y); c[2] = Math.Max(c[2], b); c[3] = Math.Max(c[3], y + 1); c[4] += b - a; }
                if (profile)
                {
                    int old;
                    profs[r].TryGetValue(y, out old);
                    profs[r][y] = Math.Max(old, b - a);
                }
            }
            profiles = order.Select(r => profs[r]).ToList();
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

        /// <summary>Chỉ giữ đoạn mảnh (như _thin): hai hàng cách t điểm ảnh trên và dưới đều trắng quá nửa – dòng chữ in
        /// đậm (đoạn chạy giữa thân chữ) thì không.</summary>
        static List<int[]> Thin(byte[] data, int w, int h, List<int[]> runs, int t)
        {
            var o = new List<int[]>();
            foreach (var r in runs)
            {
                int y = r[0], a = r[1], b = r[2];
                if (y - t < 0 || y + t >= h) continue;
                int up = 0, down = 0;
                for (int x = a; x < b; x++)
                {
                    if (data[(y - t) * w + x] == 255) up++;
                    if (data[(y + t) * w + x] == 255) down++;
                }
                if (up < 0.5 * (b - a) && down < 0.5 * (b - a)) o.Add(r);
            }
            return o;
        }

        /// <summary>Như _touch: đoạn (hàng r, x0..x1 của mặt nạ w×h) nối liền kẻ cùng chiều (hàng kề, đầu cách không quá
        /// reach) hoặc (other khác null) cả hai đầu chạm kẻ vuông góc – other theo ảnh xoay: other[x * ow + y].</summary>
        static bool Touch(byte[] mask, int w, int h, int r, int x0, int x1, byte[] other, int ow, int reach)
        {
            int lo = Math.Max(x0 - reach, 0), hi = Math.Min(x1 + reach, w);
            for (int rr = r - 1; rr <= r + 1; rr++)
            {
                if (rr < 0 || rr >= h) continue;
                for (int x = lo; x < hi; x++) if (mask[rr * w + x] != 0) return true;
            }
            if (other == null) return false;
            int ya = Math.Max(r - 1, 0), yb = Math.Min(r + 2, ow);
            Func<int, int, bool> hit = (xa, xb) =>
            {
                for (int x = Math.Max(xa, 0); x < Math.Min(xb, w); x++)
                    for (int y = ya; y < yb; y++) if (other[x * ow + y] != 0) return true;
                return false;
            };
            return hit(x0 - 2, x0 + 2) && hit(x1 - 2, x1 + 2);
        }

        /// <summary>Ghi các đoạn kẻ (như _mark) vào hai mặt nạ thu nhỏ f lần: masks[0] kẻ ngang (w×h), masks[1] kẻ dọc theo
        /// ảnh xoay (h×w). Đoạn ngắn hơn alones[k] chỉ ghi khi nối liền kẻ đã có (Touch; perp: cả hai đầu chạm kẻ vuông góc).</summary>
        static void Mark(byte[][] masks, int[][] dims, int f, List<int[]>[] runs, int[] alones, int reach, bool perp)
        {
            var pending = new List<int[]>();
            for (int k = 0; k < 2; k++)
            {
                int mw = dims[k][0];
                foreach (var r in runs[k])
                {
                    int row = r[0] / f, x0 = r[1] / f, x1 = (r[2] - 1) / f + 1;
                    if (r[2] - r[1] >= alones[k]) { for (int x = x0; x < x1; x++) masks[k][row * mw + x] = 255; }
                    else pending.Add(new[] { k, row, x0, x1 });
                }
            }
            while (pending.Count > 0)
            {
                var rest = new List<int[]>();
                foreach (var p in pending)
                {
                    int k = p[0], row = p[1], x0 = p[2], x1 = p[3], o = 1 - k, mw = dims[k][0], mh = dims[k][1];
                    if (Touch(masks[k], mw, mh, row, x0, x1, perp ? masks[o] : null, dims[o][0], reach))
                        for (int x = x0; x < x1; x++) masks[k][row * mw + x] = 255;
                    else rest.Add(p);
                }
                if (rest.Count == pending.Count) break;
                pending = rest;
            }
        }

        /// <summary>Như _drop_empty_lines: bỏ cột (hàng) không có ô thật nào bắt đầu ở đó – khe hẹp giữa bảng con và kẻ
        /// ô ngoài, chỉ có ô gộp đi qua và ô trống: gộp vào cột (hàng) bên trái (trên).</summary>
        static void DropEmptyLines(List<BangCell> cells, List<int> cols, List<int> rows)
        {
            for (int k = cols.Count - 2; k > 0; k--)
            {
                if (cells.Any(c => c.C == k)) continue;
                cols.RemoveAt(k);
                foreach (var c in cells)
                {
                    if (c.C < k && k < c.C + c.Cs) c.Cs--;
                    else if (c.C > k) c.C--;
                }
            }
            for (int k = rows.Count - 2; k > 0; k--)
            {
                if (cells.Any(c => c.R == k)) continue;
                rows.RemoveAt(k);
                foreach (var c in cells)
                {
                    if (c.R < k && k < c.R + c.Rs) c.Rs--;
                    else if (c.R > k) c.R--;
                }
            }
        }

        /// <summary>Như _split_groups: nhóm chứa cả đầu lẫn cuối của cùng một ô thì tách ở khe lớn nhất trong nhóm.</summary>
        static List<List<double>> SplitGroups(List<List<double>> groups, List<double[]> spans)
        {
            var o = new List<List<double>>();
            var todo = new List<List<double>>(groups);
            while (todo.Count > 0)
            {
                var g = todo[0];
                todo.RemoveAt(0);
                if (g.Count > 1 && spans.Any(s => g[0] <= s[0] && s[1] <= g[g.Count - 1]))
                {
                    int k = 1;
                    for (int i = 2; i < g.Count; i++) if (g[i] - g[i - 1] > g[k] - g[k - 1]) k = i;
                    todo.InsertRange(0, new[] { g.GetRange(0, k), g.GetRange(k, g.Count - k) });
                }
                else o.Add(g);
            }
            return o;
        }

        /// <summary>Ô có bảng con nằm trong (như _bands): tách thành các dải hàng trắng liền một đoạn chạy hết bề ngang ô.</summary>
        static IEnumerable<int[]> Bands(int[] c, Dictionary<int, int> prof)
        {
            int cx0 = c[0], cy0 = c[1], cx1 = c[2], cy1 = c[3];
            if (c[4] >= 0.9 * (cx1 - cx0) * (cy1 - cy0)) return new[] { new[] { cx0, cy0, cx1, cy1 } };
            double full = 0.8 * (cx1 - cx0);
            var o = new List<int[]>();
            int start = -1;
            for (int y = cy0; y <= cy1; y++)
            {
                int run;
                if (y < cy1 && prof.TryGetValue(y, out run) && run >= full) { if (start < 0) start = y; }
                else if (start >= 0)
                {
                    if (y - start >= 3) o.Add(new[] { cx0, start, cx1, y });
                    start = -1;
                }
            }
            if (o.Count == 0) o.Add(new[] { cx0, cy0, cx1, cy1 });
            return o;
        }

        /// <summary>Như _inner_frames: khung các bảng con nằm trong ô (hai kẻ dọc cùng đầu cùng cuối, mỗi kẻ cách kẻ dọc của bảng ngoài
        /// một khe hẹp không có kẻ ngang đi qua): trái, trên, phải, dưới, kẻ ngoài trái, kẻ ngoài phải.</summary>
        static List<int[]> InnerFrames(byte[] v, byte[] hb, int w, int h, double u, Func<double, int, int, int> ink)
        {
            int far = (int)(10 * u);
            var sides = new[] { new List<int[]>(), new List<int[]>() };
            foreach (var c in Components(v, h, 0, 0, h, w, true))
            {
                int y0 = c[0], x0 = c[1], y1 = c[2], x1 = c[3];
                if (y1 - y0 < 5 * u) continue;
                for (int s = 0; s < 2; s++)
                {
                    int side = s == 0 ? -1 : 1;
                    var outers = new List<int>();
                    var owns = new List<int>();
                    for (int i = 1; i < 10; i++)
                    {
                        int y = y0 + (y1 - y0) * i / 10, x = -1;
                        for (int k = x0; k < x1; k++) if (v[k * h + y] != 0) { x = k; if (side < 0) break; }
                        if (x < 0) continue;
                        for (int d = 1; d <= far; d++)
                        {
                            int q = x + side * d;
                            if (q < 0 || q >= w) break;
                            if (v[q * h + y] != 0) { outers.Add(q); owns.Add(x); break; }
                        }
                    }
                    if (outers.Count < 5) continue;                        // kẻ ngoài có thể đứt quãng
                    outers.Sort();
                    owns.Sort();
                    int outer = outers[outers.Count / 2], own = owns[owns.Count / 2], trim = (int)(1.5 * u);      // hai đầu có thể chạm kẻ ngang của ô ngoài
                    double mid = (outer + own) / 2.0;
                    if (ink(mid, y0, y1) <= 1 || ink(mid, y0 + trim, y1 - trim) == 0) sides[s].Add(new[] { own, y0, y1, outer });
                }
            }
            var o = new List<int[]>();
            for (int s = 0; s < 2; s++)                      // một kẻ liền, kẻ bên kia có thể đứt thành vài đoạn
                foreach (var m0 in sides[s])
                {
                    int side = s == 0 ? -1 : 1, y0 = m0[1], y1 = m0[2];
                    var near = sides[1 - s].Where(q => (q[0] - m0[0]) * side < -25 * u && q[1] >= y0 - 6 * u && q[2] <= y1 + 6 * u).ToList();
                    if (near.Count == 0) continue;
                    var main = near.OrderByDescending(q => q[2] - q[1]).ThenBy(q => q[1]).First();      // đoạn dài nhất và các đoạn thẳng hàng với nó
                    near = near.Where(q => Math.Abs(q[0] - main[0]) <= 4).ToList();
                    int top = near.Min(q => q[1]), bottom = near.Max(q => q[2]);
                    if (Math.Abs(top - y0) > 6 * u || Math.Abs(bottom - y1) > 6 * u || near.Sum(q => q[2] - q[1]) < 0.5 * (y1 - y0)) continue;
                    var a = s == 0 ? m0 : main;
                    var b = s == 0 ? main : m0;
                    int ya = Math.Min(y0, top), yb = Math.Max(y1, bottom), least = int.MaxValue;
                    foreach (int m in new[] { ya, yb - 1 })
                    {
                        int across = 0;
                        for (int x = a[0]; x < b[0]; x++)
                            for (int y = Math.Max(m - 5, 0); y < Math.Min(m + 5, h); y++) if (hb[y * w + x] != 0) { across++; break; }
                        least = Math.Min(least, across);
                    }
                    var fr = new[] { a[0], ya, b[0], yb, a[3], b[3] };
                    if (least >= 0.6 * (b[0] - a[0]) && !o.Any(q => q.SequenceEqual(fr))) o.Add(fr);
                }
            return o;
        }

        sealed class RawCell { public int X0, Y0, X1, Y1, Nest; public int[] In; }       // toạ độ để dựng lưới; In: vùng trong ô

        /// <summary>Như _mark_nested: đánh số các ô bên trong ô ngoài có bảng con, đưa mép bảng con ra sát mép ô ngoài, bỏ các khe trắng.</summary>
        static List<RawCell> MarkNested(List<int[]> cells, List<int[]> frames, double u)
        {
            var o = cells.Select(c => new RawCell { X0 = c[0], Y0 = c[1], X1 = c[2], Y1 = c[3], In = c }).ToList();
            var regions = new List<KeyValuePair<int[], List<int[]>>>();                  // {trên, dưới, kẻ ngoài trái} -> các khung
            foreach (var fr in frames)
            {
                double mid = (fr[1] + fr[3]) / 2.0;
                var near = cells.Where(c => (c[2] <= fr[4] + 3 || c[0] >= fr[5] - 3) && c[1] <= mid && mid <= c[3] && c[1] <= fr[1] + 2.5 * u && c[3] >= fr[3] - 2.5 * u)
                    .OrderBy(c => c[3] - c[1]).ThenBy(c => c[0]).FirstOrDefault();
                if (near == null) continue;
                int at = regions.FindIndex(x => x.Key[0] == near[1] && x.Key[1] == near[3] && Math.Abs(x.Key[2] - fr[4]) <= 10);
                if (at < 0) { at = regions.Count; regions.Add(new KeyValuePair<int[], List<int[]>>(new[] { near[1], near[3], fr[4] }, new List<int[]>())); }
                regions[at].Value.Add(fr);
            }
            for (int n = 1; n <= regions.Count; n++)
            {
                int top = regions[n - 1].Key[0], bottom = regions[n - 1].Key[1], inner = 0;
                var frs = regions[n - 1].Value;
                int left = frs.Min(fr => fr[4]), right = frs.Max(fr => fr[5]);
                var fresh = new List<RawCell>();
                foreach (var c in o)
                {
                    int x0 = c.In[0], y0 = c.In[1], x1 = c.In[2], y1 = c.In[3];
                    double cx = (x0 + x1) / 2.0, cy = (y0 + y1) / 2.0;
                    if (!(left < cx && cx < right && top <= cy && cy <= bottom)) { fresh.Add(c); continue; }
                    var fr = frs.FirstOrDefault(q => q[0] <= cx && cx <= q[2] && q[1] <= cy && cy <= q[3]);
                    if (fr != null)
                    {
                        inner++;
                        fresh.Add(new RawCell { X0 = Math.Abs(x0 - fr[0]) <= 4 ? left + 2 : x0, Y0 = y0, X1 = Math.Abs(x1 - fr[2]) <= 4 ? right - 2 : x1, Y1 = y1, In = c.In, Nest = n });
                    }
                    else if (x1 - x0 >= 0.5 * (right - left) && y1 - y0 >= 2.5 * u)
                        fresh.Add(new RawCell { X0 = left + 2, Y0 = y0, X1 = right - 2, Y1 = y1, In = c.In, Nest = n });
                }
                if (inner < 2) continue;
                var mine = fresh.Where(c => c.Nest == n).ToList();
                int lo = mine.Min(c => c.Y0), hi = mine.Max(c => c.Y1);
                foreach (var c in mine) { if (c.Y0 <= lo + 4) c.Y0 = top; if (c.Y1 >= hi - 4) c.Y1 = bottom; }
                o = fresh;
            }
            return o;
        }

        /// <summary>{số ô ngoài có bảng con: {hàng đầu, cột đầu, hàng cuối, cột cuối}}, theo thứ tự gặp.</summary>
        static List<KeyValuePair<int, int[]>> NestBoxes(List<BangCell> cells)
        {
            return cells.Where(c => c.Nest > 0).GroupBy(c => c.Nest)
                .Select(g => new KeyValuePair<int, int[]>(g.Key, new[] { g.Min(c => c.R), g.Min(c => c.C), g.Max(c => c.R + c.Rs - 1), g.Max(c => c.C + c.Cs - 1) })).ToList();
        }

        // ------------------------------------------------------------------------------------------------
        // Tìm bảng
        // ------------------------------------------------------------------------------------------------
        /// <summary>Điểm ảnh tối hơn mức này là nét kẻ; kẻ mảnh in xám / quét nhạt: thêm lượt LineGray – chỉ nét mảnh, gần
        /// liền, dài từ GrayLen inch (ở ngưỡng này nét chữ đậm «STT» liền thành đoạn ngắn như kẻ) hoặc nối liền kẻ đã có.</summary>
        const int LineDark = 150, LineGray = 210, Faint = 230;
        const double GrayLen = 0.6;

        public static List<BangTable> Detect(GrayImage gray, double dpi)
        {
            int W = gray.Width, H = gray.Height;
            if (dpi <= 0) dpi = 300;
            int f = Math.Max(1, (int)Math.Round(dpi / 100));
            int w = (W + f - 1) / f, h = (H + f - 1) / f;
            int minLen = Math.Max((int)(dpi * 0.3), 30), minLenV = Math.Max((int)(dpi * 0.25), 20), gap = Math.Max((int)(dpi * 0.04), 2);
            int longLen = Math.Max((int)(dpi * GrayLen), minLen), aloneH = Math.Max((int)(dpi * 0.4), minLen);
            int thin = Math.Max((int)(dpi * 0.02), 2);
            var hmask = new byte[w * h];
            var vmask = new byte[w * h];                       // theo ảnh đã xoay: hàng = cột của trang (h điểm mỗi hàng)
            var black = new byte[W * H];
            foreach (int level in new[] { LineDark, LineGray })
            {
                for (int i = 0; i < black.Length; i++) black[i] = gray.Data[i] < level ? (byte)255 : (byte)0;
                var vd = Transpose(black, W, H);
                int g = level == LineDark ? gap : 2;
                var runs = new[] { LongRuns(black, W, H, minLen, g).ToList(), LongRuns(vd, H, W, minLenV, g).ToList() };
                if (level == LineGray) runs = new[] { Thin(black, W, H, runs[0], thin), Thin(vd, H, W, runs[1], thin) };
                Mark(new[] { hmask, vmask }, new[] { new[] { w, h }, new[] { h, w } }, f, runs,
                    level == LineGray ? new[] { longLen, longLen } : new[] { aloneH, minLenV }, gap / f + 1, level != LineGray);
            }
            if (!hmask.Any(v => v != 0) || !vmask.Any(v => v != 0)) return new List<BangTable>();
            int bridge = Math.Max((int)(dpi * 0.5 / f), 4), snap = Math.Max((int)(dpi * 0.1 / f), 3);
            var hl = Bridge(hmask, w, h, bridge, Math.Max((int)(dpi * 0.3 / f), 4));
            // chỗ hở kẻ dọc còn vết mực (kẻ mờ) – không phải khoảng trắng giữa hai bảng con có dòng chữ chạy ngang qua
            Func<int, int, int, bool> faint = (xr, a, b) =>
            {
                int y0 = a * f, y1 = Math.Min(b * f, H), x0 = Math.Max(xr * f - 1, 0), x1 = Math.Min(xr * f + f + 1, W), inked = 0;
                for (int y = y0; y < y1; y++)
                    for (int x = x0; x < x1; x++) if (gray.Data[y * W + x] < Faint) { inked++; break; }
                return inked >= 0.6 * Math.Max(y1 - y0, 0);
            };
            // nối kẻ dọc: chỗ hở còn vết mực, hoặc trắng hẳn (máy quét làm rơi nét) – chỉ không nối khi có chữ chạy ngang qua
            Func<int, int, int, bool> gapOk = (xr, a, b) =>
            {
                if (faint(xr, a, b)) return true;
                foreach (int yy in new[] { a, b - 1 })                  // chỗ hở giữa hai kẻ ngang: khe giữa hai khung
                    for (int y = yy - 2; y < yy + 3; y++)
                        for (int x = xr - 2; x < xr + 3; x++)
                            if (y >= 0 && y < h && x >= 0 && x < w && hl[y * w + x] != 0) return false;
                int y0 = a * f, y1 = Math.Min(b * f, H), x0 = Math.Max(xr * f - 1, 0), x1 = Math.Min(xr * f + f + 1, W), dark = 0;
                for (int y = y0; y < y1; y++)
                    for (int x = x0; x < x1; x++) if (gray.Data[y * W + x] < LineDark) { dark++; break; }
                return dark <= 0.05 * Math.Max(y1 - y0, 0);
            };
            Func<int, int, int, bool> hfaint = (yr, a, b) =>           // như faint, cho kẻ ngang
            {
                int x0 = a * f, x1 = Math.Min(b * f, W), y0 = Math.Max(yr * f - 1, 0), y1 = Math.Min(yr * f + f + 1, H), inked = 0;
                for (int x = x0; x < x1; x++)
                    for (int y = y0; y < y1; y++) if (gray.Data[y * W + x] < Faint) { inked++; break; }
                return inked >= 0.6 * Math.Max(x1 - x0, 0);
            };
            // kẻ dọc: tìm chỗ nối trên kẻ dày thêm (kẻ nghiêng lệch một hàng hai bên chỗ hở), chỉ thêm đoạn nối
            var tv = Thicken(vmask, h, w);
            var bv = Bridge(tv, h, w, bridge, Math.Max((int)(dpi * 0.2 / f), 4), gapOk);
            var vl = (byte[])vmask.Clone();
            for (int i = 0; i < vl.Length; i++) if (bv[i] > tv[i] && bv[i] - tv[i] > vl[i]) vl[i] = (byte)(bv[i] - tv[i]);
            Func<double, int, int, int> ink = (x, y0, y1) =>           // số nét mực (đoạn tối liền) trên cột x của ảnh gốc
            {
                int col = Math.Min((int)((x + 0.5) * f), W - 1), n = 0;
                bool on = false;
                for (int y = y0 * f; y < Math.Min(y1 * f, H); y++)
                {
                    bool dark = gray.Data[y * W + col] < LineDark;
                    if (dark && !on) n++;
                    on = dark;
                }
                return n;
            };
            double mmPx = dpi / f / 25.4;
            var frames = InnerFrames(vl, hl, w, h, mmPx, ink);
            var hl2 = Snap(hl, Transpose(vl, h, w), w, h, snap, bridge, hfaint);
            vl = Snap(vl, Transpose(hl, w, h), h, w, snap, bridge, faint);
            var vlN = Transpose(vl, h, w);
            var lines = new byte[w * h];
            for (int i = 0; i < lines.Length; i++) lines[i] = Math.Max(hl2[i], vlN[i]);
            var closed = MaxFilter(lines, w, h, 5);
            double tol = Math.Max(3.0, dpi * 0.08 / f);
            var tables = new List<BangTable>();
            // mỗi cụm kẻ: khung + các ô thô (trái, trên, phải, dưới, số điểm) kèm {hàng: đoạn trắng dài nhất}
            var groups = new List<Tuple<int[], List<int[]>, List<Dictionary<int, int>>>>();
            foreach (var comp in Components(closed, w, 0, 0, w, h, true))
            {
                int bx0 = comp[0], by0 = comp[1], bx1 = comp[2], by1 = comp[3];
                if (bx1 - bx0 < dpi * 0.8 / f || by1 - by0 < dpi * 0.25 / f) continue;
                var raw = new List<int[]>();
                var rawProf = new List<Dictionary<int, int>>();
                List<Dictionary<int, int>> profs;
                var cs = Components(closed, w, bx0, by0, bx1, by1, false, true, out profs);
                for (int ci = 0; ci < cs.Count; ci++)
                {
                    var c = cs[ci];
                    if (c[0] == bx0 || c[1] == by0 || c[2] == bx1 || c[3] == by1) continue;
                    if (c[2] - c[0] < 3 || c[3] - c[1] < 3) continue;
                    raw.Add(c);
                    rawProf.Add(profs[ci]);
                }
                groups.Add(Tuple.Create(comp, raw, rawProf));
            }
            var nested = new HashSet<int>();                   // bảng con nằm trọn trong ô bảng ngoài: ghép ô vào bảng ngoài
            for (int i = 0; i < groups.Count; i++)
            {
                var bi = groups[i].Item1;
                for (int j = 0; j < groups.Count; j++)
                {
                    var bj = groups[j].Item1;
                    if (i != j && !nested.Contains(j) && groups[j].Item2.Count >= 2 && groups[i].Item2.Count >= 2 &&
                        bj[0] < bi[0] && bj[1] < bi[1] && bi[2] < bj[2] && bi[3] < bj[3])
                    {
                        groups[j].Item2.AddRange(groups[i].Item2);
                        groups[j].Item3.AddRange(groups[i].Item3);
                        nested.Add(i);
                        break;
                    }
                }
            }
            for (int gi = 0; gi < groups.Count; gi++)
            {
                var raw = groups[gi].Item2;
                if (nested.Contains(gi) || raw.Count < 2) continue;
                var flat = new List<int[]>();
                for (int a = 0; a < raw.Count; a++)            // ô bao quanh bảng con: tách dải
                {
                    var c = raw[a];
                    bool wraps = false;
                    for (int b = 0; b < raw.Count && !wraps; b++)
                    {
                        var d = raw[b];
                        wraps = b != a && c[0] <= d[0] && d[2] <= c[2] && c[1] <= d[1] && d[3] <= c[3];
                    }
                    if (wraps) flat.AddRange(Bands(c, groups[gi].Item3[a]));
                    else flat.Add(new[] { c[0], c[1], c[2], c[3] });
                }
                if (flat.Count <= 2 && flat.Any(c => (c[3] - c[1]) * f > 0.5 * H)) continue;
                var gb = groups[gi].Item1;
                var cells = MarkNested(flat, frames.Where(fr => gb[0] <= fr[0] && fr[2] <= gb[2] && gb[1] <= fr[1] && fr[3] <= gb[3]).ToList(), mmPx);
                var colg = SplitGroups(Cluster(cells.SelectMany(c => new double[] { c.X0, c.X1 }), tol),
                    cells.Where(c => c.X1 - c.X0 > tol).Select(c => new double[] { c.X0, c.X1 }).ToList());
                var rowg = SplitGroups(Cluster(cells.SelectMany(c => new double[] { c.Y0, c.Y1 }), tol),
                    cells.Where(c => c.Y1 - c.Y0 > tol).Select(c => new double[] { c.Y0, c.Y1 }).ToList());
                if (colg.Count < 2 || rowg.Count < 2) continue;
                int ncols = colg.Count - 1, nrows = rowg.Count - 1;
                if (ncols < 2) continue;
                int ux0 = cells.Min(c => c.X0), uy0 = cells.Min(c => c.Y0), ux1 = cells.Max(c => c.X1), uy1 = cells.Max(c => c.Y1);
                long area = cells.Sum(c => (long)(c.X1 - c.X0) * (c.Y1 - c.Y0));
                if (area < 0.6 * (ux1 - ux0) * (uy1 - uy0)) continue;
                if ((ux1 - ux0) * f < 2.5 * dpi && nrows <= 3) continue;
                var cols = colg.Select(g => (int)Math.Round(g.Sum() / g.Count * f)).ToList();
                var rows = rowg.Select(g => (int)Math.Round(g.Sum() / g.Count * f)).ToList();
                var taken = new bool[nrows, ncols];
                var outCells = new List<BangCell>();
                foreach (var c in cells.OrderBy(c => c.Y0).ThenBy(c => c.X0))
                {
                    int c0 = Index(colg, c.X0), c1 = Index(colg, c.X1), r0 = Index(rowg, c.Y0), r1 = Index(rowg, c.Y1);
                    bool clash = c1 <= c0 || r1 <= r0;
                    for (int r = r0; !clash && r < r1; r++) for (int k = c0; k < c1; k++) if (taken[r, k]) { clash = true; break; }
                    if (clash) continue;
                    for (int r = r0; r < r1; r++) for (int k = c0; k < c1; k++) taken[r, k] = true;
                    outCells.Add(new BangCell { R = r0, C = c0, Rs = r1 - r0, Cs = c1 - c0, X0 = c.In[0] * f, Y0 = c.In[1] * f, X1 = c.In[2] * f, Y1 = c.In[3] * f, Nest = c.Nest });
                }
                int covered = 0;
                foreach (bool t in taken) if (t) covered++;
                if (covered < 0.7 * nrows * ncols) continue;
                DropEmptyLines(outCells, cols, rows);
                nrows = rows.Count - 1; ncols = cols.Count - 1;
                taken = new bool[nrows, ncols];
                foreach (var c in outCells)
                    for (int r = c.R; r < c.R + c.Rs; r++) for (int k = c.C; k < c.C + c.Cs; k++) taken[r, k] = true;
                for (int r = 0; r < nrows; r++)
                    for (int k = 0; k < ncols; k++)
                        if (!taken[r, k]) outCells.Add(new BangCell { R = r, C = k, Rs = 1, Cs = 1, X0 = cols[k], Y0 = rows[r], X1 = cols[k + 1], Y1 = rows[r + 1] });
                outCells = outCells.OrderBy(c => c.R).ThenBy(c => c.C).ToList();
                foreach (var b in NestBoxes(outCells))                // ô trống nằm trong ô ngoài có bảng con
                    foreach (var c in outCells) if (b.Value[0] <= c.R && c.R <= b.Value[2] && b.Value[1] <= c.C && c.C <= b.Value[3]) c.Nest = b.Key;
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
            var nests = NestBoxes(t.Cells);                             // kẻ hàng của bảng con không chia các ô bên ngoài nó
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
                        if (c.Nest == 0 && nests.Any(x => x.Value[0] < r && r <= x.Value[2])) continue;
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
                        R = r0, C = c.C, Rs = r1 - r0, Cs = c.Cs, X0 = c.X0, X1 = c.X1, Nest = c.Nest,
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
            var hs = words.Select(w => w.Bottom - w.Top).OrderBy(v => v).ToList();
            double small = hs.Count > 0 ? 0.5 * hs[hs.Count / 2] : 0;   // dấu thanh của dòng chữ đậm đọc thành «Á», «2», «1»
            foreach (var kv in groupOrder)
            {
                var cell = kv.Value;
                var ws = groups[cell].Where(w => !(LineJunk.IsMatch(w.Text) && !(cell.X0 <= (w.Left + w.Right) / 2.0 && (w.Left + w.Right) / 2.0 <= cell.X1)))
                    .Where(w => !(w.Text.Length <= 2 && w.Text.Any(char.IsLetterOrDigit) && w.Bottom - w.Top < small)).ToList();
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
            var grid = Enumerable.Range(0, t.NRows).Select(_ => Enumerable.Repeat("", t.NCols).ToList()).ToList();
            foreach (var c in t.Cells)
            {
                for (int r = c.R; r < c.R + c.Rs; r++)
                    for (int k = c.C; k < c.C + c.Cs; k++)
                        grid[r][k] = r > c.R ? MergeUp : k > c.C ? MergeLeft : "";
                string s;
                grid[c.R][c.C] = texts.TryGetValue(c, out s) ? s : "";
            }
            var dashes = Enumerable.Range(0, t.NCols).Select(k => new string('-', Math.Max(3, (int)Math.Round((t.Cols[k + 1] - t.Cols[k]) / t.Dpi * 25.4 / 2))));
            string sep = "|" + string.Join("|", dashes.ToArray()) + "|";
            var first = grid[0].Where(x => x != MergeLeft && x != MergeUp).ToList();
            var filled = first.Where(x => x.Length > 0).ToList();
            bool header = t.NRows >= 2 && filled.Count * 2 >= first.Count && !filled.Any(x => Numeric.IsMatch(x));
            foreach (var box in NestBoxes(t.Cells).Select(b => b.Value))          // ô có bảng con: đánh dấu hai đầu hàng đầu của nó
            {
                var row = grid[box[0]];
                int k0 = box[1], last = k0;
                for (int k = k0; k <= box[3]; k++) if (row[k] != MergeLeft && row[k] != MergeUp) last = k;
                string s0 = row[k0], s1 = row[last];
                row[k0] = (DocxExport.Nest + " " + row[k0]).TrimEnd();
                row[last] = (row[last] + " " + DocxExport.Nest).TrimStart();
                if (!DocxExport.NestRegions(grid).Any(q => q.SequenceEqual(box))) { row[last] = s1; row[k0] = s0; }
            }
            var rows = grid.Select(r => "| " + string.Join(" | ", r) + " |").ToList();
            var res = new List<string>();
            if (header) { res.Add(rows[0]); res.Add(sep); res.AddRange(rows.Skip(1)); }
            else { res.Add(sep); res.AddRange(rows); }
            return res;
        }
    }
}
