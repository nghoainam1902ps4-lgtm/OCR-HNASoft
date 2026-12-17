using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace OcrTiengViet
{
    /// <summary>Các hàm chuỗi theo đúng nghĩa của Python (isupper, islower, isalpha…) để kết quả giống bản Python.</summary>
    public static class Py
    {
        public static bool IsCased(char c) { return char.IsUpper(c) || char.IsLower(c) || CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.TitlecaseLetter; }

        /// <summary>str.isupper: có ít nhất một chữ có hoa/thường và mọi chữ như vậy đều hoa.</summary>
        public static bool IsUpper(string s)
        {
            bool any = false;
            foreach (char c in s)
            {
                if (char.IsLower(c) || CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.TitlecaseLetter) return false;
                if (char.IsUpper(c)) any = true;
            }
            return any;
        }

        public static bool IsLower(string s)
        {
            bool any = false;
            foreach (char c in s)
            {
                if (char.IsUpper(c) || CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.TitlecaseLetter) return false;
                if (char.IsLower(c)) any = true;
            }
            return any;
        }

        public static bool IsAlpha(string s) { return s.Length > 0 && s.All(char.IsLetter); }
        public static bool IsAscii(string s) { return s.All(c => c < 128); }
        public static bool IsSpace(string s) { return s.Length > 0 && s.All(char.IsWhiteSpace); }
        public static bool IsDigitChar(char c) { return char.IsDigit(c); }

        public static string Nfc(string s) { return s.Normalize(NormalizationForm.FormC); }
        public static string Nfd(string s) { return s.Normalize(NormalizationForm.FormD); }

        public static bool IsCombining(char c)
        {
            var cat = CharUnicodeInfo.GetUnicodeCategory(c);
            return cat == UnicodeCategory.NonSpacingMark || cat == UnicodeCategory.SpacingCombiningMark || cat == UnicodeCategory.EnclosingMark;
        }

        /// <summary>str.split() không đối số: tách theo khoảng trắng, bỏ phần rỗng.</summary>
        public static string[] Split(string s) { return s.Split((char[])null, StringSplitOptions.RemoveEmptyEntries); }

        public static string Slice(string s, int a, int b)
        {
            a = Math.Max(0, Math.Min(a, s.Length));
            b = Math.Max(a, Math.Min(b, s.Length));
            return s.Substring(a, b - a);
        }

        public static string Last(string s, int n) { return s.Length <= n ? s : s.Substring(s.Length - n); }
    }

    /// <summary>collections.Counter giữ thứ tự thêm vào (most_common lấy phần tử thêm trước khi bằng phiếu).</summary>
    public class Counter
    {
        readonly List<string> order = new List<string>();
        readonly Dictionary<string, int> counts = new Dictionary<string, int>();

        public void Add(string key, int n = 1)
        {
            int v;
            if (!counts.TryGetValue(key, out v)) { order.Add(key); v = 0; }
            counts[key] = v + n;
        }

        public int this[string key] { get { int v; return counts.TryGetValue(key, out v) ? v : 0; } }
        public bool Empty { get { return order.Count == 0; } }

        public string MostCommon(out int count)
        {
            string best = null;
            count = 0;
            foreach (string k in order)
                if (best == null || counts[k] > count) { best = k; count = counts[k]; }
            return best;
        }
    }

    /// <summary>Opcode của difflib.SequenceMatcher.get_opcodes().</summary>
    public struct Opcode
    {
        public string Tag; public int I1, I2, J1, J2;
        public Opcode(string tag, int i1, int i2, int j1, int j2) { Tag = tag; I1 = i1; I2 = i2; J1 = j1; J2 = j2; }
    }

    /// <summary>Chép đúng thuật toán difflib.SequenceMatcher của Python (autojunk=False, không có phần tử rác).</summary>
    public class SequenceMatcher
    {
        readonly IList<string> a, b;
        readonly Dictionary<string, List<int>> b2j = new Dictionary<string, List<int>>();

        public SequenceMatcher(IList<string> a, IList<string> b)
        {
            this.a = a; this.b = b;
            for (int i = 0; i < b.Count; i++)
            {
                List<int> l;
                if (!b2j.TryGetValue(b[i], out l)) b2j[b[i]] = l = new List<int>();
                l.Add(i);
            }
        }

        void FindLongestMatch(int alo, int ahi, int blo, int bhi, out int besti, out int bestj, out int bestsize)
        {
            besti = alo; bestj = blo; bestsize = 0;
            var j2len = new Dictionary<int, int>();
            for (int i = alo; i < ahi; i++)
            {
                var newj2len = new Dictionary<int, int>();
                List<int> js;
                if (b2j.TryGetValue(a[i], out js))
                {
                    foreach (int j in js)
                    {
                        if (j < blo) continue;
                        if (j >= bhi) break;
                        int prev;
                        int k = (j2len.TryGetValue(j - 1, out prev) ? prev : 0) + 1;
                        newj2len[j] = k;
                        if (k > bestsize) { besti = i - k + 1; bestj = j - k + 1; bestsize = k; }
                    }
                }
                j2len = newj2len;
            }
            while (besti > alo && bestj > blo && a[besti - 1] == b[bestj - 1]) { besti--; bestj--; bestsize++; }
            while (besti + bestsize < ahi && bestj + bestsize < bhi && a[besti + bestsize] == b[bestj + bestsize]) bestsize++;
        }

        public List<int[]> GetMatchingBlocks()
        {
            int la = a.Count, lb = b.Count;
            var queue = new List<int[]> { new[] { 0, la, 0, lb } };
            var blocks = new List<int[]>();
            while (queue.Count > 0)
            {
                var q = queue[queue.Count - 1];
                queue.RemoveAt(queue.Count - 1);
                int i, j, k;
                FindLongestMatch(q[0], q[1], q[2], q[3], out i, out j, out k);
                if (k > 0)
                {
                    blocks.Add(new[] { i, j, k });
                    if (q[0] < i && q[2] < j) queue.Add(new[] { q[0], i, q[2], j });
                    if (i + k < q[1] && j + k < q[3]) queue.Add(new[] { i + k, q[1], j + k, q[3] });
                }
            }
            blocks.Sort((x, y) => x[0] != y[0] ? x[0].CompareTo(y[0]) : x[1] != y[1] ? x[1].CompareTo(y[1]) : x[2].CompareTo(y[2]));
            var res = new List<int[]>();
            int i1 = 0, j1 = 0, k1 = 0;
            foreach (var blk in blocks)
            {
                if (i1 + k1 == blk[0] && j1 + k1 == blk[1]) k1 += blk[2];
                else
                {
                    if (k1 > 0) res.Add(new[] { i1, j1, k1 });
                    i1 = blk[0]; j1 = blk[1]; k1 = blk[2];
                }
            }
            if (k1 > 0) res.Add(new[] { i1, j1, k1 });
            res.Add(new[] { la, lb, 0 });
            return res;
        }

        public List<Opcode> GetOpcodes()
        {
            int i = 0, j = 0;
            var answer = new List<Opcode>();
            foreach (var m in GetMatchingBlocks())
            {
                int ai = m[0], bj = m[1], size = m[2];
                string tag = null;
                if (i < ai && j < bj) tag = "replace";
                else if (i < ai) tag = "delete";
                else if (j < bj) tag = "insert";
                if (tag != null) answer.Add(new Opcode(tag, i, ai, j, bj));
                i = ai + size; j = bj + size;
                if (size > 0) answer.Add(new Opcode("equal", ai, i, bj, j));
            }
            return answer;
        }
    }
}
