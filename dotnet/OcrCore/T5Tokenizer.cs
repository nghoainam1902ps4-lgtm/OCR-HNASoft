using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace OcrTiengViet
{
    /// <summary>Bộ tách từ của mô hình ProtonX (tokenizer.json của Hugging Face, kiểu T5 / BPE), viết lại bằng C#
    /// cho cùng kết quả với thư viện tokenizers:
    /// chuẩn hoá ký tự theo bảng precompiled_charsmap của SentencePiece, bỏ khoảng trắng cuối, chuỗi 2+ dấu cách thành ▁,
    /// tách theo ▁ (Metaspace, luôn thêm ▁ ở đầu), ghép BPE theo thứ tự merges, thêm &lt;/s&gt; ở cuối.</summary>
    public class T5Tokenizer
    {
        public const char Meta = '▁';
        public int PadId { get; private set; }
        public int EosId { get; private set; }
        public int UnkId { get; private set; }

        readonly Dictionary<string, int> vocab = new Dictionary<string, int>(StringComparer.Ordinal);
        readonly string[] tokens;
        readonly bool[] special;
        readonly Dictionary<long, int[]> merges = new Dictionary<long, int[]>();   // (trái, phải) -> (hạng, id mới)
        // Bảng chuẩn hoá: mảng đôi (double array) của Darts-clone và chuỗi đích, như spm_precompiled.
        readonly uint[] trie;
        readonly byte[] normalized;

        public T5Tokenizer(string tokenizerJson)
        {
            var root = (Dictionary<string, object>)Json.Parse(File.ReadAllText(tokenizerJson, Encoding.UTF8));
            var model = (Dictionary<string, object>)root["model"];
            var v = (Dictionary<string, object>)model["vocab"];
            int max = 0;
            foreach (var kv in v) { int id = (int)(double)kv.Value; vocab[kv.Key] = id; max = Math.Max(max, id); }
            var added = (List<object>)root["added_tokens"];
            foreach (Dictionary<string, object> a in added) max = Math.Max(max, (int)(double)a["id"]);
            tokens = new string[max + 1];
            special = new bool[max + 1];
            foreach (var kv in vocab) tokens[kv.Value] = kv.Key;
            foreach (Dictionary<string, object> a in added)
            {
                int id = (int)(double)a["id"];
                string content = (string)a["content"];
                tokens[id] = content;
                vocab[content] = id;
                special[id] = a.ContainsKey("special") && a["special"] is bool && (bool)a["special"];
            }
            PadId = vocab["<pad>"]; EosId = vocab["</s>"]; UnkId = vocab[(string)model["unk_token"]];
            int rank = 0;
            foreach (object m in (List<object>)model["merges"])
            {
                string left, right;
                var pair = m as List<object>;
                if (pair != null) { left = (string)pair[0]; right = (string)pair[1]; }
                else { string s = (string)m; int sp = s.IndexOf(' '); left = s.Substring(0, sp); right = s.Substring(sp + 1); }
                int a, b, c;
                if (vocab.TryGetValue(left, out a) && vocab.TryGetValue(right, out b) && vocab.TryGetValue(left + right, out c))
                {
                    long key = ((long)a << 32) | (uint)b;
                    if (!merges.ContainsKey(key)) merges[key] = new[] { rank, c };
                }
                rank++;
            }
            string charsmap = null;
            var norm = root["normalizer"] as Dictionary<string, object>;
            if (norm != null)
                foreach (Dictionary<string, object> n in (List<object>)norm["normalizers"])
                    if ((string)n["type"] == "Precompiled") charsmap = (string)n["precompiled_charsmap"];
            if (charsmap != null)
            {
                byte[] blob = Convert.FromBase64String(charsmap);
                int size = BitConverter.ToInt32(blob, 0);
                trie = new uint[size / 4];
                Buffer.BlockCopy(blob, 4, trie, 0, size);
                normalized = new byte[blob.Length - 4 - size];
                Buffer.BlockCopy(blob, 4 + size, normalized, 0, normalized.Length);
            }
        }

        public string Token(int id) { return id >= 0 && id < tokens.Length ? tokens[id] : null; }

        // ---------------------------------------------------------------- chuẩn hoá (precompiled charsmap)

        /// <summary>Như spm_precompiled::Precompiled::transform: lấy kết quả tiền tố KHỚP ĐẦU TIÊN (ngắn nhất) trong trie.</summary>
        string Transform(string chunk)
        {
            byte[] key = Encoding.UTF8.GetBytes(chunk);
            uint unit = trie[0];
            int pos = (int)Offset(unit);
            for (int i = 0; i < key.Length; i++)
            {
                pos ^= key[i];
                if (pos >= trie.Length) return null;
                unit = trie[pos];
                if (Label(unit) != key[i]) return null;
                pos ^= (int)Offset(unit);
                if (HasLeaf(unit))
                {
                    int start = (int)(trie[pos] & 0x7fffffffu), end = start;
                    while (end < normalized.Length && normalized[end] != 0) end++;
                    return Encoding.UTF8.GetString(normalized, start, end - start);
                }
            }
            return null;
        }

        static bool HasLeaf(uint u) { return ((u >> 8) & 1) == 1; }
        static uint Label(uint u) { return u & ((1u << 31) | 0xff); }
        static uint Offset(uint u) { return (u >> 10) << (int)((u & (1u << 9)) >> 6); }

        static readonly Regex MultiSpace = new Regex(" {2,}");

        /// <summary>Chuẩn hoá như normalizer của tokenizer.json: Precompiled, Strip phải, " {2,}" → ▁.</summary>
        public string Normalize(string text)
        {
            var sb = new StringBuilder(text.Length);
            if (trie == null) sb.Append(text);
            else
            {
                var e = StringInfo.GetTextElementEnumerator(text);
                while (e.MoveNext())
                {
                    string g = (string)e.Current;
                    string t = Encoding.UTF8.GetByteCount(g) < 6 ? Transform(g) : null;
                    if (t != null) { sb.Append(t); continue; }
                    for (int i = 0; i < g.Length; i++)
                    {
                        string c = char.IsHighSurrogate(g[i]) && i + 1 < g.Length ? g.Substring(i++, 2) : g[i].ToString();
                        string tc = Transform(c);
                        sb.Append(tc ?? c);
                    }
                }
            }
            string s = sb.ToString();
            int end = s.Length;
            while (end > 0 && char.IsWhiteSpace(s[end - 1])) end--;
            return MultiSpace.Replace(s.Substring(0, end), Meta.ToString());
        }

        // ---------------------------------------------------------------- tách & BPE

        /// <summary>Mã hoá một câu: id các token và &lt;/s&gt; ở cuối, cắt còn tối đa maxLength token (kể cả &lt;/s&gt;).</summary>
        public List<int> Encode(string text, int maxLength = 256)
        {
            string s = Normalize(text).Replace(' ', Meta);
            var ids = new List<int>();
            if (s.Length > 0)
            {
                if (s[0] != Meta) s = Meta + s;
                int start = 0;
                for (int i = 1; i <= s.Length; i++)
                    if (i == s.Length || s[i] == Meta) { Bpe(s.Substring(start, i - start), ids); start = i; }
            }
            if (ids.Count > maxLength - 1) ids.RemoveRange(maxLength - 1, ids.Count - (maxLength - 1));
            ids.Add(EosId);
            return ids;
        }

        readonly Dictionary<string, int[]> cache = new Dictionary<string, int[]>(StringComparer.Ordinal);

        void Bpe(string word, List<int> output)
        {
            int[] cached;
            lock (cache)
                if (cache.TryGetValue(word, out cached)) { output.AddRange(cached); return; }
            var syms = new List<int>();
            for (int i = 0; i < word.Length; i++)
            {
                string c = char.IsHighSurrogate(word[i]) && i + 1 < word.Length ? word.Substring(i++, 2) : word[i].ToString();
                int id;
                if (vocab.TryGetValue(c, out id) && !special[id]) syms.Add(id);
                else if (syms.Count == 0 || syms[syms.Count - 1] != UnkId) syms.Add(UnkId);   // fuse_unk
            }
            while (syms.Count > 1)
            {
                int best = -1, bestRank = int.MaxValue, bestId = 0;
                for (int i = 0; i + 1 < syms.Count; i++)
                {
                    int[] m;
                    if (merges.TryGetValue(((long)syms[i] << 32) | (uint)syms[i + 1], out m) && m[0] < bestRank)
                    { best = i; bestRank = m[0]; bestId = m[1]; }
                }
                if (best < 0) break;
                syms[best] = bestId;
                syms.RemoveAt(best + 1);
            }
            var arr = syms.ToArray();
            lock (cache) if (cache.Count < 200000) cache[word] = arr;
            output.AddRange(arr);
        }

        /// <summary>Giải mã như tokenizer.decode(ids, skip_special_tokens=True) với bộ giải mã Metaspace.</summary>
        public string Decode(IEnumerable<int> ids)
        {
            var sb = new StringBuilder();
            int n = 0;
            foreach (int id in ids)
            {
                if (id < 0 || id >= tokens.Length || special[id] || tokens[id] == null) continue;
                foreach (char c in tokens[id])
                {
                    if (c == Meta) { if (n != 0) sb.Append(' '); }
                    else sb.Append(c);
                }
                n++;
            }
            return sb.ToString();
        }
    }
}
