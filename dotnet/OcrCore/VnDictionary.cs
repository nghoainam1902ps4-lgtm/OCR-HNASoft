using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OcrTiengViet
{
    /// <summary>Từ điển tiếng Việt như của VBTM / ChinhtaAI, thư mục tu_dien\:
    /// - tudien.txt: từ điển chính (~79.000 từ và cụm từ), chỉ đọc;
    /// - tudung.txt: từ đúng người dùng thêm – luôn coi là đúng, không bao giờ sửa hay tô vàng;
    /// - tusai.txt:  từ luôn coi là sai – "từ" thì tô vàng, "từ sai => từ đúng" thì tự sửa.
    /// Mỗi dòng một từ / cụm từ, dòng bắt đầu bằng # là ghi chú. So sánh không phân biệt hoa thường.</summary>
    public sealed class VnDictionary
    {
        public const string MainFile = "tudien.txt", CustomFile = "tudung.txt", WrongFile = "tusai.txt";
        static readonly Regex Blank = new Regex(@"[ ​‌‍﻿\s]+");
        static readonly Regex Part = new Regex(@"[\p{L}\p{N}]+");

        public static string Dir
        {
            get
            {
                string env = Environment.GetEnvironmentVariable("TU_DIEN_DIR");
                return !string.IsNullOrEmpty(env) ? env : Path.Combine(TesseractEngine.BaseDir, "tu_dien");
            }
        }

        /// <summary>Từ điển riêng của người dùng nằm ngoài thư mục cài (cập nhật app không mất): chép từ điển chính kèm app sang
        /// (chép lại khi bản cài có bản khác), hai tệp của người dùng chỉ chép lần đầu.</summary>
        public static void PrepareUserDir(string userDir)
        {
            if (string.IsNullOrEmpty(userDir)) return;
            Directory.CreateDirectory(userDir);
            string shippedDir = Path.Combine(TesseractEngine.BaseDir, "tu_dien");
            foreach (string name in new[] { MainFile, CustomFile, WrongFile })
            {
                string from = Path.Combine(shippedDir, name), to = Path.Combine(userDir, name);
                if (File.Exists(from) && (!File.Exists(to) || name == MainFile && new FileInfo(to).Length != new FileInfo(from).Length)) File.Copy(from, to, true);
            }
        }

        readonly string dir;
        readonly HashSet<string> main = new HashSet<string>(StringComparer.Ordinal);       // chữ thường, NFC
        readonly HashSet<string> syllables = new HashSet<string>(StringComparer.Ordinal);  // từng âm tiết của từ điển chính
        readonly Dictionary<int, List<string>> byLength = new Dictionary<int, List<string>>();
        readonly List<string> custom = new List<string>();
        readonly HashSet<string> customSet = new HashSet<string>(StringComparer.Ordinal);
        readonly List<string> wrongLines = new List<string>();
        readonly Dictionary<string, string> wrong = new Dictionary<string, string>(StringComparer.Ordinal);   // sai -> đúng ("" = chỉ tô vàng)
        readonly object fileLock = new object();

        public int MainCount { get { return mainCount; } }
        int mainCount;
        public bool HasMain { get { return mainCount > 0; } }

        public static string Norm(string s) { return Py.Nfc(Blank.Replace(s, " ").Trim()).ToLowerInvariant(); }

        public VnDictionary(string directory = null)
        {
            dir = directory ?? Dir;
            string p = Path.Combine(dir, MainFile);
            if (File.Exists(p))
            {
                foreach (string line in File.ReadAllLines(p, Encoding.UTF8))
                {
                    string w = Norm(line);
                    if (w.Length == 0 || w.StartsWith("#")) continue;
                    if (main.Add(w)) mainCount++;
                    foreach (Match m in Part.Matches(w))
                        if (syllables.Add(m.Value))
                        {
                            List<string> l;
                            if (!byLength.TryGetValue(m.Value.Length, out l)) byLength[m.Value.Length] = l = new List<string>();
                            l.Add(m.Value);
                        }
                }
            }
            LoadUser();
        }

        void LoadUser()
        {
            custom.Clear(); customSet.Clear(); wrongLines.Clear(); wrong.Clear();
            foreach (string line in ReadLines(CustomFile))
            {
                string w = Norm(line);
                if (customSet.Add(w)) custom.Add(Py.Nfc(Blank.Replace(line, " ").Trim()));
            }
            foreach (string line in ReadLines(WrongFile))
            {
                string t = Py.Nfc(Blank.Replace(line, " ").Trim());
                int k = t.IndexOf("=>", StringComparison.Ordinal);
                string bad = Norm(k >= 0 ? t.Substring(0, k) : t), good = k >= 0 ? t.Substring(k + 2).Trim() : "";
                if (bad.Length == 0 || wrong.ContainsKey(bad)) continue;
                wrong[bad] = good;
                wrongLines.Add(k >= 0 ? t.Substring(0, k).Trim() + " => " + good : t);
            }
        }

        IEnumerable<string> ReadLines(string name)
        {
            string p = Path.Combine(dir, name);
            if (!File.Exists(p)) yield break;
            foreach (string line in File.ReadAllLines(p, Encoding.UTF8))
            {
                string t = line.Trim().TrimStart('﻿');
                if (t.Length > 0 && !t.StartsWith("#")) yield return t;
            }
        }

        // ------------------------------------------------------------------ tra cứu

        public bool IsWrong(string word) { return wrong.ContainsKey(Norm(word)); }

        public bool IsCustom(string word) { return customSet.Contains(Norm(word)); }

        /// <summary>Từ / cụm từ đúng: không trong danh sách từ sai, và có trong từ điển chính hoặc từ đúng của người dùng,
        /// hoặc là cụm mà từng âm tiết đều đúng (như _is_valid_word của ChinhtaAI).</summary>
        public bool IsValid(string word)
        {
            string w = Norm(word);
            if (w.Length == 0) return true;
            if (wrong.ContainsKey(w)) return false;
            if (main.Contains(w) || customSet.Contains(w)) return true;
            var parts = Part.Matches(w).Cast<Match>().Select(m => m.Value).ToList();
            if (parts.Count == 1) return syllables.Contains(parts[0]) && !wrong.ContainsKey(parts[0]);
            return parts.Count > 1 && parts.All(p => !wrong.ContainsKey(p) && (syllables.Contains(p) || customSet.Contains(p)));
        }

        /// <summary>a b là một từ ghép có trong từ điển (chính hoặc của người dùng).</summary>
        public bool IsCompound(string a, string b)
        {
            string w = Norm(a + " " + b);
            return main.Contains(w) || customSet.Contains(w) || main.Contains(Norm(a + "-" + b));
        }

        /// <summary>Âm tiết gần nhất trong từ điển (khoảng cách sửa ≤ maxDistance), như _find_closest_word của ChinhtaAI:
        /// bỏ qua gợi ý chỉ khác chữ cái đầu; ưu tiên âm tiết chỉ khác dấu. null nếu từ đã đúng hoặc không có.</summary>
        public string Closest(string word, int maxDistance = 2)
        {
            string w = Norm(word);
            if (w.Length == 0 || IsValid(w)) return null;
            string bare = PhraseRules.StripMarks(w), best = null;
            int bestD = maxDistance + 1;
            bool bestSameLetters = false;
            for (int len = Math.Max(1, w.Length - maxDistance); len <= w.Length + maxDistance; len++)
            {
                List<string> l;
                if (!byLength.TryGetValue(len, out l)) continue;
                foreach (string s in l)
                {
                    int d = PhraseRules.EditDistance(w, s);
                    if (d > maxDistance) continue;
                    if (d == 1 && w.Length >= 2 && s.Length >= 2 && w.Substring(1) == s.Substring(1)) continue;
                    bool same = PhraseRules.StripMarks(s) == bare;
                    if (d < bestD || (d == bestD && same && !bestSameLetters)) { best = s; bestD = d; bestSameLetters = same; }
                }
            }
            return best;
        }

        /// <summary>Từ sai có trong câu: (vị trí, độ dài, từ đúng hoặc "").</summary>
        public List<Tuple<int, int, string>> FindWrong(string line)
        {
            var outp = new List<Tuple<int, int, string>>();
            if (wrong.Count == 0) return outp;
            var words = Part.Matches(line).Cast<Match>().ToList();
            int maxWords = wrong.Keys.Max(k => Part.Matches(k).Count);
            for (int i = 0; i < words.Count; i++)
                for (int n = Math.Min(maxWords, words.Count - i); n >= 1; n--)
                {
                    int a = words[i].Index, b = words[i + n - 1].Index + words[i + n - 1].Length;
                    string good;
                    if (wrong.TryGetValue(Norm(line.Substring(a, b - a)), out good))
                    {
                        outp.Add(Tuple.Create(a, b - a, good));
                        i += n - 1;
                        break;
                    }
                }
            return outp;
        }

        // ------------------------------------------------------------------ quản lý từ của người dùng

        public List<string> CustomWords { get { lock (fileLock) return custom.ToList(); } }
        public List<string> WrongWords { get { lock (fileLock) return wrongLines.ToList(); } }

        /// <summary>Thêm / xoá một dòng trong tudung.txt hoặc tusai.txt rồi nạp lại. Trả về false nếu không có gì thay đổi.</summary>
        public bool Edit(bool wrongList, string text, bool remove)
        {
            text = Py.Nfc(Blank.Replace(text ?? "", " ").Trim());
            if (text.Length == 0 || text.StartsWith("#")) return false;
            lock (fileLock)
            {
                string file = Path.Combine(dir, wrongList ? WrongFile : CustomFile);
                var lines = File.Exists(file) ? File.ReadAllLines(file, Encoding.UTF8).ToList() : new List<string>();
                Func<string, string> key = l =>
                {
                    string t = l.Trim().TrimStart('﻿');
                    if (t.StartsWith("#")) return null;
                    int k = wrongList ? t.IndexOf("=>", StringComparison.Ordinal) : -1;
                    return Norm(k >= 0 ? t.Substring(0, k) : t);
                };
                int kk = wrongList ? text.IndexOf("=>", StringComparison.Ordinal) : -1;
                string target = Norm(kk >= 0 ? text.Substring(0, kk) : text);
                if (target.Length == 0) return false;
                int idx = lines.FindIndex(l => key(l) == target);
                if (remove)
                {
                    if (idx < 0) return false;
                    lines.RemoveAt(idx);
                }
                else
                {
                    if (kk >= 0) text = text.Substring(0, kk).Trim() + " => " + text.Substring(kk + 2).Trim();
                    if (idx >= 0)
                    {
                        if (lines[idx].Trim().TrimStart('﻿') == text) return false;
                        lines[idx] = text;
                    }
                    else lines.Add(text);
                }
                Directory.CreateDirectory(dir);
                File.WriteAllLines(file, lines.Select(l => l.TrimStart('﻿')), new UTF8Encoding(true));
                LoadUser();
                return true;
            }
        }

        // ------------------------------------------------------------------ bản dùng chung

        static VnDictionary shared;
        static readonly object sharedLock = new object();

        public static VnDictionary Shared
        {
            get { lock (sharedLock) return shared ?? (shared = new VnDictionary()); }
        }

        /// <summary>Phiên bản tăng mỗi lần từ của người dùng thay đổi (để bộ sửa chính tả dựng lại mẫu bảo vệ).</summary>
        public static int Version { get; private set; }

        public static bool EditShared(bool wrongList, string text, bool remove)
        {
            bool changed = Shared.Edit(wrongList, text, remove);
            if (changed) lock (sharedLock) Version++;
            return changed;
        }
    }
}
