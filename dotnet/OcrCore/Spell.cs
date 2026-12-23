using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OcrTiengViet
{
    /// <summary>Một chỗ sửa / cần xem lại. Start, End tính trong văn bản ĐÃ SỬA.</summary>
    public class Fix
    {
        public int Start, End;
        public string Wrong, Right, Category;   // spelling | uncertain | ocr
        public bool Applied;                     // true = đã thay vào văn bản; false = chỉ tô vàng

        public Fix(int start, int end, string wrong, string right, string category, bool applied)
        { Start = start; End = end; Wrong = wrong; Right = right; Category = category; Applied = applied; }

        public Dictionary<string, object> ToDict()
        {
            return new Dictionary<string, object>
            {
                { "start", Start }, { "end", End }, { "wrong", Wrong }, { "right", Right }, { "category", Category }, { "applied", Applied },
            };
        }
    }

    /// <summary>Sửa chính tả sau OCR bằng mô hình sửa câu ProtonX chạy trong tiến trình (ONNX Runtime, không cần Python).
    /// Mô hình viết lại từng câu; chỉ những chỗ khác bản OCR mới được xét, theo các luật:
    /// - sửa do luật cụm cố định của ProtonX (quốc hiệu, địa danh, ngày tháng bằng chữ...): tự sửa;
    /// - chỉ khác dấu (phõ → phố, Uy → Ủy): tự sửa, trừ khi nằm trong tên riêng (Hà My, Bính Ngọ) thì tô vàng;
    /// - khác chữ (llội → Hội): tự sửa khi từ OCR không phải âm tiết tiếng Việt và chỉ lệch 1–2 chữ;
    ///   còn lại tô vàng nếu lệch ít, bỏ qua nếu lệch nhiều (mô hình đoán bừa);
    /// - từ có chữ số (12, 15168, NĐ13, khoản2): không bao giờ tự sửa – toàn số hoặc chỉ một chữ cái thì bỏ qua, còn lại tô vàng;
    ///   riêng chữ cái bị đọc thành chữ số (1ần → lần, Đ1ều → Điều) vẫn xét như từ thường, năm vô lý (2925 → 2025) thì tô vàng;
    /// - thêm / bớt / gộp từ, chữ viết tắt, đoạn tiếng nước ngoài, thuật ngữ trong từ điển nghiệp vụ: không đụng tới.</summary>
    public static class SpellCorrector
    {
        public const char MarkAppliedOpen = '', MarkAppliedClose = '', MarkReviewOpen = '', MarkReviewClose = '';
        const string MarkChars = "";
        /// <summary>Số từ tối đa của một đoạn đưa vào mô hình (mô hình được huấn luyện trên dòng ngắn, ra tối đa 128 token).</summary>
        const int MaxChunkWords = 40;

        static readonly Regex ViLetters = new Regex("[àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ]", RegexOptions.IgnoreCase);
        static readonly Regex WordRe = new Regex(@"[^\W\d_]+");
        static readonly Regex TokenRe = new Regex(@"[\p{L}\p{N}_]+");    // \w của Python, để so từng từ

        public static string BaseDir { get { return TesseractEngine.BaseDir; } }
        static string DictDir { get { return Path.Combine(BaseDir, "dictionaries"); } }

        public static List<string> DomainDictionaryFiles()
        {
            return Directory.Exists(DictDir) ? Directory.GetFiles(DictDir, "*.txt").OrderBy(f => f, StringComparer.Ordinal).ToList() : new List<string>();
        }

        // --------------------------------------------------------------------------------------------
        // Từ điển nghiệp vụ: thuật ngữ đã viết đúng thì không đổi, không đánh dấu
        // --------------------------------------------------------------------------------------------
        static Regex[] protect;
        static int protectVersion = -1;
        static readonly object protectLock = new object();

        /// <summary>Mẫu bảo vệ: thuật ngữ của từ điển nghiệp vụ (dictionaries\*.txt) và từ đúng của người dùng (tu_dien\tudung.txt).
        /// Từ viết hoa ≤ 3 chữ (NH, TW) phải khớp đúng hoa/thường, còn lại không phân biệt.</summary>
        static Regex[] ProtectPatterns()
        {
            lock (protectLock)
            {
                if (protect != null && protectVersion == VnDictionary.Version) return protect;
                protectVersion = VnDictionary.Version;
                var exact = new HashSet<string>();
                var loose = new HashSet<string>();
                var allTerms = DomainDictionaryFiles().SelectMany(f => File.ReadAllLines(f, Encoding.UTF8)).Concat(Dict.CustomWords);
                foreach (string line in allTerms)
                {
                    string t = string.Join(" ", Py.Split(Py.Nfc(line.TrimStart('﻿'))));
                    if (t.Length == 0 || t.StartsWith("#") || !TokenRe.IsMatch(t)) continue;
                    string letters = string.Concat(WordRe.Matches(t).Cast<Match>().Select(m => m.Value).ToArray());
                    (Py.IsUpper(letters) && letters.Length <= 3 ? exact : loose).Add(t);
                }
                Func<HashSet<string>, RegexOptions, Regex> build = (terms, opts) =>
                {
                    if (terms.Count == 0) return null;
                    string alt = string.Join("|", terms.OrderByDescending(t => t.Length)
                        .Select(t => string.Join(@"\s+", Py.Split(t).Select(Regex.Escape).ToArray())).ToArray());
                    return new Regex(@"(?<!\w)(?:" + alt + @")(?!\w)", opts);
                };
                protect = new[] { build(exact, RegexOptions.None), build(loose, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant) };
                return protect;
            }
        }

        static List<int[]> ProtectedSpans(string line)
        {
            var spans = new List<int[]>();
            foreach (var rx in ProtectPatterns())
                if (rx != null)
                    foreach (Match m in rx.Matches(line)) spans.Add(new[] { m.Index, m.Index + m.Length });
            return spans;
        }

        // --------------------------------------------------------------------------------------------
        // Mô hình
        // --------------------------------------------------------------------------------------------
        public static bool Availability(out string note) { return Protonx.Available(out note); }

        static Protonx model;
        static readonly object modelLock = new object();

        static Protonx GetModel()
        {
            lock (modelLock)
            {
                if (model == null)
                {
                    string note;
                    if (!Availability(out note)) throw new InvalidOperationException(note);
                    model = new Protonx();
                }
                return model;
            }
        }

        public static bool IsLoaded { get { lock (modelLock) return model != null; } }

        public static void Shutdown() { lock (modelLock) { if (model != null) { model.Dispose(); model = null; } } }

        // --------------------------------------------------------------------------------------------
        // Chia dòng thành đoạn cho mô hình
        // --------------------------------------------------------------------------------------------
        static bool ShouldScan(string line)
        {
            int n = WordRe.Matches(line).Count;
            if (n == 0) return false;
            if (n >= 5 && !ViLetters.IsMatch(line)) return false;
            return true;
        }

        static readonly Regex SentenceCut = new Regex(@"(?<=[.!?;:])\s+");
        static readonly Regex CommaCut = new Regex(@"(?<=,)\s+");
        static readonly Regex Space = new Regex(@"\s+");

        static int WordCount(string s, int a, int b) { return TokenRe.Matches(s.Substring(a, b - a)).Count; }

        /// <summary>Cắt [a, b) tại các chỗ khớp cut (vị trí sau khoảng trắng), gom lại thành đoạn không quá MaxChunkWords từ.</summary>
        static List<int[]> Pack(string line, int a, int b, Regex cut, Func<string, int, int, List<int[]>> tooLong)
        {
            var pieces = new List<int[]>();
            int start = a;
            foreach (Match m in cut.Matches(line.Substring(a, b - a)))
            {
                pieces.Add(new[] { start, a + m.Index });
                start = a + m.Index + m.Length;
            }
            pieces.Add(new[] { start, b });
            var outp = new List<int[]>();
            int[] cur = null;
            foreach (var p in pieces)
            {
                if (WordCount(line, p[0], p[1]) > MaxChunkWords)
                {
                    if (cur != null) { outp.Add(cur); cur = null; }
                    outp.AddRange(tooLong(line, p[0], p[1]));
                    continue;
                }
                if (cur != null && WordCount(line, cur[0], p[1]) <= MaxChunkWords) cur = new[] { cur[0], p[1] };
                else { if (cur != null) outp.Add(cur); cur = p; }
            }
            if (cur != null) outp.Add(cur);
            return outp;
        }

        static List<int[]> HardSplit(string line, int a, int b)
        {
            var outp = new List<int[]>();
            var gaps = Space.Matches(line.Substring(a, b - a)).Cast<Match>().ToList();
            int start = a, words = 0;
            foreach (var g in gaps)
            {
                words++;
                if (words >= MaxChunkWords - 5) { outp.Add(new[] { start, a + g.Index }); start = a + g.Index + g.Length; words = 0; }
            }
            outp.Add(new[] { start, b });
            return outp;
        }

        /// <summary>Các đoạn [đầu, cuối) của một dòng, đã bỏ khoảng trắng hai đầu, mỗi đoạn không quá MaxChunkWords từ.</summary>
        static List<int[]> Chunks(string line)
        {
            int a = 0, b = line.Length;
            while (a < b && char.IsWhiteSpace(line[a])) a++;
            while (b > a && char.IsWhiteSpace(line[b - 1])) b--;
            if (a == b) return new List<int[]>();
            if (WordCount(line, a, b) <= MaxChunkWords) return new List<int[]> { new[] { a, b } };
            return Pack(line, a, b, SentenceCut, (l, x, y) => Pack(l, x, y, CommaCut, HardSplit))
                .Where(c => c[1] > c[0]).ToList();
        }

        // --------------------------------------------------------------------------------------------
        // So bản OCR với câu mô hình viết lại
        // --------------------------------------------------------------------------------------------
        class Change { public int S, E; public string Old, New, Kind; }   // Kind: dau | chu | khac

        static List<Change> Changes(string src, string dst)
        {
            var a = TokenRe.Matches(src).Cast<Match>().ToList();
            var b = TokenRe.Matches(dst).Cast<Match>().ToList();
            var outp = new List<Change>();
            var sm = new SequenceMatcher(a.Select(m => m.Value).ToList(), b.Select(m => m.Value).ToList());
            foreach (var op in sm.GetOpcodes())
            {
                if (op.Tag == "equal") continue;
                if (op.Tag == "replace" && op.I2 - op.I1 == op.J2 - op.J1)
                {
                    for (int k = 0; k < op.I2 - op.I1; k++)
                    {
                        var x = a[op.I1 + k]; string o = b[op.J1 + k].Value;
                        if (x.Value.ToLowerInvariant() == o.ToLowerInvariant()) continue;   // chỉ khác hoa/thường: giữ OCR
                        outp.Add(new Change
                        {
                            S = x.Index, E = x.Index + x.Length, Old = x.Value, New = o,
                            Kind = PhraseRules.StripMarks(x.Value) == PhraseRules.StripMarks(o) ? "dau" : "chu",
                        });
                    }
                    continue;
                }
                int s = op.I1 < a.Count ? a[op.I1].Index : src.Length;
                int e = op.I2 > op.I1 ? a[op.I2 - 1].Index + a[op.I2 - 1].Length : s;
                // Thay cả cụm: giữ nguyên dấu câu / khoảng trắng của câu mới giữa các từ.
                string nw = op.J2 > op.J1 ? dst.Substring(b[op.J1].Index, b[op.J2 - 1].Index + b[op.J2 - 1].Length - b[op.J1].Index) : "";
                outp.Add(new Change { S = s, E = e, Old = src.Substring(s, e - s), New = nw, Kind = "khac" });
            }
            return outp;
        }

        static readonly Regex ViSyllable = new Regex(@"^(?:ngh|ng|nh|ch|gh|gi|kh|ph|qu|th|tr|[bcdghklmnprstvx])?[aeiouy]{1,3}(?:ch|ng|nh|[cmnpt])?$");

        static bool IsSyllable(string word) { return Py.IsAlpha(word) && ViSyllable.IsMatch(PhraseRules.StripMarks(word)); }

        static bool IsTitle(string w) { return w.Length > 1 && char.IsUpper(w[0]) && Py.IsLower(w.Substring(1)); }

        /// <summary>Từ [start, end) nằm trong tên riêng: viết hoa chữ đầu và đứng cạnh một âm tiết khác cũng viết hoa chữ đầu
        /// (Hà My, Bính Ngọ, Đam Rông).</summary>
        static bool InProperName(string line, int start, int end)
        {
            var words = WordRe.Matches(line).Cast<Match>().ToList();
            int i = words.FindIndex(m => m.Index == start && m.Index + m.Length == end);
            if (i < 0 || !IsTitle(words[i].Value)) return false;
            foreach (int j in new[] { i - 1, i + 1 })
            {
                if (j < 0 || j >= words.Count) continue;
                int a = Math.Min(words[i].Index + words[i].Length, words[j].Index + words[j].Length);
                int b = Math.Max(words[i].Index, words[j].Index);
                if (Py.IsSpace(line.Substring(a, b - a)) && IsTitle(words[j].Value) && IsSyllable(words[j].Value)) return true;
            }
            return false;
        }

        static readonly Regex UrlRe = new Regex(@"(?i)(?:https?://|www\.)\S+|\S+@\S+");
        static readonly Regex SentenceEnd = new Regex(@"[.!?;:](?=\s|$)");

        /// <summary>Đoạn không sửa: câu toàn chữ không dấu (tiếng Anh...), địa chỉ web, thư điện tử.</summary>
        static List<int[]> ForeignSpans(string line)
        {
            var spans = new List<int[]>();
            int start = 0;
            var ends = SentenceEnd.Matches(line).Cast<Match>().Select(m => m.Index + m.Length).ToList();
            ends.Add(line.Length);
            foreach (int end in ends)
            {
                if (end <= start) continue;
                string seg = line.Substring(start, end - start);
                if (WordRe.Matches(seg).Count >= 4 && !ViLetters.IsMatch(seg)) spans.Add(new[] { start, end });
                start = end;
            }
            foreach (Match m in UrlRe.Matches(line)) spans.Add(new[] { m.Index, m.Index + m.Length });
            return spans;
        }

        static readonly Regex VvRe = new Regex(@"(?<!\w)V[ií]v(?!\w)");   // "V/v" (về việc) bị đọc thành "Vív"

        static VnDictionary Dict { get { return VnDictionary.Shared; } }

        /// <summary>Từ liền trước / liền sau [a, b) trong dòng (chỉ cách nhau khoảng trắng hoặc gạch nối), hoặc null.</summary>
        static void Neighbors(string line, int a, int b, out string prev, out string next)
        {
            prev = next = null;
            var words = WordRe.Matches(line).Cast<Match>().ToList();
            int i = words.FindIndex(m => m.Index == a && m.Index + m.Length == b);
            if (i < 0) return;
            Func<string, bool> gap = g => g.Length > 0 && g.All(ch => char.IsWhiteSpace(ch) || ch == '-');
            if (i > 0 && gap(line.Substring(words[i - 1].Index + words[i - 1].Length, a - words[i - 1].Index - words[i - 1].Length))) prev = words[i - 1].Value;
            if (i + 1 < words.Count && gap(line.Substring(b, words[i + 1].Index - b))) next = words[i + 1].Value;
        }

        static bool InCompound(VnDictionary d, string prev, string w, string next)
        {
            return (prev != null && d.IsCompound(prev, w)) || (next != null && d.IsCompound(w, next));
        }

        static bool UseDict { get { return Dict.HasMain; } }

        /// <summary>str.isdigit của Python: chữ số thập phân và chữ số trên / dưới dòng (², ₃).</summary>
        static bool IsPyDigit(char ch) { return CharUnicodeInfo.GetDigitValue(ch) >= 0; }

        /// <summary>Các dãy chữ số của một đoạn, theo thứ tự, để biết chỗ sửa có đổi số nào không.</summary>
        static string DigitRuns(string text)
        {
            var sb = new StringBuilder();
            for (int i = 0; i < text.Length; i++)
                if (IsPyDigit(text[i])) sb.Append(text[i]);
                else if (sb.Length > 0 && sb[sb.Length - 1] != ' ') sb.Append(' ');
            return sb.ToString().TrimEnd();
        }

        /// <summary>Một chữ cái bị OCR đọc thành chữ số («1ần» → «lần», «Đ1ều» → «Điều», «h0i» → «hỏi»): cùng độ dài, đúng một chữ số
        /// không đứng cuối, có từ hai chữ cái trở lên, bản sửa không còn chữ số. Đây là sửa chữ chứ không phải đổi số, nên vẫn xét như
        /// từ thường. Chữ số đứng cuối («a1», «khoản2»), ký hiệu in hoa («NĐ13») hay số kèm một chữ («2a», «5b» của điểm, khoản) thì không.</summary>
        static bool IsMisreadLetter(string s, string o)
        {
            return s.Length == o.Length && s.Count(IsPyDigit) == 1 && !IsPyDigit(s[s.Length - 1]) && !o.Any(IsPyDigit) && s.Any(char.IsLower) && s.Count(char.IsLetter) >= 2;
        }

        /// <summary>Năm bốn chữ số vô lý được mô hình sửa một chữ số thành năm hợp lý («2925» → «2025»): chỉ tô vàng để người dùng xem.</summary>
        static bool IsYearFix(string s, string o)
        {
            int a, b;
            return s.Length == 4 && o.Length == 4 && int.TryParse(s, out a) && int.TryParse(o, out b) && (a < 1900 || a > 2100) && b >= 1900 && b <= 2100
                && Enumerable.Range(0, 4).Count(i => s[i] != o[i]) == 1;
        }

        /// <summary>Từ OCR có chữ số: không bao giờ tự sửa, quyết định như _decide của bản Python (spell_correct.py).
        /// null = bỏ qua, false = tô vàng.</summary>
        static bool? DecideDigits(string s, string o)
        {
            var parts = WordRe.Matches(s).Cast<Match>().Select(m => m.Value).ToList();
            string letters = string.Concat(parts.ToArray());
            if (letters.Length <= 1) return null;                                           // toàn số (12, 15168), 1ý, m2: không đoán
            if (Py.IsUpper(letters) && letters.Length <= 5 && Py.IsUpper(o)) return null;   // ký hiệu in hoa đổi sang ký hiệu khác (NĐ13, QĐ1)
            if (Py.IsUpper(letters) && !IsSyllable(letters)) return null;                   // chữ viết tắt dài
            if (parts.Any(t => Py.IsAscii(t) && !ViSyllable.IsMatch(t.ToLowerInvariant()))) return null;   // Covid19, h0i: tiếng Anh, ký tự rác
            if (Py.IsAscii(letters) && letters.Length <= 2) return null;                    // a1, to2: quá ngắn để đoán
            return false;
        }

        /// <summary>true = tự sửa, false = tô vàng, null = bỏ qua. ruleMade = chỗ sửa do luật cụm cố định của ProtonX.
        /// Có từ điển: không đổi từ đúng thành từ không có trong từ điển; từ ghép với từ bên cạnh quyết định khi phân vân.</summary>
        static bool? Decide(Change c, string line, int lineStart, bool ruleMade)
        {
            string s = c.Old, o = c.New;
            // Luật cụm cố định chỉ sửa chữ; chỗ sửa gộp cả số mô hình đã đổi (đứng sát chỗ luật sửa) thì chỉ tô vàng.
            if (ruleMade) return DigitRuns(s) == DigitRuns(o) ? true : (bool?)false;
            if (c.Kind == "khac" || s.Length < 2) return null;
            if (s.Any(IsPyDigit) && !IsMisreadLetter(s, o)) return IsYearFix(s, o) ? false : DecideDigits(s, o);
            int a = lineStart + c.S, b = lineStart + c.E;
            var dict = Dict;
            bool useDict = UseDict;
            string prev = null, next = null;
            if (useDict) Neighbors(line, a, b, out prev, out next);
            bool srcOk = useDict ? dict.IsValid(s) : IsSyllable(s);
            bool newOk = !useDict || dict.IsValid(o) || o.Any(char.IsDigit);
            bool srcComp = useDict && InCompound(dict, prev, s, next);
            bool newComp = useDict && InCompound(dict, prev, o, next);
            if (c.Kind == "dau")
            {
                if (useDict)
                {
                    if (srcOk && !newOk) return null;          // mô hình đổi từ đúng thành từ không có trong từ điển
                    if (newComp && !srcComp) return true;      // thành từ ghép có nghĩa (Đà Lạt, Ủy ban): tự sửa cả trong tên riêng
                    if (srcComp && !newComp) return false;     // bản OCR đã ghép được với từ bên cạnh: chỉ tô vàng
                    // Cả hai đều là từ đúng (gói / gối, rao / rào) mà không từ ghép nào phân xử: chỉ tô vàng.
                    if (srcOk && newOk && !newComp) return false;
                }
                return InProperName(line, a, b) ? (bool?)false : true;
            }
            // khác chữ
            int d = PhraseRules.EditDistance(PhraseRules.StripMarks(s), PhraseRules.StripMarks(o));
            bool letters = Py.IsAlpha(s);
            bool abbrev = letters && Py.IsUpper(s) && !IsSyllable(s);   // CN, PGD, KHQLRR
            if (abbrev) return null;
            if (!srcOk && newOk && !(letters && s.Length <= 2) && (d <= 1 || (d <= 2 && s.Length >= 4))) return true;
            if (useDict && !srcOk && newOk && newComp && d <= 2 && !(letters && s.Length <= 1)) return true;
            if (useDict && srcOk && srcComp && !newComp) return null;  // từ OCR đúng và ghép được: mô hình đoán bừa
            if (d <= 2 && letters) return false;
            return null;
        }

        class Found { public int S, E; public string Wrong, Right, Cat; public bool Applied; }

        static bool Overlaps(List<Found> found, int a, int b) { return found.Any(f => f.S < b && a < f.E); }

        /// <summary>Sửa chính tả văn bản OCR, giữ nguyên cách xuống dòng. Trả về văn bản đã tự sửa; fixes = các chỗ
        /// sửa / cần xem (vị trí trong văn bản đã sửa).</summary>
        public static string CorrectText(string text, out List<Fix> fixes, List<string> errors = null)
        {
            fixes = new List<Fix>();
            if (text.Trim().Length == 0) return text;
            var m = GetModel();
            var dict = Dict;
            bool useDict = UseDict;
            var lines = text.Split('\n');
            var lineStarts = new int[lines.Length];
            var segs = new List<int[]>();       // dòng, đầu, cuối (trong dòng)
            int pos = 0;
            for (int i = 0; i < lines.Length; i++)
            {
                lineStarts[i] = pos;
                pos += lines[i].Length + 1;
                if (!ShouldScan(lines[i])) continue;
                foreach (var c in Chunks(lines[i])) segs.Add(new[] { i, c[0], c[1] });
            }
            var srcs = segs.Select(sg => lines[sg[0]].Substring(sg[1], sg[2] - sg[1]).Replace(MarkAppliedOpen, ' ').Replace(MarkAppliedClose, ' ')
                .Replace(MarkReviewOpen, ' ').Replace(MarkReviewClose, ' ')).ToList();
            var raw = m.Raw(srcs);
            var found = new List<Found>();
            var foreignCache = new Dictionary<int, List<int[]>>();
            var protCache = new Dictionary<int, List<int[]>>();
            Func<int, List<int[]>> foreignOf = li => { if (!foreignCache.ContainsKey(li)) foreignCache[li] = ForeignSpans(lines[li]); return foreignCache[li]; };
            Func<int, List<int[]>> protOf = li => { if (!protCache.ContainsKey(li)) protCache[li] = ProtectedSpans(lines[li]); return protCache[li]; };
            // Từ sai của người dùng (tusai.txt) và "V/v" đọc thành "Vív": luôn xử lý, trước mô hình.
            var wrongAt = new Dictionary<int, Found>();
            for (int i = 0; i < lines.Length; i++)
            {
                foreach (Match v in VvRe.Matches(lines[i]))
                    found.Add(new Found { S = lineStarts[i] + v.Index, E = lineStarts[i] + v.Index + v.Length, Wrong = v.Value, Right = "V/v", Cat = "spelling", Applied = true });
                foreach (var w in dict.FindWrong(lines[i]))
                {
                    int a = lineStarts[i] + w.Item1, b = a + w.Item2;
                    if (Overlaps(found, a, b)) continue;
                    string word = lines[i].Substring(w.Item1, w.Item2);
                    var f = new Found { S = a, E = b, Wrong = word, Right = w.Item3, Cat = w.Item3.Length > 0 ? "spelling" : "uncertain", Applied = w.Item3.Length > 0 };
                    if (!f.Applied) f.Right = dict.Closest(word) ?? "";
                    found.Add(f);
                    wrongAt[a] = f;
                }
            }
            var touched = new List<int[]>();   // chỗ mô hình đã đổi (dù có nhận hay không)
            for (int k = 0; k < segs.Count; k++)
            {
                if (raw[k].Length == 0) continue;
                int li = segs[k][0], off = segs[k][1];
                string line = lines[li], src = srcs[k];
                string kept = PhraseRules.KeepSource(src, raw[k]);
                string final;
                try { final = m.ApplyRules(src, raw[k]); }
                catch (Exception ex) { if (errors != null) errors.Add(ex.Message); final = kept; }
                var modelMade = new HashSet<string>(Changes(src, kept).Select(c => c.S + "|" + c.E + "|" + c.New));
                var foreign = foreignOf(li);
                var prot = protOf(li);
                foreach (var c in Changes(src, final))
                {
                    int a = off + c.S, b = off + c.E;
                    if (b <= a) continue;
                    touched.Add(new[] { lineStarts[li] + a, lineStarts[li] + b });
                    Found wf;
                    if (wrongAt.TryGetValue(lineStarts[li] + a, out wf) && !wf.Applied && wf.E == lineStarts[li] + b) { wf.Right = c.New; continue; }
                    if (Overlaps(found, lineStarts[li] + a, lineStarts[li] + b)) continue;
                    if (foreign.Any(f => f[0] < b && a < f[1])) continue;
                    if (prot.Any(p => p[0] < b && a < p[1])) continue;
                    bool ruleMade = !modelMade.Contains(c.S + "|" + c.E + "|" + c.New);
                    bool? decision = Decide(c, line, off, ruleMade);
                    if (decision == null) continue;
                    found.Add(new Found
                    {
                        S = lineStarts[li] + a, E = lineStarts[li] + b, Wrong = line.Substring(a, b - a), Right = c.New,
                        Cat = decision.Value ? "spelling" : "uncertain", Applied = decision.Value,
                    });
                }
            }
            // Từ không có trong từ điển mà mô hình để nguyên: gợi ý từ gần nhất (tô vàng), như ChinhtaAI.
            if (useDict)
                foreach (var sg in segs)
                {
                    int li = sg[0];
                    string line = lines[li];
                    var foreign = foreignOf(li);
                    var prot = protOf(li);
                    foreach (Match w in WordRe.Matches(line.Substring(sg[1], sg[2] - sg[1])))
                    {
                        int a = sg[1] + w.Index, b = a + w.Length, ga = lineStarts[li] + a, gb = lineStarts[li] + b;
                        string word = w.Value;
                        if (word.Length < 2 || Py.IsUpper(word) || dict.IsValid(word)) continue;
                        if (Py.IsAscii(word) && !IsSyllable(word)) continue;   // email, Link: từ nước ngoài
                        if (IsTitle(word) && InProperName(line, a, b)) continue;
                        if (b < line.Length && char.IsDigit(line[b]) || a > 0 && char.IsDigit(line[a - 1])) continue;
                        if (Overlaps(found, ga, gb) || touched.Any(t => t[0] < gb && ga < t[1])) continue;
                        if (foreign.Any(f => f[0] < b && a < f[1]) || prot.Any(p => p[0] < b && a < p[1])) continue;
                        string best = dict.Closest(word, 1);
                        if (best == null) continue;
                        if (char.IsUpper(word[0])) best = char.ToUpperInvariant(best[0]) + best.Substring(1);
                        found.Add(new Found { S = ga, E = gb, Wrong = word, Right = best, Cat = "uncertain", Applied = false });
                    }
                }
            found = found.OrderBy(f => f.S).ToList();
            var outp = new StringBuilder();
            int cursor = 0;
            foreach (var f in found)
            {
                if (f.S < cursor) continue;
                outp.Append(text, cursor, f.S - cursor);
                string piece = f.Applied ? f.Right : f.Wrong;
                fixes.Add(new Fix(outp.Length, outp.Length + piece.Length, f.Wrong, f.Right, f.Cat, f.Applied));
                outp.Append(piece);
                cursor = f.E;
            }
            outp.Append(text.Substring(cursor));
            return outp.ToString();
        }

        /// <summary>Thêm chỗ OCR đọc không chắc (đọc kỹ) vào danh sách Fix, chỉ để tô vàng; dời vị trí theo các chỗ đã sửa.</summary>
        public static List<Fix> AddDoubts(string original, List<Fix> fixes, List<Doubt> doubts)
        {
            var merged = new List<Fix>(fixes);
            var ordered = fixes.OrderBy(f => f.Start).ToList();
            int k = 0, shift = 0;
            foreach (var d in doubts)
            {
                while (k < ordered.Count && ordered[k].Start - shift + ordered[k].Wrong.Length <= d.Start)
                {
                    shift += (ordered[k].End - ordered[k].Start) - ordered[k].Wrong.Length;
                    k++;
                }
                if (k < ordered.Count && ordered[k].Start - shift < d.End) continue;
                merged.Add(new Fix(d.Start + shift, d.End + shift, original.Substring(d.Start, d.End - d.Start), d.Other, "ocr", false));
            }
            return merged.OrderBy(f => f.Start).ToList();
        }

        /// <summary>Chèn ký tự đánh dấu quanh chỗ đã sửa (xanh) / cần xem (vàng) cho bước xuất Word.</summary>
        public static string Mark(string text, List<Fix> fixes)
        {
            var sb = new StringBuilder();
            int cursor = 0;
            foreach (var f in fixes.OrderBy(f => f.Start))
            {
                if (f.Start < cursor) continue;
                sb.Append(text, cursor, f.Start - cursor)
                  .Append(f.Applied ? MarkAppliedOpen : MarkReviewOpen)
                  .Append(text, f.Start, f.End - f.Start)
                  .Append(f.Applied ? MarkAppliedClose : MarkReviewClose);
                cursor = f.End;
            }
            sb.Append(text.Substring(cursor));
            return sb.ToString();
        }
    }
}
