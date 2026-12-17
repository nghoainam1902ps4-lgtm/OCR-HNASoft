using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OcrTiengViet
{
    /// <summary>Luật chạy sau mô hình sửa câu ProtonX, chép từ phrase_rules.py của ProtonX (mã giấy phép MIT):
    /// keep_source (giữ lại tên riêng viết hoa và số dài mà mô hình đã đổi) và PhraseRules (trả dấu cho cụm cố định:
    /// quốc hiệu, tiêu ngữ, nhãn biểu mẫu, địa danh, ngày tháng viết bằng chữ...). Dữ liệu cụm từ: phrase_rules.json.</summary>
    public class PhraseRules
    {
        // ------------------------------------------------------------------ hằng số và hàm dùng chung
        const string W = @"[\p{L}\p{N}_]";                       // \w của Python
        const string Letters = @"[\p{L}\p{Nl}\p{No}]";            // [^\W\d_] của Python
        const string Alnum = @"[\p{L}\p{N}]";                     // [^\W_]
        public static readonly Regex Word = new Regex(Letters + "+");
        const string Separator = @"[\s\-‐-―]+";
        static readonly Regex DateToken = new Regex(Alnum + @"+|[.…_]{2,}|…");
        static readonly Dictionary<string, int> Digit = new Dictionary<string, int>
        {
            {"khong",0},{"mot",1},{"hai",2},{"ba",3},{"bon",4},{"tu",4},{"nam",5},{"lam",5},{"sau",6},{"bay",7},{"tam",8},{"chin",9}
        };
        static readonly HashSet<string> NumberWords = new HashSet<string>(Digit.Keys.Concat(new[] { "muoi", "tram", "nghin", "ngan", "linh", "le" }));
        static readonly Dictionary<string, int> MonthWords = new Dictionary<string, int> { { "gieng", 1 }, { "chap", 12 } };
        static readonly Dictionary<string, string> Spelling = new Dictionary<string, string>
        {
            {"khong","không"},{"mot","một"},{"hai","hai"},{"ba","ba"},{"bon","bốn"},{"tu","tư"},{"nam","năm"},{"lam","lăm"},{"sau","sáu"},
            {"bay","bảy"},{"tam","tám"},{"chin","chín"},{"tram","trăm"},{"nghin","nghìn"},{"ngan","ngàn"},{"linh","linh"},{"le","lẻ"},
            {"gieng","giêng"},{"chap","chạp"},{"mong","mồng"},{"mung","mùng"},{"ngay","ngày"},{"thang","tháng"}
        };
        static readonly Dictionary<string, string[]> AlsoRight = new Dictionary<string, string[]> { { "bay", new[] { "bẩy" } } };
        static readonly HashSet<string> NameWords = new HashSet<string>(Py.Split(
            "nguyen tran le pham hoang huynh phan vu vo dang bui do ho ngo duong ly dinh dao doan lam " +
            "luong mai trinh truong cao ha la thai ta chu tang van thi huu duc cong quang minh ngoc xuan kim ba " +
            "trong quoc nhu phuong hoai gia tuan anh"));
        static readonly HashSet<string> NotMisread = new HashSet<string> { "viec", "vien" };
        static readonly HashSet<string> BeforeBiet = new HashSet<string> { "dac", "phan", "cach", "khac", "rieng", "tam", "tu", "tien", "ly", "giet" };
        const int ShortLineWords = 10;
        static readonly Regex Syllable = new Regex(@"\A(?:ngh|ng|nh|ch|gh|gi|kh|ph|qu|th|tr|[bcdghklmnprstvx])?[aeiouy]{1,3}(?:ch|ng|nh|[cmnpt])?\z");
        const int NameGuardDistance = 2;
        static readonly Regex NgayBeforeNumericDate = new Regex(@"(?<!" + W + @")ngay(?=\s*:?\s*\d{1,2}\s*[/.\-]\s*\d{1,2}(?!\d))");
        static readonly Regex Number = new Regex(@"(?<!" + Alnum + @")\d(?:[\d./,:\-]*\d)?(?!" + Alnum + ")");
        static readonly Regex DateRe = new Regex(@"\A(\d{1,2})([/.\-])(\d{1,2})\2(\d{4})\z");
        const string Hyphen = @"\s*[\-‐-―]\s*";

        static readonly Dictionary<char, char> Base = BuildBase();

        static Dictionary<char, char> BuildBase()
        {
            var d = new Dictionary<char, char>();
            foreach (var range in new[] { new[] { 0xC0, 0x250 }, new[] { 0x1E00, 0x1F00 } })
                for (int code = range[0]; code < range[1]; code++)
                {
                    string dec = ((char)code).ToString().Normalize(NormalizationForm.FormD);
                    if (dec.Length > 1 && dec[0] < 128 && char.IsLetter(dec[0])) d[(char)code] = dec[0];
                }
            d['đ'] = 'd'; d['Đ'] = 'D'; d['ð'] = 'd'; d['Ð'] = 'D';
            return d;
        }

        /// <summary>Chữ thường bỏ dấu, cùng độ dài với chuỗi vào (NFC).</summary>
        public static string StripMarks(string text)
        {
            var c = new char[text.Length];
            for (int i = 0; i < text.Length; i++)
            {
                char b;
                c[i] = char.ToLowerInvariant(Base.TryGetValue(text[i], out b) ? b : text[i]);
            }
            return new string(c);
        }

        static readonly string ToneMarks = "̣̀́̉̃";

        /// <summary>Cách viết không kể vị trí dấu thanh: hoà và hòa cho cùng một khoá.</summary>
        public static string Form(string word)
        {
            string dec = word.ToLowerInvariant().Normalize(NormalizationForm.FormD);
            var tones = new StringBuilder();
            var rest = new StringBuilder();
            foreach (char c in dec)
            {
                int t = ToneMarks.IndexOf(c);
                if (t >= 0) tones.Append("fsrxj"[t]); else rest.Append(c);
            }
            return rest.ToString().Normalize(NormalizationForm.FormC) + "\u0001" + tones;
        }

        static string Forms(IEnumerable<string> words) { return string.Join("\u0002", words.Select(Form)); }

        static bool CharUpper(char c) { return char.IsUpper(c); }

        static string MatchCase(string source, string canonical, bool upper = false)
        {
            var sb = new StringBuilder();
            int n = Math.Min(source.Length, canonical.Length);
            for (int i = 0; i < n; i++)
            {
                char s = source[i], c = canonical[i];
                if (StripMarks(s.ToString()) != StripMarks(c.ToString()))
                    sb.Append(upper || (i == 0 && CharUpper(s)) ? char.ToUpperInvariant(c) : char.ToLowerInvariant(c));
                else
                    sb.Append(CharUpper(s) ? char.ToUpperInvariant(c) : char.ToLowerInvariant(c));
            }
            return sb.ToString();
        }

        static bool WrittenInCapitals(IList<string> words)
        {
            var tail = words.SelectMany(w => w.Skip(1)).Where(char.IsLetter).ToList();
            return tail.Count > 0 && tail.Count(char.IsUpper) > tail.Count / 2.0;
        }

        public static int EditDistance(string a, string b)
        {
            var prev = Enumerable.Range(0, b.Length + 1).ToArray();
            for (int i = 1; i <= a.Length; i++)
            {
                var cur = new int[b.Length + 1];
                cur[0] = i;
                for (int j = 1; j <= b.Length; j++)
                    cur[j] = Math.Min(Math.Min(prev[j] + 1, cur[j - 1] + 1), prev[j - 1] + (a[i - 1] != b[j - 1] ? 1 : 0));
                prev = cur;
            }
            return prev[b.Length];
        }

        static string CasedLike(string source, string canonical, bool upper)
        {
            if (upper || (source.Length > 1 && Py.IsUpper(source))) return canonical.ToUpperInvariant();
            return source.Length > 0 && CharUpper(source[0]) && canonical.Length > 0 ? char.ToUpperInvariant(canonical[0]) + canonical.Substring(1) : canonical;
        }

        static int LineStart(string s, int pos) { return pos <= 0 ? 0 : s.LastIndexOf('\n', pos - 1) + 1; }
        static int LineEnd(string s, int pos) { int i = pos > s.Length ? -1 : s.IndexOf('\n', pos); return i < 0 ? s.Length : i; }
        static List<string> Words(string s) { return Word.Matches(s).Cast<Match>().Select(m => m.Value).ToList(); }

        static bool IsLabel(string stripped, List<int[]> spans)
        {
            int ls = LineStart(stripped, spans[0][0]);
            int le = LineEnd(stripped, spans[spans.Count - 1][1]);
            if (Words(stripped.Substring(ls, spans[0][0] - ls)).Any(w => w.Length > 1)) return false;
            string rest = stripped.Substring(spans[spans.Count - 1][1], Math.Max(0, le - spans[spans.Count - 1][1]));
            return rest.Trim().Length == 0 || (rest.Contains(":") && Words(rest.Split(':')[0]).Count <= 4);
        }

        static bool InContext(string stripped, List<int[]> spans, IList<string> after)
        {
            int ls = LineStart(stripped, spans[0][0]);
            int le = LineEnd(stripped, spans[spans.Count - 1][1]);
            string before = stripped.Substring(ls, spans[0][0] - ls);
            foreach (string a in after)
            {
                var found = Regex.Matches(before, "(?<!" + W + ")" + Regex.Escape(a) + "(?!" + W + ")").Cast<Match>().ToList();
                if (found.Count > 0)
                {
                    string gap = before.Substring(found[found.Count - 1].Index + found[found.Count - 1].Length);
                    if (gap.Contains(":") && Words(gap).Count <= 8) return true;
                }
            }
            return Words(before).Count == 0 && Words(stripped.Substring(spans[spans.Count - 1][1], Math.Max(0, le - spans[spans.Count - 1][1]))).Count == 0;
        }

        static bool IsSyllable(string word) { return Syllable.IsMatch(StripMarks(word)); }

        // ------------------------------------------------------------------ keep_source

        /// <summary>Đặt lại từ viết HOA của câu vào (tên hiếm) mà mô hình đã thay bằng từ khác cách 2+ chữ.</summary>
        public static string KeepNames(string source, string output)
        {
            source = Py.Nfc(source); output = Py.Nfc(output);
            var src = Word.Matches(source).Cast<Match>().ToList();
            var outw = Word.Matches(output).Cast<Match>().ToList();
            var sm = new SequenceMatcher(src.Select(m => StripMarks(m.Value)).ToList(), outw.Select(m => StripMarks(m.Value)).ToList());
            var edits = new List<Tuple<int, int, string>>();
            foreach (var op in sm.GetOpcodes())
            {
                if (op.Tag != "replace" || op.I2 - op.I1 != op.J2 - op.J1) continue;
                for (int k = 0; k < op.I2 - op.I1; k++)
                {
                    var s = src[op.I1 + k]; var o = outw[op.J1 + k];
                    string word = s.Value, nw = o.Value;
                    if (word.Length < 2 || !Py.IsUpper(word) || !Py.IsUpper(nw) || !IsSyllable(word)) continue;
                    int distance = EditDistance(StripMarks(word), StripMarks(nw));
                    if (distance >= NameGuardDistance && 2 * distance >= Math.Max(word.Length, nw.Length))
                        edits.Add(Tuple.Create(o.Index, o.Index + o.Length, word));
                }
            }
            for (int i = edits.Count - 1; i >= 0; i--)
                output = output.Substring(0, edits[i].Item1) + edits[i].Item3 + output.Substring(edits[i].Item2);
            return output;
        }

        static bool YearFix(string before, string after)
        {
            var o = DateRe.Match(before); var n = DateRe.Match(after);
            if (!o.Success || !n.Success) return false;
            if (o.Groups[1].Value != n.Groups[1].Value || o.Groups[2].Value != n.Groups[2].Value || o.Groups[3].Value != n.Groups[3].Value) return false;
            long d = ToInt(o.Groups[1].Value), m = ToInt(o.Groups[3].Value), y = ToInt(o.Groups[4].Value), ny = ToInt(n.Groups[4].Value);
            return 1 <= d && d <= 31 && 1 <= m && m <= 12 && !(1900 <= y && y <= 2100) && 1900 <= ny && ny <= 2100;
        }

        static long ToInt(string digits)
        {
            if (digits.Length > 15) return long.MaxValue;
            long v = 0;
            foreach (char c in digits) v = v * 10 + (long)char.GetNumericValue(c);
            return v;
        }

        /// <summary>Đặt lại số 4+ ký tự mà mô hình đã đổi chữ số tại chỗ (cùng độ dài, cùng dấu ngăn cách).</summary>
        public static string KeepNumbers(string source, string output)
        {
            var src = Number.Matches(source).Cast<Match>().ToList();
            var outn = Number.Matches(output).Cast<Match>().ToList();
            var sm = new SequenceMatcher(src.Select(m => m.Value).ToList(), outn.Select(m => m.Value).ToList());
            var edits = new List<Tuple<int, int, string>>();
            foreach (var op in sm.GetOpcodes())
            {
                if (op.Tag != "replace" || op.I2 - op.I1 != op.J2 - op.J1) continue;
                for (int k = 0; k < op.I2 - op.I1; k++)
                {
                    string x = src[op.I1 + k].Value, y = outn[op.J1 + k].Value;
                    var o = outn[op.J1 + k];
                    bool same = x.Length == y.Length && x.Length >= 4;
                    for (int i = 0; same && i < x.Length; i++)
                        same = char.IsDigit(x[i]) == char.IsDigit(y[i]) && (char.IsDigit(x[i]) || x[i] == y[i]);
                    if (same && !YearFix(x, y)) edits.Add(Tuple.Create(o.Index, o.Index + o.Length, x));
                }
            }
            for (int i = edits.Count - 1; i >= 0; i--)
                output = output.Substring(0, edits[i].Item1) + edits[i].Item3 + output.Substring(edits[i].Item2);
            return output;
        }

        public static string KeepSource(string source, string output) { return KeepNumbers(source, KeepNames(source, output)); }

        // ------------------------------------------------------------------ số viết bằng chữ

        static int? DigitAt(List<string> words, int k) { int v; return k < words.Count && Digit.TryGetValue(words[k], out v) ? v : (int?)null; }

        static int? ParseNumber(List<string> words)
        {
            int value = 0, i = 0, n = words.Count;
            if (DigitAt(words, i) != null && i + 1 < n && (words[i + 1] == "nghin" || words[i + 1] == "ngan")) { value = DigitAt(words, i).Value * 1000; i += 2; }
            if (DigitAt(words, i) != null && i + 1 < n && words[i + 1] == "tram") { value += DigitAt(words, i).Value * 100; i += 2; }
            if (i < n && (words[i] == "linh" || words[i] == "le"))
            {
                var d = DigitAt(words, i + 1);
                if (d == null || d == 0 || i + 2 != n) return null;
                return value + d.Value;
            }
            if (DigitAt(words, i) != null && DigitAt(words, i) >= 2 && i + 1 < n && words[i + 1] == "muoi") { value += DigitAt(words, i).Value * 10; i += 2; }
            else if (i < n && words[i] == "muoi") { value += 10; i += 1; }
            var last = DigitAt(words, i);
            if (last != null && last != 0) { value += last.Value; i += 1; }
            return i == n && n > 0 ? value : (int?)null;
        }

        static List<Tuple<string, string[]>> NumberSpelling(List<string> words)
        {
            var outp = new List<Tuple<string, string[]>>();
            for (int index = 0; index < words.Count; index++)
            {
                string word = words[index];
                string previous = outp.Count > 0 ? outp[outp.Count - 1].Item1 : null;
                if (word == "muoi")
                {
                    int d;
                    bool tens = index > 0 && (Digit.TryGetValue(words[index - 1], out d) ? d : 0) >= 2;
                    outp.Add(Tuple.Create(tens ? "mươi" : "mười", new string[0]));
                }
                else if (word == "mot" && previous == "mươi") outp.Add(Tuple.Create("mốt", new[] { "một" }));
                else
                {
                    string[] also;
                    outp.Add(Tuple.Create(Spelling[word], AlsoRight.TryGetValue(word, out also) ? also : new string[0]));
                }
            }
            return outp;
        }

        // ------------------------------------------------------------------ dữ liệu cụm từ

        class Entry
        {
            public string Text, Group, LettersMode;
            public List<string> WordsL;
            public List<bool> Caps, Slash;
            public bool Proper, Label, Frame;
            public List<string> After;
            public HashSet<string> Not;
            public List<List<string>> Misreads;
            public HashSet<string> Allow;
        }

        class Edit { public int End; public string New, Rule; }

        readonly Dictionary<string, Entry> phrases = new Dictionary<string, Entry>();
        readonly Dictionary<string, Regex> separators = new Dictionary<string, Regex>();
        readonly Dictionary<string, List<Regex>> byFirst = new Dictionary<string, List<Regex>>();
        readonly List<string[]> longKeys = new List<string[]>();
        readonly List<Tuple<string[], Entry>> letterKeys = new List<Tuple<string[], Entry>>();
        readonly List<Tuple<List<string>, Entry>> misreadKeys = new List<Tuple<List<string>, Entry>>();
        readonly List<Tuple<List<Tuple<int?, Regex>>, List<string>, Entry>> frames = new List<Tuple<List<Tuple<int?, Regex>>, List<string>, Entry>>();

        static object Opt(Dictionary<string, object> item, Dictionary<string, object> group, string name)
        {
            object v;
            if (item != null && item.TryGetValue(name, out v)) return v;
            return group.TryGetValue(name, out v) ? v : null;
        }

        static List<string> StrList(object o) { var l = o as List<object>; return l == null ? new List<string>() : l.Cast<string>().ToList(); }
        static bool Bool(object o) { return o is bool && (bool)o; }

        public PhraseRules(string path)
        {
            var data = (Dictionary<string, object>)Json.Parse(File.ReadAllText(path, Encoding.UTF8));
            object lo;
            var learned = data.TryGetValue("learned", out lo) ? (Dictionary<string, object>)lo : new Dictionary<string, object>();
            var order = new List<string>();
            foreach (Dictionary<string, object> group in (List<object>)data["groups"])
            {
                foreach (object raw in (List<object>)group["phrases"])
                {
                    var item = raw as Dictionary<string, object>;
                    string text = Py.Nfc(item == null ? (string)raw : (string)item["text"]);
                    var words = Words(text);
                    string key = string.Join(" ", words.Select(StripMarks));
                    var l = learned.TryGetValue(key, out lo) ? (Dictionary<string, object>)lo : new Dictionary<string, object>();
                    var allow = (item == null ? new List<string>() : StrList(item.ContainsKey("allow") ? item["allow"] : null));
                    allow.AddRange(StrList(l.ContainsKey("allow") ? l["allow"] : null));
                    string spelling = l.ContainsKey("spelling") ? l["spelling"] as string : null;
                    if (!string.IsNullOrEmpty(spelling) && Forms(Py.Split(spelling)) == Forms(words)) words = Py.Split(spelling).ToList();
                    var entry = new Entry
                    {
                        Text = text,
                        WordsL = words.Select(w => w.ToLowerInvariant()).ToList(),
                        Group = (string)group["name"],
                        Caps = Words(text).Select(w => char.IsUpper(w[0])).ToList(),
                        Proper = Bool(group.ContainsKey("proper") ? group["proper"] : null),
                        LettersMode = Opt(item, group, "letters") as string,
                        Label = Bool(Opt(item, group, "label")),
                        After = StrList(Opt(item, group, "after")).Select(StripMarks).ToList(),
                        Not = new HashSet<string>(StrList(Opt(item, group, "not"))),
                        Misreads = StrList(Opt(item, group, "misreads")).Select(m => Words(Py.Nfc(m)).Select(StripMarks).ToList()).ToList(),
                        Slash = Regex.Split(text, Letters + "+").Skip(1).Reverse().Skip(1).Reverse().Select(s => s.Contains("/")).ToList(),
                        Frame = Bool(Opt(item, group, "frame")),
                        Allow = new HashSet<string>(allow.Select(a => Forms(Words(Py.Nfc(a))))),
                    };
                    if (!phrases.ContainsKey(key)) order.Add(key);
                    phrases[key] = entry;
                }
            }
            var keys = order.OrderByDescending(k => k.Length).ToList();   // ổn định như sorted(..., reverse=True)
            foreach (string k in keys)
            {
                string sep = phrases[k].Text.Contains("-") ? Separator : phrases[k].Text.Contains("/") ? @"(?:\s*/\s*|\s+)" : @"\s+";
                string body = string.Join(sep, Py.Split(k).Select(Regex.Escape));
                separators[k] = new Regex(@"\A(?:" + sep + @")\z");
                string first = Py.Split(k)[0];
                if (!byFirst.ContainsKey(first)) byFirst[first] = new List<Regex>();
                byFirst[first].Add(new Regex(@"\G(?:" + body + ")(?!" + W + ")"));
            }
            foreach (string k in keys) if (Py.Split(k).Length >= 5) longKeys.Add(Py.Split(k));
            foreach (string k in keys) if (!string.IsNullOrEmpty(phrases[k].LettersMode)) letterKeys.Add(Tuple.Create(Py.Split(k), phrases[k]));
            foreach (string k in keys) foreach (var m in phrases[k].Misreads) misreadKeys.Add(Tuple.Create(m, phrases[k]));
            foreach (string k in keys)
            {
                var entry = phrases[k];
                if (!entry.Frame) continue;
                var parts = Regex.Split(entry.Text, Hyphen).Select(p => p.Trim()).ToList();
                var literal = parts.Select(p => string.Join(@"\s+", Words(StripMarks(p)).Select(Regex.Escape))).ToList();
                var patterns = new List<Tuple<int?, Regex>> { Tuple.Create((int?)null, new Regex("(?<!" + W + ")" + string.Join(Hyphen, literal) + "(?!" + W + ")")) };
                for (int odd = 0; odd < parts.Count; odd++)
                    for (int n = 1; n < 4; n++)
                    {
                        var body = Enumerable.Range(0, parts.Count).Select(i => i == odd
                            ? "(" + Letters + "+" + string.Concat(Enumerable.Repeat(@"(?:\s+" + Letters + "+)", n - 1)) + ")"
                            : "(" + literal[i] + ")");
                        patterns.Add(Tuple.Create((int?)odd, new Regex(@"\G(?<!" + W + ")" + string.Join(Hyphen, body) + "(?!" + W + ")")));
                    }
                frames.Add(Tuple.Create(patterns, parts, entry));
            }
        }

        // ------------------------------------------------------------------ áp dụng

        public string Apply(string text)
        {
            string original = text;
            text = Py.Nfc(text);
            string stripped = StripMarks(text);
            var edits = new SortedDictionary<int, Edit>();
            DoPhrases(text, stripped, edits);
            DoLongPhrases(text, stripped, edits);
            DoLetters(text, stripped, edits);
            DoMisreads(text, stripped, edits);
            DoFrames(text, stripped, edits);
            DoDates(text, stripped, edits);
            if (edits.Count == 0) return original;
            var sb = new StringBuilder(text);
            foreach (var kv in edits.Reverse())
            {
                sb.Remove(kv.Key, kv.Value.End - kv.Key);
                sb.Insert(kv.Key, kv.Value.New);
            }
            return sb.ToString();
        }

        static bool Overlaps(SortedDictionary<int, Edit> edits, int start, int end)
        {
            foreach (var kv in edits) if (start < kv.Value.End && kv.Key < end) return true;
            return false;
        }

        static void EditWord(string text, SortedDictionary<int, Edit> edits, int start, int end, string canonical, IEnumerable<string> accepted, string rule, bool upper = false)
        {
            string word = text.Substring(start, end - start);
            string f = Form(word);
            if (f == Form(canonical) || accepted.Any(a => Form(a) == f)) return;
            if (Overlaps(edits, start, end)) return;
            string nw = MatchCase(word, canonical, upper);
            if (nw.Length == word.Length) edits[start] = new Edit { End = end, New = nw, Rule = rule };
        }

        void FixWords(string text, List<int[]> spans, Entry entry, SortedDictionary<int, Edit> edits, string rule, string stripped = null, bool shortLine = true)
        {
            var words = spans.Select(s => text.Substring(s[0], s[1] - s[0])).ToList();
            bool capitalized = words.All(w => char.IsUpper(w[0]));
            if (entry.Proper && !words.Zip(entry.Caps, (w, cap) => !cap || char.IsUpper(w[0])).All(x => x)) return;
            if (rule != "long_phrase" && words.All(Py.IsAscii)) return;
            if (entry.After.Count > 0)
            {
                if (stripped == null || !InContext(stripped, spans, entry.After)) return;
            }
            else if (stripped != null)
            {
                var before = Words(stripped.Substring(0, spans[0][0]));
                if (entry.Proper && before.Count > 0 && NameWords.Contains(before[before.Count - 1])) return;
                bool label = stripped.Substring(spans[spans.Count - 1][1]).TrimStart().StartsWith(":");
                if (!entry.Proper && spans.Count < 4 && !(shortLine || capitalized || label)) return;
            }
            if (entry.Label && stripped != null && !IsLabel(stripped, spans)) return;
            if (entry.After.Count == 0 && entry.Allow.Contains(Forms(words))) return;
            bool upper = WrittenInCapitals(words);
            for (int i = 0; i < Math.Min(spans.Count, entry.WordsL.Count); i++)
                EditWord(text, edits, spans[i][0], spans[i][1], entry.WordsL[i], new string[0], rule, upper);
            Slash(text, stripped, spans, entry, edits, rule);
        }

        static void Slash(string text, string stripped, List<int[]> spans, Entry entry, SortedDictionary<int, Edit> edits, string rule)
        {
            if (stripped == null || !entry.Slash.Any(x => x) || !stripped.Substring(spans[spans.Count - 1][1]).TrimStart().StartsWith(":")) return;
            for (int k = 0; k < entry.Slash.Count && k + 1 < spans.Count; k++)
            {
                int a = spans[k][1], b = spans[k + 1][0];
                if (entry.Slash[k] && !text.Substring(a, b - a).Contains("/") && !Overlaps(edits, a, b))
                    edits[a] = new Edit { End = b, New = "/", Rule = rule };
            }
        }

        static List<int[]> SpansOf(string s) { return Word.Matches(s).Cast<Match>().Select(m => new[] { m.Index, m.Index + m.Length }).ToList(); }

        void DoPhrases(string text, string stripped, SortedDictionary<int, Edit> edits)
        {
            bool shortLine = Word.Matches(stripped).Count <= ShortLineWords;
            var candidates = new List<Tuple<int, int, List<int[]>, Entry, double>>();
            foreach (Match word in Word.Matches(stripped))
            {
                List<Regex> pats;
                if (!byFirst.TryGetValue(word.Value, out pats)) continue;
                foreach (var pattern in pats)
                {
                    var match = pattern.Match(stripped, word.Index);
                    if (!match.Success) continue;
                    var spans = Word.Matches(match.Value).Cast<Match>().Select(m => new[] { word.Index + m.Index, word.Index + m.Index + m.Length }).ToList();
                    Entry entry;
                    if (!phrases.TryGetValue(string.Join(" ", spans.Select(s => stripped.Substring(s[0], s[1] - s[0]))), out entry)) continue;
                    int good = 0;
                    for (int i = 0; i < Math.Min(spans.Count, entry.WordsL.Count); i++)
                        if (Form(text.Substring(spans[i][0], spans[i][1] - spans[i][0])) == Form(entry.WordsL[i])) good++;
                    candidates.Add(Tuple.Create(match.Index, match.Index + match.Length, spans, entry, (double)good / spans.Count));
                }
            }
            var clusters = new List<List<Tuple<int, int, List<int[]>, Entry, double>>>();
            foreach (var c in candidates)
            {
                if (clusters.Count > 0 && c.Item1 < clusters[clusters.Count - 1].Max(x => x.Item2)) clusters[clusters.Count - 1].Add(c);
                else clusters.Add(new List<Tuple<int, int, List<int[]>, Entry, double>> { c });
            }
            foreach (var cl in clusters)
            {
                var sorted = cl.OrderByDescending(c => c.Item5).ThenByDescending(c => c.Item2 - c.Item1).ToList();
                var best = sorted[0];
                if (sorted.Skip(1).Any(c => c.Item5 == best.Item5 && !(best.Item1 <= c.Item1 && c.Item2 <= best.Item2))) continue;
                FixWords(text, best.Item3, best.Item4, edits, best.Item4.Group, stripped, shortLine);
            }
        }

        void DoLongPhrases(string text, string stripped, SortedDictionary<int, Edit> edits)
        {
            var spans = SpansOf(stripped);
            var present = new HashSet<string>(spans.Select(s => stripped.Substring(s[0], s[1] - s[0])));
            var sep = new Regex(@"\A(?:" + Separator + @")\z");
            foreach (var words in longKeys)
            {
                int n = words.Length, letters = words.Sum(w => w.Length);
                int allowed = letters / 12;
                if (allowed == 0 || words.Count(w => present.Contains(w)) < n - allowed) continue;
                for (int i = 0; i + n <= spans.Count; i++)
                {
                    var window = spans.GetRange(i, n);
                    bool ok = true;
                    for (int k = 0; k < n && ok; k++) ok = window[k][1] - window[k][0] == words[k].Length;
                    if (!ok) continue;
                    string key = string.Join(" ", words);
                    var separator = phrases[key].Text.Contains("/") ? separators[key] : sep;
                    for (int k = 0; k + 1 < n && ok; k++) ok = separator.IsMatch(stripped.Substring(window[k][1], window[k + 1][0] - window[k][1]));
                    if (!ok) continue;
                    int wrong = 0;
                    for (int k = 0; k < n; k++)
                        for (int c = 0; c < words[k].Length; c++)
                            if (stripped[window[k][0] + c] != words[k][c]) wrong++;
                    if (0 < wrong && wrong <= allowed) FixWords(text, window, phrases[key], edits, "long_phrase", stripped);
                }
            }
        }

        static string FirstLetter(string w)
        {
            if (w.Length == 0) return "";
            return char.ToLowerInvariant(w[0]) == 'đ' ? "đ" : StripMarks(w.Substring(0, 1));
        }

        void DoLetters(string text, string stripped, SortedDictionary<int, Edit> edits)
        {
            if (letterKeys.Count == 0) return;
            var spans = SpansOf(stripped);
            foreach (var lk in letterKeys)
            {
                var words = lk.Item1; var entry = lk.Item2;
                int n = words.Length; string mode = entry.LettersMode;
                for (int i = 0; i < spans.Count; i++)
                {
                    int a = spans[i][0], b = spans[i][1];
                    if (mode == "name" && n > 1 && stripped.Substring(a, b - a) == string.Concat(words) && !Py.IsAscii(text.Substring(a, b - a)) && !Overlaps(edits, a, b))
                    {
                        var cuts = new List<int> { a };
                        foreach (var w in words) cuts.Add(cuts[cuts.Count - 1] + w.Length);
                        var parts = Enumerable.Range(0, words.Length).Select(k => text.Substring(cuts[k], cuts[k + 1] - cuts[k])).ToList();
                        if (parts.All(p => char.IsUpper(p[0])))
                        {
                            bool up = WrittenInCapitals(parts);
                            edits[a] = new Edit
                            {
                                End = b,
                                New = string.Join(" ", parts.Select((p, k) => Form(p) != Form(entry.WordsL[k]) ? CasedLike(p, entry.WordsL[k], up) : p)),
                                Rule = "letters"
                            };
                        }
                        continue;
                    }
                    if (i + n > spans.Count) continue;
                    var window = spans.GetRange(i, n);
                    var separator = separators[string.Join(" ", words)];
                    bool ok = true;
                    for (int k = 0; k + 1 < n && ok; k++) ok = separator.IsMatch(stripped.Substring(window[k][1], window[k + 1][0] - window[k][1]));
                    if (!ok) continue;
                    var got = window.Select(s => stripped.Substring(s[0], s[1] - s[0])).ToList();
                    var wrong = Enumerable.Range(0, n).Where(k => got[k] != words[k]).ToList();
                    if (wrong.Count != 1) continue;
                    int wi = wrong[0];
                    int distance = EditDistance(got[wi], words[wi]);
                    if (distance != 1 && !(mode == "word" && distance == 2 && words[wi].Length >= 4)) continue;
                    var source = window.Select(s => text.Substring(s[0], s[1] - s[0])).ToList();
                    if (source.All(Py.IsAscii) || entry.Allow.Contains(Forms(source))) continue;
                    int ls = LineStart(stripped, window[0][0]);
                    var before = Words(stripped.Substring(ls, window[0][0] - ls));
                    if (mode == "name")
                    {
                        if (wi != 0 || "vb".IndexOf(got[0][0]) < 0 || NotMisread.Contains(got[0])) continue;
                        if (got[0] == "biet" && (Form(source[0]) != Form("biệt") || (before.Count > 0 && BeforeBiet.Contains(before[before.Count - 1])))) continue;
                        if (Enumerable.Range(1, n - 1).Any(k => Form(source[k]) != Form(entry.WordsL[k]))) continue;
                        if (!source.All(w => char.IsUpper(w[0])) || (before.Count > 0 && NameWords.Contains(before[before.Count - 1]))) continue;
                    }
                    else if (mode == "label")
                    {
                        if (!IsLabel(stripped, window)) continue;
                    }
                    else if (mode == "word")
                    {
                        if (FirstLetter(source[wi]) != FirstLetter(entry.WordsL[wi]) || entry.Not.Contains(got[wi])) continue;
                        if (Math.Abs(got[wi].Length - words[wi].Length) > 1 || got[wi].StartsWith(words[wi], StringComparison.Ordinal)) continue;
                        if (Enumerable.Range(0, n).Any(k => k != wi && Form(source[k]) != Form(entry.WordsL[k]))) continue;
                    }
                    else continue;
                    if (Overlaps(edits, window[0][0], window[n - 1][1])) continue;
                    bool upper = WrittenInCapitals(source);
                    edits[window[wi][0]] = new Edit { End = window[wi][1], New = CasedLike(source[wi], entry.WordsL[wi], upper), Rule = "letters" };
                    for (int k = 0; k < n; k++)
                        if (k != wi) EditWord(text, edits, window[k][0], window[k][1], entry.WordsL[k], new string[0], "letters", upper);
                }
            }
        }

        void DoMisreads(string text, string stripped, SortedDictionary<int, Edit> edits)
        {
            if (misreadKeys.Count == 0) return;
            var spans = SpansOf(stripped);
            foreach (var mk in misreadKeys)
            {
                var words = mk.Item1; var entry = mk.Item2;
                int n = words.Count;
                if (n != entry.WordsL.Count) continue;
                for (int i = 0; i + n <= spans.Count; i++)
                {
                    var window = spans.GetRange(i, n);
                    if (!Enumerable.Range(0, n).All(k => stripped.Substring(window[k][0], window[k][1] - window[k][0]) == words[k])) continue;
                    if (Enumerable.Range(0, n - 1).Any(k => !Py.IsSpace(stripped.Substring(window[k][1], window[k + 1][0] - window[k][1])))) continue;
                    var source = window.Select(s => text.Substring(s[0], s[1] - s[0])).ToList();
                    if (source.All(Py.IsAscii)) continue;
                    int ls = LineStart(stripped, window[0][0]);
                    var before = Words(stripped.Substring(ls, window[0][0] - ls));
                    if (entry.LettersMode == "name")
                    {
                        if (!source.All(w => char.IsUpper(w[0])) || (before.Count > 0 && NameWords.Contains(before[before.Count - 1]))) continue;
                    }
                    else if (entry.LettersMode != "label" || !IsLabel(stripped, window)) continue;
                    if (Overlaps(edits, window[0][0], window[n - 1][1])) continue;
                    bool upper = WrittenInCapitals(source);
                    for (int k = 0; k < n; k++)
                    {
                        string word = source[k], canonical = entry.WordsL[k];
                        if (Form(word) != Form(canonical))
                            edits[window[k][0]] = new Edit
                            {
                                End = window[k][1],
                                New = StripMarks(word) != StripMarks(canonical) ? CasedLike(word, canonical, upper) : MatchCase(word, canonical, upper),
                                Rule = "misread"
                            };
                    }
                }
            }
        }

        void DoFrames(string text, string stripped, SortedDictionary<int, Edit> edits)
        {
            foreach (var fr in frames)
            {
                var patterns = fr.Item1; var parts = fr.Item2; var entry = fr.Item3;
                var want = parts.Select(p => string.Join(" ", Words(StripMarks(p)))).ToList();
                var starts = Word.Matches(stripped).Cast<Match>().Select(m => m.Index).ToList();
                var right = patterns[0].Item2.Matches(stripped).Cast<Match>().Select(m => new[] { m.Index, m.Index + m.Length }).ToList();
                var candidates = new List<Tuple<int, Match, int>>();
                foreach (var p in patterns.Skip(1))
                {
                    int k = p.Item1.Value;
                    foreach (int start in starts)
                    {
                        var match = p.Item2.Match(stripped, start);
                        if (!match.Success) continue;
                        string got = string.Join(" ", Py.Split(match.Groups[k + 1].Value));
                        string joined = got.Replace(" ", ""), rightJoined = want[k].Replace(" ", "");
                        int distance = EditDistance(joined, rightJoined);
                        if (got == want[k] || distance > Math.Max(3, rightJoined.Length / 2)) continue;
                        var gw = Py.Split(got); var rw = Py.Split(want[k]);
                        if (joined != rightJoined)
                        {
                            if (k == parts.Count - 1 && ((gw.Length <= rw.Length && gw.SequenceEqual(rw.Take(gw.Length))) || joined.StartsWith(rightJoined, StringComparison.Ordinal))) continue;
                            if (k == 0 && ((gw.Length <= rw.Length && gw.SequenceEqual(rw.Skip(rw.Length - gw.Length))) || joined.EndsWith(rightJoined, StringComparison.Ordinal))) continue;
                        }
                        candidates.Add(Tuple.Create(distance, match, k));
                    }
                }
                var taken = new List<int[]>(right);
                foreach (var c in candidates.OrderBy(c => c.Item1))
                {
                    var match = c.Item2; int k = c.Item3;
                    int ms = match.Index, me = match.Index + match.Length;
                    if (taken.Any(t => ms < t[1] && t[0] < me)) continue;
                    taken.Add(new[] { ms, me });
                    if (Overlaps(edits, ms, me)) continue;
                    var spans = Enumerable.Range(1, parts.Count).Select(g => new[] { match.Groups[g].Index, match.Groups[g].Index + match.Groups[g].Length }).ToList();
                    var sourceWords = Words(text.Substring(ms, me - ms));
                    bool upper = WrittenInCapitals(sourceWords);
                    bool title = !upper && sourceWords.Count > 1 && sourceWords.All(w => w.Length > 0 && char.IsUpper(w[0]));
                    for (int index = 0; index < parts.Count; index++)
                    {
                        int a = spans[index][0], b = spans[index][1];
                        string source = text.Substring(a, b - a), canonical = parts[index];
                        if (index == k)
                        {
                            string nw;
                            if (upper) nw = canonical.ToUpperInvariant();
                            else if (title) nw = string.Join(" ", canonical.Split(' ').Select(w => w.Length > 0 ? char.ToUpperInvariant(w[0]) + w.Substring(1) : w));
                            else nw = (source.Length > 0 && char.IsUpper(source[0]) ? char.ToUpperInvariant(canonical[0]) : char.ToLowerInvariant(canonical[0])) + canonical.Substring(1);
                            edits[a] = new Edit { End = b, New = nw, Rule = "frame" };
                        }
                        else
                        {
                            var sm = Word.Matches(source).Cast<Match>().ToList(); var cw = Words(canonical);
                            for (int q = 0; q < Math.Min(sm.Count, cw.Count); q++)
                                EditWord(text, edits, a + sm[q].Index, a + sm[q].Index + sm[q].Length, cw[q].ToLowerInvariant(), new string[0], "frame", upper);
                        }
                    }
                }
            }
        }

        class Tok { public int A, B; public string S; }
        class PlanItem { public int Index; public string Canonical; public string[] Accepted; }

        void DoDates(string text, string stripped, SortedDictionary<int, Edit> edits)
        {
            if (!stripped.Contains("ngay") && !stripped.Contains("thang")) return;
            foreach (Match m in NgayBeforeNumericDate.Matches(stripped))
                EditWord(text, edits, m.Index, m.Index + m.Length, "ngày", new string[0], "date");
            var tokens = DateToken.Matches(stripped).Cast<Match>().Select(m => new Tok { A = m.Index, B = m.Index + m.Length, S = m.Value }).ToList();
            int i = 0;
            while (i < tokens.Count)
            {
                Tuple<int, List<PlanItem>> found = tokens[i].S == "ngay" || tokens[i].S == "thang" ? DateAt(tokens, i) : null;
                if (found == null) { i++; continue; }
                foreach (var p in found.Item2)
                    EditWord(text, edits, tokens[p.Index].A, tokens[p.Index].B, p.Canonical, p.Accepted, "date");
                i = found.Item1;
            }
        }

        static string TokWord(List<Tok> t, int k) { return k < t.Count ? t[k].S : ""; }

        static Tuple<int, List<PlanItem>, bool> Slot(List<Tok> tokens, int j, string kind)
        {
            var plan = new List<PlanItem>();
            Func<int, bool> blank = k => k < tokens.Count && !char.IsLetterOrDigit(tokens[k].S[0]);
            if (kind == "day" && (TokWord(tokens, j) == "mong" || TokWord(tokens, j) == "mung"))
            {
                plan.Add(new PlanItem { Index = j, Canonical = Spelling[TokWord(tokens, j)], Accepted = new string[0] });
                j++;
            }
            string w = TokWord(tokens, j);
            if (w.Length > 0 && w.All(char.IsDigit))
            {
                long value = ToInt(w);
                long lo = 1, hi = kind == "day" ? 31 : kind == "month" ? 12 : 2999;
                j++;
                if (blank(j)) return Tuple.Create(j + 1, plan, true);
                return lo <= value && value <= hi ? Tuple.Create(j, plan, true) : null;
            }
            if (blank(j)) return Tuple.Create(j + 1, plan, true);
            int run = 0;
            while (NumberWords.Contains(TokWord(tokens, j + run)) || (kind == "month" && MonthWords.ContainsKey(TokWord(tokens, j + run)))) run++;
            if (run == 0) return Tuple.Create(j, plan, false);
            for (int size = run; size > 0; size--)
            {
                var words = Enumerable.Range(0, size).Select(k => TokWord(tokens, j + k)).ToList();
                string following = TokWord(tokens, j + size);
                bool ok;
                int? value;
                if (kind == "month")
                {
                    value = size == 1 && MonthWords.ContainsKey(words[0]) ? MonthWords[words[0]] : ParseNumber(words);
                    ok = value != null && 1 <= value && value <= 12 && (following == "nam" || !NumberWords.Contains(following));
                }
                else if (kind == "day")
                {
                    value = ParseNumber(words);
                    ok = value != null && 1 <= value && value <= 31 && following == "thang";
                }
                else
                {
                    value = ParseNumber(words);
                    ok = value != null && 1000 <= value && value <= 2999 && !NumberWords.Contains(following);
                }
                if (ok)
                {
                    var spelled = MonthWords.ContainsKey(words[0])
                        ? new List<Tuple<string, string[]>> { Tuple.Create(Spelling[words[0]], new string[0]) }
                        : NumberSpelling(words);
                    for (int k = 0; k < spelled.Count; k++)
                        plan.Add(new PlanItem { Index = j + k, Canonical = spelled[k].Item1, Accepted = spelled[k].Item2 });
                    return Tuple.Create(j + size, plan, true);
                }
            }
            return null;
        }

        static Tuple<int, List<PlanItem>> DateAt(List<Tok> tokens, int i)
        {
            var plan = new List<PlanItem>();
            var filled = new List<bool>();
            int j = i;
            if (TokWord(tokens, j) == "ngay")
            {
                plan.Add(new PlanItem { Index = j, Canonical = "ngày", Accepted = new string[0] });
                var slot = Slot(tokens, j + 1, "day");
                if (slot == null || TokWord(tokens, slot.Item1) != "thang") return null;
                j = slot.Item1; plan.AddRange(slot.Item2); filled.Add(slot.Item3);
            }
            plan.Add(new PlanItem { Index = j, Canonical = "tháng", Accepted = new string[0] });
            var ms = Slot(tokens, j + 1, "month");
            if (ms == null) return null;
            j = ms.Item1; plan.AddRange(ms.Item2); filled.Add(ms.Item3);
            bool hasYear;
            if (TokWord(tokens, j) == "nam")
            {
                var ys = Slot(tokens, j + 1, "year");
                if (ys == null) return null;
                plan.Add(new PlanItem { Index = j, Canonical = "năm", Accepted = new string[0] });
                j = ys.Item1; plan.AddRange(ys.Item2); filled.Add(ys.Item3);
                hasYear = true;
            }
            else hasYear = false;
            bool startsWithDay = TokWord(tokens, i) == "ngay";
            if (!filled.All(x => x) && !(startsWithDay && hasYear)) return null;
            if (!startsWithDay && !(hasYear && filled.All(x => x))) return null;
            return Tuple.Create(j, plan);
        }
    }
}
