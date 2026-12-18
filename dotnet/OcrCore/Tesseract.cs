using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace OcrTiengViet
{
    public class OcrWord { public int Left, Right; public string Text; }

    public class OcrLine
    {
        public int Top, Bottom;
        public List<OcrWord> Words = new List<OcrWord>();
        public string Text { get { return string.Join(" ", Words.Select(w => w.Text).ToArray()); } }
    }

    /// <summary>Vị trí các dòng chữ trên trang (điểm ảnh của ảnh đã đưa vào Tesseract), theo thứ tự Tesseract đọc.</summary>
    public class PageLayout
    {
        public int Width, Height;
        public List<OcrLine> Lines = new List<OcrLine>();
    }

    public class OcrResult
    {
        public string Text;
        public double Confidence;    // trung bình độ tin cậy (0–100) của các từ có chữ cái; 0 nếu trang không có chữ
        public double LineHeight;    // chiều cao dòng trung vị (điểm ảnh)
        public PageLayout Layout;
    }

    /// <summary>Chỗ các lần đọc kỹ không khớp nhau: [Start, End) trong văn bản, và cách đọc khác.</summary>
    public class Doubt { public int Start, End; public string Other; }

    /// <summary>OCR bằng Tesseract 5 (gọi tesseract.exe) – bản C# của tesseract_engine.py.</summary>
    public static class TesseractEngine
    {
        public const string Lang = "vie";
        public const string AgriLang = "vie_agri";
        public const int LowresDpi = 200;
        /// <summary>Đọc kỹ khi độ tin cậy lần đọc đầu dưới mức này (đo ở bản Python, README mục «Bản quét thô»).</summary>
        public const double CarefulConfidence = 92.0;
        public static readonly Dictionary<string, string> LowresModels = new Dictionary<string, string> { { AgriLang, "vie_agri150" } };
        public static readonly Dictionary<string, string> LangLabels = new Dictionary<string, string>
        {
            { Lang, "bản gốc (tessdata_best)" }, { AgriLang, "Văn bản Agribank" }, { "vie_agri150", "Agribank, bản quét thô dưới 200 dpi" },
        };
        public static readonly Dictionary<int, string> PsmModes = new Dictionary<int, string> { { 3, "Tự động" }, { 4, "Một cột" }, { 6, "Một khối văn bản" }, { 11, "Chữ rải rác" } };

        /// <summary>Thư mục gốc của app (có models\tessdata_best, tools\tesseract).</summary>
        public static string BaseDir = AppDomain.CurrentDomain.BaseDirectory;
        public static string TessdataDir { get { return Path.Combine(Path.Combine(BaseDir, "models"), "tessdata_best"); } }

        public static string FindTesseract()
        {
            var cands = new List<string>
            {
                Environment.GetEnvironmentVariable("TESSERACT_EXE"),
                Path.Combine(Path.Combine(Path.Combine(BaseDir, "tools"), "tesseract"), "tesseract.exe"),
                Path.Combine(Path.Combine(Path.Combine(Environment.GetEnvironmentVariable("LOCALAPPDATA") ?? "", "Programs"), "Tesseract-OCR"), "tesseract.exe"),
                Path.Combine(Path.Combine(Environment.GetEnvironmentVariable("ProgramFiles") ?? @"C:\Program Files", "Tesseract-OCR"), "tesseract.exe"),
            };
            foreach (string dir in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(';'))
                if (dir.Trim().Length > 0) cands.Add(Path.Combine(dir.Trim(), "tesseract.exe"));
            foreach (string c in cands)
                if (!string.IsNullOrEmpty(c) && File.Exists(c)) return c;
            return null;
        }

        public static string ModelFor(string lang, double scanDpi)
        {
            string low;
            if (LowresModels.TryGetValue(lang, out low) && scanDpi > 0 && scanDpi < LowresDpi
                && File.Exists(Path.Combine(TessdataDir, low + ".traineddata")))
                return low;
            return lang;
        }

        public static string LangLabel(string lang) { string l; return LangLabels.TryGetValue(lang, out l) ? l : "đã fine-tune"; }

        public static List<string> ListLangs()
        {
            if (!Directory.Exists(TessdataDir)) return new List<string>();
            var names = Directory.GetFiles(TessdataDir, "*.traineddata").Select(Path.GetFileNameWithoutExtension)
                .Where(n => !n.StartsWith("kiemtra_")).OrderBy(n => n, StringComparer.Ordinal).ToList();
            var order = new List<string> { AgriLang, Lang };
            return names.OrderBy(n => order.Contains(n) ? order.IndexOf(n) : order.Count).ThenBy(n => n, StringComparer.Ordinal).ToList();
        }

        public static string DefaultLang() { return File.Exists(Path.Combine(TessdataDir, AgriLang + ".traineddata")) ? AgriLang : Lang; }

        /// <summary>Thời điểm sửa file .traineddata (giây kể từ 1970, như Python st_mtime); null nếu chưa có.</summary>
        public static double? LangUpdated(string lang)
        {
            string p = Path.Combine(TessdataDir, lang + ".traineddata");
            if (!File.Exists(p)) return null;
            return (File.GetLastWriteTimeUtc(p) - new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalSeconds;
        }

        public static bool Availability(out string note)
        {
            note = "";
            if (FindTesseract() == null) { note = "Bản này không kèm Tesseract (thiếu tools\\tesseract\\tesseract.exe)."; return false; }
            if (!File.Exists(Path.Combine(TessdataDir, Lang + ".traineddata")))
            {
                note = "Thiếu dữ liệu tiếng Việt models\\tessdata_best\\" + Lang + ".traineddata.";
                return false;
            }
            return true;
        }

        /// <summary>Thay models\tessdata_best\&lt;lang&gt;.traineddata bằng file mới sau khi chạy thử được với Tesseract;
        /// bản cũ giữ thành .bak.</summary>
        public static string ReplaceLang(string lang, byte[] data, double? sourceMtime)
        {
            if (data.Length < 1000000) throw new ArgumentException("File quá nhỏ, không phải dữ liệu huấn luyện Tesseract (.traineddata ~12 MB).");
            Directory.CreateDirectory(TessdataDir);
            string testName = "kiemtra_" + Guid.NewGuid().ToString("N").Substring(0, 8);
            string testPath = Path.Combine(TessdataDir, testName + ".traineddata");
            File.WriteAllBytes(testPath, data);
            try
            {
                var probe = new RgbImage(400, 60);
                using (var bmp = Imaging.ToBitmap(probe))
                {
                    using (var g = Graphics.FromImage(bmp))
                    {
                        g.Clear(Color.White);
                        g.DrawString("Agribank 2026", new Font("Arial", 18), Brushes.Black, 10, 15);
                    }
                    probe = Imaging.FromBitmap(bmp);
                }
                try { Recognize(probe, 7, null, false, testName); }
                catch (Exception ex)
                {
                    throw new ArgumentException("Tesseract không đọc được file này – không phải file .traineddata hợp lệ (hoặc file bị hỏng khi chép).", ex);
                }
                string dest = Path.Combine(TessdataDir, lang + ".traineddata");
                if (File.Exists(dest)) File.Copy(dest, dest + ".bak", true);
                for (int attempt = 0; ; attempt++)
                {
                    try
                    {
                        if (File.Exists(dest)) File.Delete(dest);
                        File.Move(testPath, dest);
                        break;
                    }
                    catch (IOException)
                    {
                        if (attempt == 4) throw new ArgumentException("File đang được dùng (có tác vụ OCR đang chạy). Đợi xong rồi thử lại.");
                        Thread.Sleep(1000);
                    }
                }
                if (sourceMtime.HasValue)
                    File.SetLastWriteTimeUtc(dest, new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(sourceMtime.Value));
                return dest;
            }
            finally { if (File.Exists(testPath)) File.Delete(testPath); }
        }

        // ------------------------------------------------------------------------------------------------
        // Nối dòng
        // ------------------------------------------------------------------------------------------------
        static readonly Regex ListStart = new Regex(
            @"^\s*(?:[-–•]|[+*]\s|\d{1,3}[.)]\s|[a-zđ][.)]\s|[IVXLC]+[.)]\s|Điều\s+\d+\b|[^\s:|]+(?:\s[^\s:|]+){0,4}:\s)",
            RegexOptions.IgnoreCase);
        static readonly Regex TableRow = new Regex(@"^\s*\d{1,3}\s+(\S)");
        static readonly Regex HyphenBreak = new Regex(@"[^\W\d_]-$");
        static readonly Regex BlockSplit = new Regex(@"\n[ \t]*\n");

        static bool StartsNewItem(string line)
        {
            if (ListStart.IsMatch(line)) return true;
            var m = TableRow.Match(line);
            return m.Success && Py.IsUpper(m.Groups[1].Value);
        }

        /// <summary>Nối các dòng bị ngắt do hết chiều ngang trang thành một đoạn (như tesseract_engine.reflow).</summary>
        public static string Reflow(string text)
        {
            var lengths = text.Split('\n').Select(l => l.Trim()).Where(l => l.Length > 0 && !l.StartsWith("|")).Select(l => l.Length).OrderBy(x => x).ToList();
            if (text.Trim().Length == 0) return "";
            int fullWidth = lengths.Count == 0 ? 0 : lengths.Count >= 5 ? lengths[(int)(lengths.Count * 0.9)] : lengths[lengths.Count - 1];
            double threshold = Math.Max(fullWidth * 0.75, 30);
            var outp = new List<string>();
            foreach (string block in BlockSplit.Split(text))
            {
                var lines = block.Split('\n').Select(l => l.Trim()).Where(l => l.Length > 0).ToList();
                if (lines.Count == 0) continue;
                string cur = lines[0], prev = lines[0];
                foreach (string line in lines.Skip(1))
                {
                    bool wrapped = prev.Length >= threshold && ".:;!?".IndexOf(prev[prev.Length - 1]) < 0
                                   && !prev.StartsWith("|") && !line.StartsWith("|");   // hàng bảng ("| … |") không nối
                    if (wrapped && !StartsNewItem(line))
                    {
                        if (HyphenBreak.IsMatch(cur) && Py.IsLower(line.Substring(0, 1)))
                            cur = cur.Substring(0, cur.Length - 1) + line;
                        else
                            cur += " " + line;
                    }
                    else
                    {
                        outp.Add(cur);
                        cur = line;
                    }
                    prev = line;
                }
                outp.Add(cur);
                outp.Add("");
            }
            return string.Join("\n", outp.ToArray()).Trim();
        }

        // ------------------------------------------------------------------------------------------------
        // Gọi tesseract.exe
        // ------------------------------------------------------------------------------------------------
        static byte[] ToPnm(RgbImage img)
        {
            byte[] head = Encoding.ASCII.GetBytes("P6\n" + img.Width + " " + img.Height + "\n255\n");
            var all = new byte[head.Length + img.Data.Length];
            Buffer.BlockCopy(head, 0, all, 0, head.Length);
            Buffer.BlockCopy(img.Data, 0, all, head.Length, img.Data.Length);
            return all;
        }

        /// <summary>tables: bảng kẻ khung (BangBieu.Detect, cùng toạ độ với ảnh): chữ trong bảng ghi thành bảng markdown.</summary>
        public static OcrResult Recognize(RgbImage img, int psm, int? dpi, bool joinLines, string lang, List<BangTable> tables = null)
        {
            var rows = RunTsv(ToPnm(img), psm, dpi, lang, -1);
            return Parse(rows, img.Width, img.Height, joinLines, tables, tables != null && tables.Count > 0 ? Imaging.ToGray(img) : null, dpi, lang);
        }

        public static OcrResult Recognize(GrayImage img, int psm, int? dpi, bool joinLines, string lang, List<BangTable> tables = null)
        {
            var rows = RunTsv(Imaging.ToPgm(img), psm, dpi, lang, -1);
            return Parse(rows, img.Width, img.Height, joinLines, tables, img, dpi, lang);
        }

        /// <summary>Các từ (vị trí, chữ, khoá dòng) Tesseract đọc được trên ảnh; từ có độ tin cậy dưới minConf bị bỏ.</summary>
        public static List<TsvWord> ReadWords(GrayImage img, int psm, int? dpi, string lang, double minConf = -1)
        {
            return TsvWords(RunTsv(Imaging.ToPgm(img), psm, dpi, lang, minConf));
        }

        /// <summary>Các từ của bảng TSV theo thứ tự Tesseract đọc.</summary>
        static List<TsvWord> TsvWords(List<string[]> rows)
        {
            return rows.Where(c => c[0] == "5" && c[11].Trim().Length > 0).Select(c =>
            {
                int l = int.Parse(c[6], CultureInfo.InvariantCulture), t = int.Parse(c[7], CultureInfo.InvariantCulture);
                return new TsvWord
                {
                    Left = l, Top = t, Right = l + int.Parse(c[8], CultureInfo.InvariantCulture), Bottom = t + int.Parse(c[9], CultureInfo.InvariantCulture),
                    Text = c[11].Trim(), Key = c[1] + "|" + c[2] + "|" + c[3] + "|" + c[4],
                };
            }).ToList();
        }

        /// <summary>Chạy tesseract.exe một lần, trả các dòng TSV (từ có độ tin cậy dưới minConf bị bỏ).</summary>
        static List<string[]> RunTsv(byte[] input, int psm, int? dpi, string lang, double minConf)
        {
            string exe = FindTesseract(), why;
            if (!Availability(out why) || exe == null) throw new InvalidOperationException(why);
            if (!File.Exists(Path.Combine(TessdataDir, lang + ".traineddata")))
                throw new InvalidOperationException("Không có model " + lang + ".traineddata trong " + TessdataDir);
            // Không truyền đường dẫn nào (tesseract.exe không nhận đường dẫn có dấu): ảnh qua stdin, thư mục dữ liệu
            // ghi tương đối so với thư mục làm việc.
            var args = new StringBuilder("stdin stdout --tessdata-dir tessdata_best -l " + lang + " --oem 1 --psm " + psm + " -c tessedit_create_tsv=1");
            if (dpi.HasValue && dpi.Value > 0) args.Append(" --dpi ").Append(dpi.Value);
            var psi = new ProcessStartInfo(exe, args.ToString())
            {
                UseShellExecute = false, RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true,
                CreateNoWindow = true, WorkingDirectory = Path.GetDirectoryName(TessdataDir),
            };
            using (var p = Process.Start(psi))
            {
                var stdout = new MemoryStream();
                var stderr = new MemoryStream();
                var tOut = new Thread(() => p.StandardOutput.BaseStream.CopyTo(stdout)) { IsBackground = true };
                var tErr = new Thread(() => p.StandardError.BaseStream.CopyTo(stderr)) { IsBackground = true };
                tOut.Start(); tErr.Start();
                try
                {
                    p.StandardInput.BaseStream.Write(input, 0, input.Length);
                    p.StandardInput.Close();
                }
                catch (IOException) { }
                if (!p.WaitForExit(600000)) { try { p.Kill(); } catch { } throw new TimeoutException("Tesseract quá thời gian (10 phút)."); }
                tOut.Join(); tErr.Join();
                if (p.ExitCode != 0)
                {
                    string err = Encoding.UTF8.GetString(stderr.ToArray()).Trim();
                    throw new InvalidOperationException("Tesseract lỗi (mã " + p.ExitCode + "): " + Py.Last(err, 400));
                }
                string raw = Encoding.UTF8.GetString(stdout.ToArray()).Replace("\r\n", "\n").Replace("\r", "\n");
                var rows = raw.Split('\n').Skip(1).Select(l => l.Split('\t')).Where(c => c.Length >= 12).ToList();
                if (minConf >= 0) rows = rows.Where(c => c[0] != "5" || double.Parse(c[10], CultureInfo.InvariantCulture) >= minConf).ToList();
                return rows;
            }
        }

        static readonly Regex HasLetter = new Regex(@"[^\W\d_]");

        static OcrResult Parse(List<string[]> rows, int width, int height, bool joinLines, List<BangTable> tables, GrayImage image, int? dpi, string lang)
        {
            // Bảng kẻ khung: từ thuộc bảng không ghi ra; bảng (các dòng markdown) ghi thành một đoạn riêng ở chỗ từ đầu tiên
            Dictionary<int, int> owner = null;
            List<List<string>> tablesMd = null;
            if (tables != null && tables.Count > 0)
                owner = BangBieu.PageTextParts(tables, TsvWords(rows), image,
                    strip => TsvWords(RunTsv(Imaging.ToPgm(strip), 6, dpi, lang, 30)), out tablesMd);
            // Văn bản: từ cách nhau một dấu cách, hết dòng xuống dòng, hết đoạn thêm dòng trống (giống đầu ra chữ)
            var sb = new StringBuilder();
            string prevKey = null, prevPar = null;
            int wi = -1;
            var done = new HashSet<int>();
            foreach (var c in rows)
            {
                if (c[0] != "5" || c[11].Trim().Length == 0) continue;
                wi++;
                int ti;
                if (owner != null && owner.TryGetValue(wi, out ti))
                {
                    if (done.Add(ti))
                    {
                        if (sb.Length > 0) sb.Append("\n\n");
                        sb.Append(string.Join("\n", tablesMd[ti].ToArray()));
                        prevKey = prevPar = "bang";
                    }
                    continue;
                }
                string par = c[1] + "|" + c[2] + "|" + c[3], key = par + "|" + c[4];
                if (prevKey != null) sb.Append(key == prevKey ? " " : par == prevPar ? "\n" : "\n\n");
                sb.Append(c[11].Trim());
                prevKey = key; prevPar = par;
            }
            string text = sb.ToString().Trim();
            var confs = rows.Where(c => c[0] == "5" && HasLetter.IsMatch(c[11])).Select(c => double.Parse(c[10], CultureInfo.InvariantCulture)).ToList();
            var heights = rows.Where(c => c[0] == "4").Select(c => int.Parse(c[9], CultureInfo.InvariantCulture)).OrderBy(x => x).ToList();
            var layout = new PageLayout { Width = width, Height = height };
            var byKey = new Dictionary<string, OcrLine>();
            var order = new List<string>();
            foreach (var c in rows)
            {
                string key = c[1] + "|" + c[2] + "|" + c[3] + "|" + c[4];
                OcrLine line;
                if (c[0] == "4")
                {
                    if (!byKey.TryGetValue(key, out line)) { byKey[key] = line = new OcrLine { Top = -1 }; order.Add(key); }
                    line.Top = int.Parse(c[7], CultureInfo.InvariantCulture);
                    line.Bottom = line.Top + int.Parse(c[9], CultureInfo.InvariantCulture);
                }
                else if (c[0] == "5" && c[11].Trim().Length > 0)
                {
                    if (!byKey.TryGetValue(key, out line)) { byKey[key] = line = new OcrLine { Top = -1 }; order.Add(key); }
                    int left = int.Parse(c[6], CultureInfo.InvariantCulture), w = int.Parse(c[8], CultureInfo.InvariantCulture);
                    line.Words.Add(new OcrWord { Left = left, Right = left + w, Text = c[11].Trim() });
                }
            }
            layout.Lines = order.Select(k => byKey[k]).Where(l => l.Words.Count > 0 && l.Top >= 0).ToList();
            return new OcrResult
            {
                Text = joinLines ? Reflow(text) : text,
                Confidence = confs.Count > 0 ? confs.Average() : 0.0,
                LineHeight = heights.Count > 0 ? heights[heights.Count / 2] : 0.0,
                Layout = layout,
            };
        }

        // ------------------------------------------------------------------------------------------------
        // Đọc kỹ: đọc nhiều lần rồi bỏ phiếu từng từ
        // ------------------------------------------------------------------------------------------------
        public static bool NeedsCareful(OcrResult r) { return r.Confidence > 0 && r.Confidence < CarefulConfidence; }

        static readonly Regex WordRe = new Regex(@"\w+");

        static IEnumerable<KeyValuePair<int, string>> Aligned(List<string> words, List<string> other)
        {
            foreach (var op in new SequenceMatcher(words, other).GetOpcodes())
                if (op.Tag == "equal" || (op.Tag == "replace" && op.I2 - op.I1 == op.J2 - op.J1))
                    for (int k = 0; k < op.I2 - op.I1; k++)
                        yield return new KeyValuePair<int, string>(op.I1 + k, other[op.J1 + k]);
        }

        /// <summary>Sửa text theo đa số (một từ bị thay khi ít nhất hai bản khác cùng đọc một chữ khác và không bản nào
        /// đọc giống text nhiều hơn) và trả về chỗ còn bất đồng.</summary>
        public static string Vote(string text, List<string> others, out List<Doubt> doubts)
        {
            var otherWords = others.Select(o => WordRe.Matches(o).Cast<Match>().Select(m => m.Value).ToList()).ToList();
            var spans = WordRe.Matches(text).Cast<Match>().ToList();
            var words = spans.Select(m => m.Value).ToList();
            var votes = words.Select(_ => new Counter()).ToList();
            foreach (var o in otherWords)
                foreach (var kv in Aligned(words, o)) votes[kv.Key].Add(kv.Value);
            var sb = new StringBuilder();
            int cur = 0;
            for (int i = 0; i < spans.Count; i++)
            {
                if (votes[i].Empty) continue;
                int n;
                string best = votes[i].MostCommon(out n);
                if (best != words[i] && n >= 2 && n > votes[i][words[i]])
                {
                    sb.Append(text, cur, spans[i].Index - cur).Append(best);
                    cur = spans[i].Index + spans[i].Length;
                }
            }
            sb.Append(text.Substring(cur));
            text = sb.ToString();

            spans = WordRe.Matches(text).Cast<Match>().ToList();
            words = spans.Select(m => m.Value).ToList();
            var differs = words.Select(_ => new Counter()).ToList();
            foreach (var o in otherWords)
                foreach (var kv in Aligned(words, o))
                    if (kv.Value != words[kv.Key]) differs[kv.Key].Add(kv.Value);
            doubts = new List<Doubt>();
            for (int i = 0; i < spans.Count; i++)
            {
                if (differs[i].Empty || words[i].Length <= 1 || !Py.IsAlpha(words[i])) continue;  // số, ký hiệu: hay lệch
                int n;
                doubts.Add(new Doubt { Start = spans[i].Index, End = spans[i].Index + spans[i].Length, Other = differs[i].MostCommon(out n) });
            }
            return text;
        }

        /// <summary>Đọc trang bốn lần (bản xoá kẻ dọc + làm mờ nhẹ + phóng 1,5 + làm mờ rồi phóng 2) rồi bỏ phiếu.
        /// Trả về văn bản; doubts = chỗ không khớp; layout = vị trí chữ của lần đọc chính.</summary>
        public static string OcrCareful(GrayImage gray, int psm, int? dpi, bool joinLines, string lang, double lineHeight,
                                        out List<Doubt> doubts, out PageLayout layout, List<BangTable> tables = null)
        {
            // bảng kẻ khung: mọi lần đọc dựng cùng một khung bảng, toạ độ theo tỉ lệ phóng
            Func<double, List<BangTable>> sc = fct => tables == null ? null : tables.Select(t => t.Scaled(fct)).ToList();
            double lineDpi = dpi.HasValue ? dpi.Value : (lineHeight > 0 ? lineHeight * 5 : 150);
            Func<double, int?> scale = f => dpi.HasValue ? (int?)(int)Math.Round(dpi.Value * f) : null;
            Func<GrayImage, double, GrayImage> scaled = (g, f) => Imaging.ResizeBicubic(g, (int)Math.Round(g.Width * f), (int)Math.Round(g.Height * f));
            var runs = new List<Func<OcrResult>>
            {
                () => Recognize(Imaging.RemoveVerticalLines(gray, (int)lineDpi), psm, dpi, joinLines, lang, tables),
                () => Recognize(Imaging.GaussianBlur(gray, 0.7f), psm, dpi, joinLines, lang, tables),
                () => Recognize(scaled(gray, 1.5), psm, scale(1.5), joinLines, lang, sc(1.5)),
                () => Recognize(scaled(Imaging.GaussianBlur(gray, 1f), 2), psm, scale(2), joinLines, lang, sc(2)),
            };
            var tasks = runs.Select(f => Task.Factory.StartNew(f, TaskCreationOptions.LongRunning)).ToArray();
            Task.WaitAll(tasks);
            var texts = tasks.Select(t => Py.Nfc(t.Result.Text)).ToList();
            layout = tasks[0].Result.Layout;
            return Vote(texts[0], texts.Skip(1).ToList(), out doubts);
        }
    }
}
