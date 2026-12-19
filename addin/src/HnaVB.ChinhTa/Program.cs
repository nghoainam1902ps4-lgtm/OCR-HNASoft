using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;
using OcrTiengViet;

namespace HnaVB.ChinhTa
{
    /// <summary>Tiến trình chính tả của add-in Word: nhận lệnh JSON từng dòng ở stdin, trả JSON từng dòng ở stdout.
    /// Lệnh: scan {requestId, snapshotId, mode, text}, cancel {requestId}, reload_dictionaries {revision}, shutdown.
    /// Trả về: hello, loading, ready, progress, result {mistakes}, cancelled, dictionaries_loaded, error, goodbye.
    /// Bộ sửa là SpellCorrector của OcrCore (mô hình ProtonX chạy ONNX + từ điển), không cần Python.</summary>
    static class Program
    {
        /// <summary>Số dòng văn bản mỗi lượt gửi vào mô hình: đủ nhỏ để báo tiến độ và hủy được giữa chừng.</summary>
        const int LinesPerBatch = 12;

        static readonly JavaScriptSerializer Json = new JavaScriptSerializer { MaxJsonLength = 64 * 1024 * 1024 };
        static readonly object WriteLock = new object();
        static readonly object QueueLock = new object();
        static readonly Queue<Dictionary<string, object>> Queue = new Queue<Dictionary<string, object>>();
        static readonly HashSet<string> Cancelled = new HashSet<string>();
        static StreamWriter stdout;

        static int Main(string[] args)
        {
            stdout = new StreamWriter(Console.OpenStandardOutput(), new UTF8Encoding(false)) { AutoFlush = true };
            Console.SetOut(TextWriter.Null);                        // chỉ giao thức được ghi ra stdout
            NativeLibs.Ensure();                                     // DLL gốc trong Thu_vien, chung với app OCR
            try { SetupDictionary(args.Length > 0 ? args[0] : null); }
            catch (Exception ex) { Send("error", "fatal", true, "message", "Không chuẩn bị được từ điển: " + ex.Message); return 1; }

            Send("hello", "version", "1.0", "pid", Process.GetCurrentProcess().Id);
            Send("loading", "stage", "loading_model", "message", "Đang nạp mô hình chính tả và từ điển...");
            try
            {
                string note;
                if (!SpellCorrector.Availability(out note)) throw new InvalidOperationException(note);
                List<Fix> warm;
                SpellCorrector.CorrectText("Kiểm tra chính tả.", out warm);          // nạp mô hình ngay, lượt quét đầu khỏi chờ
            }
            catch (Exception ex) { Send("error", "fatal", true, "message", "Lỗi khởi tạo bộ chính tả: " + ex.Message); return 1; }
            Send("ready", "version", "1.0", "dictionaryRevision", 1, "revision", 1);

            new Thread(ReadLoop) { IsBackground = true, Name = "stdin" }.Start();
            while (true)
            {
                Dictionary<string, object> msg;
                lock (QueueLock)
                {
                    while (Queue.Count == 0) Monitor.Wait(QueueLock);
                    msg = Queue.Dequeue();
                }
                string cmd = Str(msg, "cmd");
                if (cmd == "shutdown") break;
                if (cmd == "cancel") Send("cancelled", "requestId", Str(msg, "requestId"));
                else if (cmd == "reload_dictionaries")
                {
                    object rev = msg.ContainsKey("revision") ? msg["revision"] : 0;
                    Send("dictionaries_loaded", "revision", rev, "dictionaryRevision", rev);
                }
                else if (cmd == "scan") Scan(msg);
            }
            Send("goodbye");
            SpellCorrector.Shutdown();
            return 0;
        }

        static void SetupDictionary(string userDir)
        {
            if (string.IsNullOrEmpty(userDir)) return;
            VnDictionary.PrepareUserDir(userDir);
            Environment.SetEnvironmentVariable("TU_DIEN_DIR", userDir);
        }

        static void ReadLoop()
        {
            try
            {
                using (var input = new StreamReader(Console.OpenStandardInput(), new UTF8Encoding(false)))
                {
                    string line;
                    while ((line = input.ReadLine()) != null)
                    {
                        line = line.Trim().TrimStart('\uFEFF');
                        if (line.Length == 0) continue;
                        Dictionary<string, object> msg;
                        try { msg = Json.Deserialize<Dictionary<string, object>>(line); }
                        catch (Exception ex) { Console.Error.WriteLine("JSON: " + ex.Message); continue; }
                        if (Str(msg, "cmd") == "cancel") lock (Cancelled) Cancelled.Add(Str(msg, "requestId"));
                        Enqueue(msg);
                    }
                }
            }
            catch (Exception ex) { Console.Error.WriteLine("stdin: " + ex.Message); }
            Enqueue(new Dictionary<string, object> { { "cmd", "shutdown" } });       // Word đóng: thoát theo
        }

        static void Enqueue(Dictionary<string, object> msg) { lock (QueueLock) { Queue.Enqueue(msg); Monitor.Pulse(QueueLock); } }

        static bool IsCancelled(string id) { lock (Cancelled) return Cancelled.Contains(id); }

        static void Scan(Dictionary<string, object> msg)
        {
            string id = Str(msg, "requestId");
            bool full = Str(msg, "mode") == "ultra";                  // «Toàn diện»: kể cả chỗ nghi ngờ; «Cân bằng»: chỗ chắc chắn
            try
            {
                string text = Normalize(Str(msg, "text"));
                var mistakes = new List<Dictionary<string, object>>();
                var lines = text.Split('\n');
                int total = (lines.Length + LinesPerBatch - 1) / LinesPerBatch, offset = 0;
                for (int b = 0; b < total; b++)
                {
                    if (IsCancelled(id)) { Send("cancelled", "requestId", id); return; }
                    string part = string.Join("\n", lines.Skip(b * LinesPerBatch).Take(LinesPerBatch).ToArray());
                    foreach (var f in FindMistakes(part))
                    {
                        bool sure = f.Applied || NotAWord(f) || MakesCompound(part, f);
                        if (!sure && !full) continue;
                        int s = offset + f.Start, e = s + f.Wrong.Length;
                        mistakes.Add(new Dictionary<string, object>
                        {
                            { "wrong", f.Wrong }, { "right", f.Right ?? "" }, { "pre", "" }, { "post", "" },
                            { "category", sure ? "spelling" : "uncertain" }, { "severity", sure ? "error" : "warning" },
                            { "description", sure ? "" : "Chỗ nghi ngờ, cần xem lại" }, { "source", "HNA Văn bản" },
                            { "start", s }, { "end", e },
                        });
                    }
                    offset += part.Length + 1;
                    Send("progress", "requestId", id, "current", b + 1, "total", total);
                }
                if (IsCancelled(id)) { Send("cancelled", "requestId", id); return; }
                // ngữ cảnh không lấn sang lỗi bên cạnh: sửa lỗi này xong vẫn tìm được lỗi kia
                for (int i = 0; i < mistakes.Count; i++)
                {
                    int from = i > 0 ? (int)mistakes[i - 1]["end"] : 0, to = i + 1 < mistakes.Count ? (int)mistakes[i + 1]["start"] : text.Length;
                    mistakes[i]["pre"] = Before(text, (int)mistakes[i]["start"], from);
                    mistakes[i]["post"] = After(text, (int)mistakes[i]["end"], to);
                }
                object rev = msg.ContainsKey("dictionaryRevision") ? msg["dictionaryRevision"] : 0;
                Send("result", "requestId", id, "snapshotId", Str(msg, "snapshotId"), "mode", full ? "ultra" : "hybrid",
                    "dictionaryRevision", rev, "revision", rev, "mistakes", mistakes);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex.ToString());
                Send("error", "requestId", id, "message", "Lỗi kiểm tra chính tả: " + ex.Message);
            }
            finally { lock (Cancelled) Cancelled.Remove(id); }
        }

        /// <summary>SpellCorrector viết cho văn bản OCR nên để nhiều chỗ ở mức nghi ngờ. Văn bản gõ tay: chữ thường không có
        /// trong từ điển («tổ chứt») mà từ thay có trong từ điển thì là lỗi chắc chắn.</summary>
        static bool NotAWord(Fix f)
        {
            if (string.IsNullOrEmpty(f.Right) || f.Wrong.Length < 2 || !f.Wrong.All(char.IsLower)) return false;
            var dict = VnDictionary.Shared;
            return dict.HasMain && !dict.IsValid(f.Wrong) && dict.IsValid(f.Right);
        }

        /// <summary>Ghép với từ liền trước / sau: từ thay thành từ ghép có trong từ điển («tổ chức»), từ đang viết thì không
        /// («tổ chứt») – lỗi chắc chắn. Chỉ xét chữ thường, tránh tên riêng.</summary>
        static bool MakesCompound(string line, Fix f)
        {
            if (string.IsNullOrEmpty(f.Right) || !f.Wrong.All(char.IsLower) || !f.Right.All(char.IsLower)) return false;
            var dict = VnDictionary.Shared;
            string pre = Before(line, f.Start, 0).Split(' ').Last(), post = After(line, f.Start + f.Wrong.Length, line.Length).Split(' ')[0];
            if (pre.Length > 0 && dict.IsCompound(pre, f.Wrong) || post.Length > 0 && dict.IsCompound(f.Wrong, post)) return false;
            return pre.Length > 0 && dict.IsCompound(pre, f.Right) || post.Length > 0 && dict.IsCompound(f.Right, post);
        }

        /// <summary>Các chỗ sửa với vị trí trong văn bản GỐC (SpellCorrector trả vị trí trong văn bản đã sửa).</summary>
        static List<Fix> FindMistakes(string text)
        {
            List<Fix> fixes;
            SpellCorrector.CorrectText(text, out fixes);
            int shift = 0;
            var o = new List<Fix>();
            foreach (var f in fixes)
            {
                int s = f.Start - shift;
                o.Add(new Fix(s, s + f.Wrong.Length, f.Wrong, f.Right, f.Category, f.Applied));
                if (f.Applied) shift += f.Right.Length - f.Wrong.Length;
            }
            return o;
        }

        /// <summary>Văn bản Word: mọi dấu ngắt (đoạn, dòng, trang, ô bảng) thành xuống dòng, ký tự điều khiển khác thành
        /// khoảng trắng. Không đổi độ dài để vị trí vẫn đúng.</summary>
        static string Normalize(string s)
        {
            var c = s.ToCharArray();
            for (int i = 0; i < c.Length; i++)
            {
                if (c[i] == '\r' || c[i] == '\a' || c[i] == '\v' || c[i] == '\f') c[i] = '\n';
                else if (c[i] < ' ' && c[i] != '\n') c[i] = ' ';
            }
            return new string(c);
        }

        // Ngữ cảnh: tối đa 3 từ liền trước / sau, dừng ở dấu câu – add-in so nguyên cụm này với chữ trong Word, nên không
        // được chứa dấu câu hay ký hiệu («22/12/2026»).
        static readonly Regex PreRe = new Regex(@"(?:[\p{L}\p{N}]+ ){0,2}[\p{L}\p{N}]+(?=[^\p{L}\p{N}\n]*$)");
        static readonly Regex PostRe = new Regex(@"^[^\p{L}\p{N}\n]*([\p{L}\p{N}]+(?: [\p{L}\p{N}]+){0,2})");

        static string Before(string t, int s, int from)
        {
            int a = Math.Max(from, s - 45);
            string part = t.Substring(a, s - a);
            if (a > from && part.IndexOf(' ') > 0) part = part.Substring(part.IndexOf(' '));            // từ đầu có thể bị cắt dở
            return PreRe.Match(part.Substring(part.LastIndexOf('\n') + 1)).Value;
        }

        static string After(string t, int e, int to)
        {
            string part = t.Substring(e, Math.Min(45, to - e));
            if (e + 45 < to && part.LastIndexOf(' ') > 0) part = part.Substring(0, part.LastIndexOf(' '));
            return PostRe.Match(part).Groups[1].Value;
        }

        static string Str(Dictionary<string, object> m, string key) { object v; return m.TryGetValue(key, out v) && v != null ? v.ToString() : ""; }

        static void Send(string type, params object[] kv)
        {
            var d = new Dictionary<string, object> { { "type", type } };
            for (int i = 0; i + 1 < kv.Length; i += 2) d[(string)kv[i]] = kv[i + 1];
            lock (WriteLock)
            {
                try { stdout.WriteLine(Json.Serialize(d)); }
                catch (IOException) { Environment.Exit(0); }          // Word đã đóng đường ống
            }
        }
    }
}
