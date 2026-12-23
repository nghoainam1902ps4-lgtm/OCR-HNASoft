using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace OcrTiengViet.App
{
    class HttpError : Exception
    {
        public readonly int Code;
        public HttpError(int code, string detail) : base(detail) { Code = code; }
    }

    class Request
    {
        public string Method, Path, Query;
        public Dictionary<string, string> Headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public byte[] Body = new byte[0];

        public string QueryValue(string key)
        {
            foreach (string kv in (Query ?? "").Split('&'))
            {
                int i = kv.IndexOf('=');
                if (i > 0 && Uri.UnescapeDataString(kv.Substring(0, i)) == key) return Uri.UnescapeDataString(kv.Substring(i + 1).Replace('+', ' '));
            }
            return null;
        }
    }

    class FormPart { public string Name, FileName; public byte[] Data; public string Text { get { return Encoding.UTF8.GetString(Data); } } }

    /// <summary>Máy chủ HTTP nhỏ (TcpListener, chỉ nghe 127.0.0.1 – không cần quyền quản trị) phục vụ đúng giao diện
    /// static\index.html và các API của bản Python.</summary>
    class Server
    {
        readonly int port;
        readonly string staticDir, uploadDir, outputDir;
        readonly ConcurrentDictionary<string, OcrJob> jobs = new ConcurrentDictionary<string, OcrJob>();
        readonly BlockingCollection<OcrJob> queue = new BlockingCollection<OcrJob>();
        const string EngineName = "Tesseract 5 – tessdata_best (tiếng Việt)";
        const string NoVintern = "Bản .NET chỉ có Tesseract (không có Vintern) – cần Vintern thì dùng bản Python.";

        public Server(int port, string baseDir)
        {
            this.port = port;
            staticDir = Path.Combine(baseDir, "static");
            uploadDir = Path.Combine(baseDir, "uploads");
            outputDir = Path.Combine(baseDir, "outputs");
            try { if (Directory.Exists(uploadDir)) Directory.Delete(uploadDir, true); } catch { }   // dọn file tạm lần trước
            Directory.CreateDirectory(uploadDir);
            Directory.CreateDirectory(outputDir);
        }

        /// <summary>Thoát app: xoá bản sao file tải lên và ảnh xem trước (uploads). File Word trong outputs thì giữ.</summary>
        public void Cleanup()
        {
            try
            {
                foreach (string f in Directory.GetFiles(uploadDir, "*", SearchOption.AllDirectories)) try { File.Delete(f); } catch { }
                Directory.Delete(uploadDir, true);
            }
            catch { }
        }

        /// <summary>Tác vụ đã chạy xong / đã huỷ: xoá bản sao file tải lên (src_N.*) – không bước nào đọc lại. Ảnh xem trước còn
        /// dùng cho trang kết quả nên giữ tới khi thoát app.</summary>
        static void DropSources(OcrJob job)
        {
            try
            {
                foreach (string f in Directory.GetFiles(job.Dir, "src_*")) try { File.Delete(f); } catch { }
            }
            catch { }
        }

        public void Run()
        {
            new Thread(Worker) { IsBackground = true, Name = "ocr-worker" }.Start();
            var listener = new TcpListener(IPAddress.Loopback, port);
            listener.Start();
            while (true)
            {
                var client = listener.AcceptTcpClient();
                ThreadPool.QueueUserWorkItem(_ => Handle(client));
            }
        }

        void Worker()
        {
            foreach (var job in queue.GetConsumingEnumerable())
            {
                OcrPipeline.Run(job, OutputPath(job));
                DropSources(job);
                Console.WriteLine("  Xong tac vu " + job.Id + " (" + job.Status + ")");
            }
        }

        // ------------------------------------------------------------------------------------------------
        // HTTP
        // ------------------------------------------------------------------------------------------------
        /// <summary>Đọc dòng yêu cầu và các tiêu đề (chưa đọc phần thân).</summary>
        static Request ReadHead(Stream s)
        {
            var head = new MemoryStream();
            int last4 = 0;
            while (last4 != 0x0D0A0D0A)
            {
                int b = s.ReadByte();
                if (b < 0) return null;
                head.WriteByte((byte)b);
                last4 = (last4 << 8) | b;
                if (head.Length > 65536) throw new HttpError(431, "Tiêu đề yêu cầu quá dài");
            }
            var lines = Encoding.UTF8.GetString(head.ToArray()).Split(new[] { "\r\n" }, StringSplitOptions.None);
            var first = lines[0].Split(' ');
            if (first.Length < 2) return null;
            var req = new Request { Method = first[0].ToUpperInvariant() };
            string target = first[1];
            int q = target.IndexOf('?');
            req.Path = Uri.UnescapeDataString(q >= 0 ? target.Substring(0, q) : target);
            req.Query = q >= 0 ? target.Substring(q + 1) : "";
            foreach (string l in lines.Skip(1))
            {
                int c = l.IndexOf(':');
                if (c > 0) req.Headers[l.Substring(0, c).Trim()] = l.Substring(c + 1).Trim();
            }
            return req;
        }

        /// <summary>Đọc phần thân theo Content-Length. keep = false: đọc bỏ (yêu cầu bị từ chối), để trình khách vẫn nhận được trả lời.</summary>
        static void ReadBody(Stream s, Request req, bool keep)
        {
            string len;
            if (!req.Headers.TryGetValue("Content-Length", out len)) return;
            long n = long.Parse(len, CultureInfo.InvariantCulture);
            var body = new byte[keep ? n : Math.Min(n, 1 << 16)];
            long read = 0;
            while (read < n)
            {
                int r = keep ? s.Read(body, (int)read, (int)Math.Min(n - read, 1 << 20)) : s.Read(body, 0, (int)Math.Min(n - read, body.Length));
                if (r <= 0) break;
                read += r;
            }
            if (keep) req.Body = body;
        }

        const string NotLocal = "Chỉ nhận yêu cầu từ chính trang của app trên máy này.";

        /// <summary>Yêu cầu không đến từ trang của app (bản Python cùng quy tắc). Máy chủ chỉ nghe 127.0.0.1, nhưng trang web lạ đang
        /// mở trong trình duyệt vẫn gửi được biểu mẫu tới đây (không qua bước hỏi trước CORS), hoặc trỏ tên miền của nó về
        /// 127.0.0.1 (DNS rebinding) để gửi cả JSON. Lạ khi: Host không phải 127.0.0.1:cổng / localhost:cổng; có Origin mà không
        /// phải http:// + một trong hai địa chỉ đó; hoặc trình duyệt báo Sec-Fetch-Site: cross-site. Trang web không tự đặt được
        /// ba tiêu đề này. Không có Origin lẫn Sec-Fetch-Site (curl, kiểm thử đóng gói) thì vẫn nhận.</summary>
        bool Foreign(Request req)
        {
            string[] hosts = { "127.0.0.1:" + port, "localhost:" + port };
            string host, origin, site;
            if (!req.Headers.TryGetValue("Host", out host) || !hosts.Contains(host.ToLowerInvariant())) return true;
            if (req.Headers.TryGetValue("Origin", out origin) && !hosts.Any(h => origin == "http://" + h)) return true;
            return req.Headers.TryGetValue("Sec-Fetch-Site", out site) && site.ToLowerInvariant() == "cross-site";
        }

        static void Send(Stream s, int code, string contentType, byte[] body, string extraHeaders = "")
        {
            string reason = code == 200 ? "OK" : code == 404 ? "Not Found" : code == 400 ? "Bad Request" : code == 403 ? "Forbidden" : code == 500 ? "Internal Server Error" : "Error";
            var head = "HTTP/1.1 " + code + " " + reason + "\r\nContent-Type: " + contentType + "\r\nContent-Length: " + body.Length +
                       "\r\nCache-Control: no-store\r\nConnection: close\r\n" + extraHeaders + "\r\n";
            var hb = Encoding.UTF8.GetBytes(head);
            s.Write(hb, 0, hb.Length);
            s.Write(body, 0, body.Length);
        }

        static void SendJson(Stream s, object obj, int code = 200)
        {
            Send(s, code, "application/json; charset=utf-8", Encoding.UTF8.GetBytes(Json.Serialize(obj)));
        }

        static void SendFile(Stream s, string path, string contentType, string downloadName = null)
        {
            string extra = "";
            if (downloadName != null)
            {
                string ascii = new string(downloadName.Select(c => c < 128 && c != '"' ? c : '_').ToArray());
                extra = "Content-Disposition: attachment; filename=\"" + ascii + "\"; filename*=utf-8''" + Uri.EscapeDataString(downloadName) + "\r\n";
            }
            Send(s, 200, contentType, File.ReadAllBytes(path), extra);
        }

        void Handle(TcpClient client)
        {
            using (client)
            using (var s = client.GetStream())
            {
                try
                {
                    var req = ReadHead(s);
                    if (req == null) return;
                    bool foreign = Foreign(req);                  // xét trước khi nhận phần thân và định tuyến
                    ReadBody(s, req, !foreign);
                    if (foreign) throw new HttpError(403, NotLocal);
                    Route(req, s);
                }
                catch (HttpError e) { try { SendJson(s, new Dictionary<string, object> { { "detail", e.Message } }, e.Code); } catch { } }
                catch (Exception e)
                {
                    Console.WriteLine("  [loi] " + e.GetType().Name + ": " + e.Message);
                    try { SendJson(s, new Dictionary<string, object> { { "detail", e.Message } }, 500); } catch { }
                }
            }
        }

        void Route(Request req, Stream s)
        {
            string p = req.Path;
            if (req.Method == "GET" && (p == "/" || p == "/index.html")) { Send(s, 200, "text/html; charset=utf-8", Encoding.UTF8.GetBytes(IndexHtml())); return; }
            if (req.Method == "GET" && p.StartsWith("/static/"))
            {
                string name = Path.GetFileName(p.Substring(8));
                string f = Path.Combine(staticDir, name);
                if (name.Length == 0 || !File.Exists(f)) throw new HttpError(404, "Không có file.");
                SendFile(s, f, name.EndsWith(".ico") ? "image/x-icon" : name.EndsWith(".html") ? "text/html; charset=utf-8" : name.EndsWith(".js") ? "text/javascript; charset=utf-8" : name.EndsWith(".css") ? "text/css; charset=utf-8" : "application/octet-stream");
                return;
            }
            if (p == "/favicon.ico" && File.Exists(Path.Combine(staticDir, "app.ico"))) { SendFile(s, Path.Combine(staticDir, "app.ico"), "image/x-icon"); return; }
            if (p == "/finetune") throw new HttpError(404, "Bản .NET không có phần huấn luyện Tesseract – dùng bản Python.");
            if (req.Method == "GET" && p == "/api/status") { SendJson(s, Status()); return; }
            if (req.Method == "POST" && p.StartsWith("/api/vintern/download")) throw new HttpError(400, NoVintern);
            if (req.Method == "POST" && p == "/api/tessdata/vie_agri") { SendJson(s, UpdateAgri(req)); return; }
            if (req.Method == "POST" && p == "/api/jobs") { SendJson(s, ToDict(CreateJob(req))); return; }
            if (p == "/api/tu-dien" && req.Method == "GET") { SendJson(s, DictionaryInfo()); return; }
            if (p == "/api/tu-dien" && req.Method == "POST") { SendJson(s, EditDictionary(req)); return; }
            if (p == "/api/kieu-van-ban" && req.Method == "GET") { SendJson(s, KieuStore.Info()); return; }
            if (p == "/api/kieu-van-ban" && req.Method == "POST")
            {
                try { SendJson(s, KieuStore.Edit(JsonBody(req))); }
                catch (ArgumentException ex) { throw new HttpError(400, ex.Message); }
                return;
            }
            var m = Regex.Match(p, @"^/api/jobs/([0-9a-f]+)(/cancel|/preview/(\d+)|/docx|/xlsx)?$");
            if (m.Success)
            {
                var job = GetJob(m.Groups[1].Value);
                string tail = m.Groups[2].Value;
                if (tail == "" && req.Method == "GET") { SendJson(s, ToDict(job)); return; }
                if (tail == "/cancel" && req.Method == "POST") { job.Cancel = true; SendJson(s, new Dictionary<string, object> { { "ok", true } }); return; }
                if (tail.StartsWith("/preview/"))
                {
                    string f = Path.Combine(job.Dir, "preview_" + int.Parse(m.Groups[3].Value) + ".jpg");
                    if (!File.Exists(f)) throw new HttpError(404, "Chưa có ảnh xem trước.");
                    SendFile(s, f, "image/jpeg");
                    return;
                }
                if (tail == "/xlsx")
                {
                    if (job.DocxPath == null) throw new HttpError(404, "Chưa có kết quả.");
                    string path = Path.ChangeExtension(job.DocxPath, ".xlsx");
                    try { XlsxExport.Build(job, path, string.IsNullOrEmpty(req.QueryValue("kieu")) ? KieuStore.TuDong : req.QueryValue("kieu")); }
                    catch (Exception ex) { throw new HttpError(500, "Không tạo được file Excel: " + ex.Message); }
                    SendFile(s, path, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", Path.GetFileName(path));
                    return;
                }
                if (tail == "/docx")
                {
                    if (job.DocxPath == null || !File.Exists(job.DocxPath)) throw new HttpError(404, "Chưa có file Word.");
                    string path = job.DocxPath, kieu = req.QueryValue("kieu") ?? "";
                    if (kieu.Length > 0 && kieu != "plain")
                    {
                        // dựng lại mỗi lần tải: kiểu văn bản có thể vừa được sửa
                        string tag = kieu == KieuStore.MacDinh ? "ND30" : Regex.Replace(kieu, "[^A-Za-z0-9_]", "");
                        path = Path.Combine(Path.GetDirectoryName(path), Path.GetFileNameWithoutExtension(path) + "_" + tag + ".docx");
                        try { OcrPipeline.BuildNd30(job, path, kieu); }
                        catch (Exception ex) { throw new HttpError(500, "Không căn chỉnh được theo thể thức: " + ex.Message); }
                    }
                    SendFile(s, path, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", Path.GetFileName(path));
                    return;
                }
            }
            throw new HttpError(404, "Not Found");
        }

        /// <summary>Dùng chung static\index.html với bản Python, sửa vài dòng chữ cho bản .NET (chỉ Tesseract, không WEBP).</summary>
        string IndexHtml()
        {
            string html = File.ReadAllText(Path.Combine(staticDir, "index.html"), Encoding.UTF8);
            var repl = new[,]
            {
                { "Vintern-1B-v3_5 hoặc Tesseract 5 · chạy hoàn toàn trên CPU của máy này", "Tesseract 5 · bản .NET Framework · chạy hoàn toàn trên máy này" },
                { "PDF, PNG, JPG, BMP, WEBP, TIFF – chọn được nhiều file", "PDF, PNG, JPG, BMP, TIFF – chọn được nhiều file" },
                { "accept=\".pdf,.png,.jpg,.jpeg,.bmp,.webp,.tif,.tiff\"", "accept=\".pdf,.png,.jpg,.jpeg,.bmp,.tif,.tiff\"" },
                { "/\\.(pdf|png|jpe?g|bmp|webp|tiff?)$/i", "/\\.(pdf|png|jpe?g|bmp|tiff?)$/i" },
                { "Vintern: khoảng 1–3 phút mỗi trang trên CPU. Tesseract: vài giây mỗi trang.", "Vài giây mỗi trang; trang quét mờ được đọc kỹ thì lâu gấp đôi." },
                { "Sửa chính tả bằng AI (ChinhtaAI)", "Sửa chính tả bằng AI (chạy ngay trong app)" },
                { "Lần đầu mất khoảng 30–60 giây để nạp mô hình.", "Thêm khoảng 1 giây mỗi trang." },
                { "Tô màu chỗ ChinhtaAI đã sửa", "Tô màu chỗ đã sửa chính tả" },
            };
            for (int i = 0; i < repl.GetLength(0); i++) html = html.Replace(repl[i, 0], repl[i, 1]);
            return html;
        }

        // ------------------------------------------------------------------------------------------------
        // API
        // ------------------------------------------------------------------------------------------------
        // ------------------------------------------------------------------------------------------------
        // Từ điển (như "Quản lý từ điển AI" của VBTM): từ đúng tudung.txt, từ sai tusai.txt
        // ------------------------------------------------------------------------------------------------
        static Dictionary<string, object> DictionaryInfo()
        {
            var d = VnDictionary.Shared;
            return new Dictionary<string, object>
            {
                { "main_count", d.MainCount },
                { "dung", d.CustomWords.Cast<object>().ToList() },
                { "sai", d.WrongWords.Cast<object>().ToList() },
            };
        }

        /// <summary>POST JSON {"loai": "dung"|"sai", "tu": "...", "xoa": true|false}. Chỉ nhận Content-Type application/json
        /// (trang web lạ không gửi được kiểu này tới 127.0.0.1 nếu không qua bước hỏi trước CORS, mà máy chủ không trả lời bước đó;
        /// yêu cầu từ trang web khác còn bị Foreign chặn trước khi tới đây).</summary>
        static Dictionary<string, object> JsonBody(Request req)
        {
            string ct;
            if (!req.Headers.TryGetValue("Content-Type", out ct) || !ct.StartsWith("application/json", StringComparison.OrdinalIgnoreCase))
                throw new HttpError(415, "Cần gửi JSON.");
            try { return (Dictionary<string, object>)Json.Parse(Encoding.UTF8.GetString(req.Body)); }
            catch { throw new HttpError(400, "JSON không hợp lệ."); }
        }

        static Dictionary<string, object> EditDictionary(Request req)
        {
            var body = JsonBody(req);
            string kind = Json.Str(body, "loai"), word = Json.Str(body, "tu").Trim();
            if (kind != "dung" && kind != "sai") throw new HttpError(400, "loai phải là dung hoặc sai.");
            if (word.Length == 0 || word.Length > 200 || word.Contains("\n")) throw new HttpError(400, "Từ không hợp lệ.");
            object x;
            bool remove = body.TryGetValue("xoa", out x) && x is bool && (bool)x;
            bool changed = VnDictionary.EditShared(kind == "sai", word, remove);
            var info = DictionaryInfo();
            info["changed"] = changed;
            return info;
        }

        Dictionary<string, object> Status()
        {
            string tessNote, spellNote;
            bool tessOk = TesseractEngine.Availability(out tessNote);
            bool spellOk = SpellCorrector.Availability(out spellNote);
            var langs = TesseractEngine.ListLangs();
            return new Dictionary<string, object>
            {
                { "model", "missing" }, { "error", NoVintern }, { "threads", Environment.ProcessorCount }, { "load_seconds", 0 },
                { "default_prompt", "" }, { "finetune", false },
                { "engines", new List<object>
                    {
                        new Dictionary<string, object> { { "id", "vintern" }, { "name", "Vintern-1B-v3_5" }, { "available", false }, { "note", NoVintern } },
                        new Dictionary<string, object>
                        {
                            { "id", "tesseract" }, { "name", EngineName }, { "available", tessOk }, { "note", tessNote },
                            { "langs", tessOk ? langs : new List<string>() },
                            { "lang_labels", langs.ToDictionary(l => l, TesseractEngine.LangLabel) },
                            { "default_lang", TesseractEngine.DefaultLang() },
                            { "agri_updated", TesseractEngine.LangUpdated(TesseractEngine.AgriLang) },
                        },
                    } },
                { "vintern_download", new Dictionary<string, object> { { "state", "idle" }, { "can_download", false }, { "bytes", 0 }, { "total", 0 } } },
                { "spell", new Dictionary<string, object> { { "available", spellOk }, { "note", spellNote }, { "loaded", SpellCorrector.IsLoaded } } },
                { "dictionary", new Dictionary<string, object> { { "available", true }, { "main_count", VnDictionary.Shared.MainCount } } },
            };
        }

        static List<FormPart> ParseMultipart(Request req)
        {
            string ct;
            if (!req.Headers.TryGetValue("Content-Type", out ct)) throw new HttpError(400, "Thiếu dữ liệu biểu mẫu.");
            var bm = Regex.Match(ct, "boundary=\"?([^\";]+)\"?");
            if (!bm.Success) throw new HttpError(400, "Dữ liệu biểu mẫu không hợp lệ.");
            byte[] delim = Encoding.ASCII.GetBytes("--" + bm.Groups[1].Value);
            byte[] body = req.Body;
            var parts = new List<FormPart>();
            int pos = IndexOf(body, delim, 0);
            while (pos >= 0)
            {
                int start = pos + delim.Length;
                if (start + 1 < body.Length && body[start] == '-' && body[start + 1] == '-') break;
                start += 2;                                                       // \r\n
                int headEnd = IndexOf(body, Encoding.ASCII.GetBytes("\r\n\r\n"), start);
                int next = IndexOf(body, delim, start);
                if (headEnd < 0 || next < 0) break;
                string head = Encoding.UTF8.GetString(body, start, headEnd - start);
                int dataStart = headEnd + 4, dataEnd = next - 2;                  // bỏ \r\n trước dấu phân cách
                var part = new FormPart { Data = new byte[Math.Max(0, dataEnd - dataStart)] };
                Buffer.BlockCopy(body, dataStart, part.Data, 0, part.Data.Length);
                var nm = Regex.Match(head, "name=\"([^\"]*)\"");
                var fm = Regex.Match(head, "filename=\"([^\"]*)\"");
                part.Name = nm.Success ? nm.Groups[1].Value : "";
                part.FileName = fm.Success ? fm.Groups[1].Value : null;
                parts.Add(part);
                pos = next;
            }
            return parts;
        }

        static int IndexOf(byte[] hay, byte[] needle, int from)
        {
            for (int i = from; i <= hay.Length - needle.Length; i++)
            {
                if (hay[i] != needle[0]) continue;
                int k = 1;
                while (k < needle.Length && hay[i + k] == needle[k]) k++;
                if (k == needle.Length) return i;
            }
            return -1;
        }

        static string Field(List<FormPart> parts, string name, string def)
        {
            var p = parts.FirstOrDefault(x => x.Name == name && x.FileName == null);
            return p == null ? def : p.Text;
        }

        Dictionary<string, object> UpdateAgri(Request req)
        {
            var parts = ParseMultipart(req);
            var file = parts.FirstOrDefault(x => x.Name == "file" && x.FileName != null);
            if (file == null) throw new HttpError(400, "Chưa chọn file.");
            double lm;
            double.TryParse(Field(parts, "last_modified", "0"), NumberStyles.Float, CultureInfo.InvariantCulture, out lm);
            try { TesseractEngine.ReplaceLang(TesseractEngine.AgriLang, file.Data, lm > 0 ? (double?)(lm / 1000) : null); }
            catch (ArgumentException ex) { throw new HttpError(400, ex.Message); }
            Console.WriteLine("  Da cap nhat vie_agri.traineddata (" + (file.Data.Length / 1048576.0).ToString("0.0", CultureInfo.InvariantCulture) + " MB).");
            return new Dictionary<string, object> { { "ok", true }, { "source", file.FileName }, { "updated", TesseractEngine.LangUpdated(TesseractEngine.AgriLang) } };
        }

        OcrJob CreateJob(Request req)
        {
            var parts = ParseMultipart(req);
            var files = parts.Where(x => x.Name == "files" && x.FileName != null).ToList();
            if (files.Count == 0) throw new HttpError(400, "Chưa chọn file.");
            if (Field(parts, "engine", "tesseract") != "tesseract") throw new HttpError(400, NoVintern);
            string why;
            if (!TesseractEngine.Availability(out why)) throw new HttpError(400, why);
            string lang = Field(parts, "tess_lang", "");
            if (lang.Length == 0) lang = TesseractEngine.DefaultLang();
            if (!TesseractEngine.ListLangs().Contains(lang)) throw new HttpError(400, "Không có model Tesseract '" + lang + "' trong models\\tessdata_best.");
            bool spell = Field(parts, "spell", "false") == "true";
            if (spell && !SpellCorrector.Availability(out why)) throw new HttpError(400, why);
            int psm;
            if (!int.TryParse(Field(parts, "psm", "3"), out psm) || !TesseractEngine.PsmModes.ContainsKey(psm)) psm = 3;
            string careful = Field(parts, "careful", "auto");
            careful = careful == "true" ? "on" : careful == "false" ? "off" : new[] { "auto", "on", "off" }.Contains(careful) ? careful : "auto";
            var job = new OcrJob
            {
                Id = Guid.NewGuid().ToString("N").Substring(0, 12),
                Name = Path.GetFileName(files[0].FileName),
                Options = new OcrOptions
                {
                    Psm = psm, JoinLines = Field(parts, "join_lines", "true") == "true", Lang = lang, Careful = careful, Spell = spell,
                    PageBreak = Field(parts, "page_break", "true") == "true", Tables = Field(parts, "tables", "true") == "true",
                },
            };
            job.Dir = Path.Combine(uploadDir, job.Id);
            Directory.CreateDirectory(job.Dir);
            string pages = Field(parts, "pages", "");
            try
            {
                for (int i = 0; i < files.Count; i++)
                {
                    string name = Path.GetFileName(files[i].FileName);
                    string ext = Path.GetExtension(name).ToLowerInvariant();
                    if (ext != ".pdf" && !OcrPipeline.ImageExts.Contains(ext))
                        throw new ArgumentException("Không hỗ trợ định dạng '" + ext + "' (" + name + "). Bản .NET nhận PDF, PNG, JPG, BMP, TIFF.");
                    string dest = Path.Combine(job.Dir, "src_" + i + ext);
                    File.WriteAllBytes(dest, files[i].Data);
                    if (ext == ".pdf")
                    {
                        int n;
                        using (var pdf = new PdfDocument(dest)) n = pdf.PageCount;
                        foreach (int pg in OcrPipeline.ParsePageRange(pages, n))
                            job.Pages.Add(new OcrPage { Label = name + " – trang " + (pg + 1) + "/" + n, Source = dest, PageIndex = pg });
                    }
                    else
                    {
                        int frames = Imaging.FrameCount(dest);
                        for (int f = 0; f < frames; f++)
                            job.Pages.Add(new OcrPage { Label = frames == 1 ? name : name + " – trang " + (f + 1) + "/" + frames, Source = dest, PageIndex = f });
                    }
                }
            }
            catch (Exception ex)
            {
                try { Directory.Delete(job.Dir, true); } catch { }      // không nhận tác vụ: không giữ file vừa tải lên
                if (ex is ArgumentException || ex is InvalidDataException) throw new HttpError(400, ex.Message);
                throw new HttpError(400, "Không đọc được file: " + ex.Message);
            }
            if (job.Pages.Count == 0)
            {
                try { Directory.Delete(job.Dir, true); } catch { }
                throw new HttpError(400, "Không có trang nào để xử lý.");
            }
            jobs[job.Id] = job;
            queue.Add(job);
            return job;
        }

        OcrJob GetJob(string id)
        {
            OcrJob job;
            if (!jobs.TryGetValue(id, out job)) throw new HttpError(404, "Không tìm thấy tác vụ.");
            return job;
        }

        string OutputPath(OcrJob job)
        {
            string stem = Regex.Replace(Path.GetFileNameWithoutExtension(job.Name), "[\\\\/:*?\"<>|]+", "_").Trim();
            if (stem.Length == 0) stem = "ket_qua";
            string tag = job.Options.Lang == TesseractEngine.Lang ? "tesseract" : "tesseract-" + job.Options.Lang;
            return Path.Combine(outputDir, stem + "_" + tag + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".docx");
        }

        int QueuePosition(OcrJob job)
        {
            if (job.Status != "queued") return 0;
            return 1 + jobs.Values.Count(j => j.Status == "queued" && j.Created < job.Created);
        }

        static double R1(double v) { return Math.Round(v, 1, MidpointRounding.ToEven); }

        Dictionary<string, object> ToDict(OcrJob job)
        {
            var now = DateTime.UtcNow;
            string lang = job.Options.Lang;
            return new Dictionary<string, object>
            {
                { "id", job.Id }, { "name", job.Name }, { "engine", "tesseract" }, { "tess_lang", lang },
                { "engine_name", "Tesseract 5 – " + lang + " (" + TesseractEngine.LangLabel(lang) + ")" },
                { "status", job.Status }, { "error", job.Error }, { "queue_position", QueuePosition(job) },
                { "elapsed", job.Started.HasValue ? R1(((job.Finished ?? now) - job.Started.Value).TotalSeconds) : 0.0 },
                { "has_docx", job.DocxPath != null && File.Exists(job.DocxPath) },
                { "docx_name", job.DocxPath == null ? null : Path.GetFileName(job.DocxPath) },
                { "pages", job.Pages.Select(p => (object)new Dictionary<string, object>
                    {
                        { "label", p.Label }, { "status", p.Status }, { "text", p.Text }, { "tokens", 0 }, { "seconds", R1(p.Seconds) },
                        { "has_preview", p.HasPreview }, { "truncated", false }, { "careful", p.Careful }, { "model", p.Model },
                        { "confidence", R1(p.Confidence) }, { "stage", p.Stage }, { "fixes", p.Fixes.Select(f => (object)f.ToDict()).ToList() },
                        { "spell_seconds", R1(p.SpellSeconds) }, { "spell_error", p.SpellError },
                    }).ToList() },
            };
        }
    }
}
