using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace OcrTiengViet.App
{
    static class Program
    {
        /// <summary>Kiểm tra mô hình sửa câu: mỗi dòng của tệp vào thành một mục JSON (token, kết quả mô hình, sau luật).</summary>
        static int SuaCau(string input, string output)
        {
            var lines = File.ReadAllText(input, Encoding.UTF8).Replace("\r\n", "\n").Split('\n').ToList();
            if (lines.Count > 0 && lines[lines.Count - 1].Length == 0) lines.RemoveAt(lines.Count - 1);
            var sw = Stopwatch.StartNew();
            using (var p = new Protonx())
            {
                Console.Error.WriteLine("nạp mô hình: " + sw.ElapsedMilliseconds + " ms");
                sw.Restart();
                var raw = new List<string>();
                var fixedLines = p.Correct(lines, raw);
                Console.Error.WriteLine(lines.Count + " dòng: " + sw.ElapsedMilliseconds + " ms");
                var items = new List<object>();
                for (int i = 0; i < lines.Count; i++)
                    items.Add(new Dictionary<string, object>
                    {
                        { "ids", p.Tokenizer.Encode(Protonx.Prefix + lines[i].Trim(), Protonx.MaxSourceTokens).Select(x => (object)(double)x).ToList() },
                        { "raw", raw[i] },
                        { "fixed", fixedLines[i] },
                    });
                File.WriteAllText(output, Json.Serialize(items), new UTF8Encoding(false));
            }
            return 0;
        }

        /// <summary>Sửa chính tả các tệp văn bản (UTF-8), ghi &lt;thư mục ra&gt;\&lt;tên&gt;.json gồm văn bản đã sửa và các chỗ sửa.</summary>
        static int ChinhTaTep(string outDir, List<string> files)
        {
            Directory.CreateDirectory(outDir);
            var sw = Stopwatch.StartNew();
            foreach (string f in files)
            {
                string text = File.ReadAllText(f, Encoding.UTF8).Replace("\r\n", "\n");
                List<Fix> fixes;
                string fixedText = SpellCorrector.CorrectText(text, out fixes);
                var item = new Dictionary<string, object> { { "text", fixedText }, { "fixes", fixes.Select(x => (object)x.ToDict()).ToList() } };
                File.WriteAllText(Path.Combine(outDir, Path.GetFileNameWithoutExtension(f) + ".json"), Json.Serialize(item), new UTF8Encoding(false));
            }
            Console.Error.WriteLine(files.Count + " tệp: " + sw.ElapsedMilliseconds + " ms");
            SpellCorrector.Shutdown();
            return 0;
        }

        /// <summary>Kiểm tra đồng bộ với bản Python (kiem_tra_dong_bo.py): mỗi dòng của tệp việc là {"trang": [{"text", "layout"}],
        /// "kieu": {...}, "ra": tệp .docx}; dựng Word như Nd30Docx, in các chỗ chưa hợp chuẩn của kiểu ra {"ra"}.json.</summary>
        static int DungWord(string jobs)
        {
            var info = KieuStore.Info();
            var schema = ((List<object>)info["truong"]).Cast<Dictionary<string, object>>().ToList();
            foreach (string line in File.ReadAllLines(jobs, Encoding.UTF8).Where(l => l.Trim().Length > 0))
            {
                var job = (Dictionary<string, object>)Json.Parse(line);
                var pages = new List<PageInput>();
                foreach (Dictionary<string, object> p in (List<object>)job["trang"])
                {
                    var lay = p.ContainsKey("layout") ? p["layout"] as Dictionary<string, object> : null;
                    var layout = lay == null ? null : new PageLayout { Width = Json.Int(lay, "width"), Height = Json.Int(lay, "height"), Lines = new List<OcrLine>() };
                    if (lay != null)
                        foreach (Dictionary<string, object> l in (List<object>)lay["lines"])
                            layout.Lines.Add(new OcrLine { Top = Json.Int(l, "top"), Bottom = Json.Int(l, "bottom"), Words = ((List<object>)l["words"]).Cast<List<object>>()
                                .Select(w => new OcrWord { Left = (int)(double)w[0], Right = (int)(double)w[1], Text = (string)w[2] }).ToList() });
                    pages.Add(new PageInput(Json.Str(p, "text"), layout));
                }
                var kind = KieuStore.Clean((Dictionary<string, object>)job["kieu"]);
                string ra = Json.Str(job, "ra");
                Nd30Docx.Build(pages, ra, h => kind);
                if (job.ContainsKey("phang")) Nd30Docx.Build(pages, Json.Str(job, "phang"), h => kind, false);      // bảng con chung lưới, để thử xuất Excel
                var fix = HopChuan.Check((Dictionary<string, object>)info["chuan"], schema, kind.Values);
                File.WriteAllText(ra + ".json", Json.Serialize(new Dictionary<string, object> { { "kieu", kind.Values }, { "sua", fix } }), new UTF8Encoding(false));
            }
            return 0;
        }

        [DllImport("kernel32.dll")] static extern bool AttachConsole(int pid);
        [DllImport("kernel32.dll")] static extern bool AllocConsole();
        [DllImport("kernel32.dll")] static extern IntPtr GetStdHandle(int which);
        delegate bool CtrlHandler(int type);
        [DllImport("kernel32.dll")] static extern bool SetConsoleCtrlHandler(CtrlHandler handler, bool add);
        static CtrlHandler onConsoleClose;       // giữ tham chiếu để bộ dọn rác không thu mất

        /// <summary>exe là ứng dụng cửa sổ: khi chạy dòng lệnh thì gắn vào cửa sổ dòng lệnh đã gọi nó (nếu đầu ra chưa bị
        /// chuyển hướng), hoặc mở cửa sổ dòng lệnh mới (chế độ web).</summary>
        static void UseConsole(bool allocate)
        {
            IntPtr h = GetStdHandle(-11);
            if (h == IntPtr.Zero || h == new IntPtr(-1))
                if (!AttachConsole(-1) && allocate) AllocConsole();
            try { Console.OutputEncoding = new UTF8Encoding(false); } catch { }
        }

        [STAThread]
        static int Main(string[] args)
        {
            TesseractEngine.BaseDir = AppDomain.CurrentDomain.BaseDirectory;
            NativeLibs.Ensure();                       // DLL gốc (onnxruntime, pdfium, Visual C++) trong Thu_vien
            bool cli = args.Length > 0 && args[0].StartsWith("-") || args.Length > 0 && args[0] == "/?";
            bool fromWord = args.Length > 0 && args[0] == "--word" && !args.Any(a => a == "--ocr");
            if (!cli || fromWord)
            {
                // Bấm đúp exe, hoặc kéo thả file vào exe / "Mở bằng": mở cửa sổ app. --word: mở từ add-in Word (WordLink.cs).
                if (fromWord)
                {
                    try { VnDictionary.PrepareUserDir(Environment.GetEnvironmentVariable("TU_DIEN_DIR")); } catch (IOException) { } catch (UnauthorizedAccessException) { }
                    WordLink.Start();
                }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new MainForm(args.Where(File.Exists)));
                return 0;
            }
            UseConsole(args[0] == "--web");
            if (args[0] == "--ocr") return Cli(args.Skip(1).ToList());
            if (args[0] == "-h" || args[0] == "--help" || args[0] == "/?") { Help(); return 0; }
            if (args.Length >= 3 && args[0] == "--sua-cau") return SuaCau(args[1], args[2]);
            if (args.Length >= 3 && args[0] == "--chinh-ta-tep") return ChinhTaTep(args[1], args.Skip(2).ToList());
            if (args.Length >= 2 && args[0] == "--dung-word") return DungWord(args[1]);
            if (args.Length >= 3 && args[0] == "--dung-excel")                      // kiem_tra_dong_bo.py: các cặp tệp .docx (do app dựng) .xlsx
            {
                for (int i = 1; i + 1 < args.Length; i += 2) XlsxExport.FromDocx(args[i], args[i + 1]);
                return 0;
            }
            if (args[0] != "--web") { Help(); return 2; }

            int port;
            if (!int.TryParse(Environment.GetEnvironmentVariable("OCR_PORT"), out port)) port = 8687;
            string url = "http://127.0.0.1:" + port;
            if (PortInUse(port))
            {
                Console.WriteLine("\n  Cong " + port + " dang duoc dung - co the app da chay san. Mo " + url + "\n");
                OpenBrowser(url);
                return 0;
            }
            var server = new Server(port, TesseractEngine.BaseDir);
            Console.WriteLine("\n  App OCR tieng Viet (.NET) dang chay tai: " + url + "\n  (Dong cua so nay hoac nhan Ctrl+C de tat)\n");
            if (Environment.GetEnvironmentVariable("OCR_NO_BROWSER") != "1")
                new System.Threading.Timer(_ => OpenBrowser(url), null, 1000, System.Threading.Timeout.Infinite);
            AppDomain.CurrentDomain.ProcessExit += (s, e) => { server.Cleanup(); SpellCorrector.Shutdown(); };
            // Ctrl+C, đóng cửa sổ dòng lệnh: tiến trình bị tắt ngay, không qua ProcessExit – dọn uploads tại đây.
            onConsoleClose = type => { server.Cleanup(); return false; };
            SetConsoleCtrlHandler(onConsoleClose, true);
            server.Run();
            return 0;
        }

        static bool PortInUse(int port)
        {
            try
            {
                using (var c = new TcpClient())
                {
                    var ar = c.BeginConnect("127.0.0.1", port, null, null);
                    return ar.AsyncWaitHandle.WaitOne(500) && c.Connected;
                }
            }
            catch { return false; }
        }

        static void OpenBrowser(string url) { try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); } catch { } }

        static void Help()
        {
            Console.WriteLine(@"OCR tiếng Việt (.NET Framework 4.7.2)

  OCR-TiengViet.exe [file ...]          mở cửa sổ app (có thể kèm file PDF / ảnh để nạp sẵn)
  OCR-TiengViet.exe --web               mở giao diện web trên trình duyệt (http://127.0.0.1:8687, đổi bằng biến OCR_PORT)
  OCR-TiengViet.exe --ocr <file> [...]  OCR không cần giao diện:
        --trang 1-3,5        chỉ các trang này
        --lang vie_agri      model Tesseract (mặc định vie_agri; trang quét dưới 200 dpi tự dùng vie_agri150)
        --doc-ky auto|on|off đọc kỹ (mặc định auto)
        --psm 3              bố cục trang
        --khong-bang         không dựng lại bảng kẻ khung (mặc định: bảng có kẻ khung ra thành bảng Word)
        --chinh-ta           sửa chính tả bằng mô hình ProtonX (models\protonx, phi thương mại)
        --word <file.docx>   xuất Word thường
        --nd30 <file.docx>   xuất Word căn chỉnh theo thể thức (mặc định Nghị định 30)
        --kieu <mã>          kiểu văn bản cho --nd30, --excel: tu_dong (theo phần đầu từng văn bản), nd30, dang_hd05,
                             doan_hd29, cong_doan_qd933, cand_tt26, quan_doi_tt68 hoặc mã kiểu tự tạo
        --excel <file.xlsx>  xuất Excel: chữ và bảng trên một trang tính, căn chỉnh như --nd30; số và ngày trong bảng tính được
        --json <file.json>   ghi kết quả từng trang (văn bản, model, độ tin cậy, chỗ sửa)
     Không có --word/--nd30/--excel/--json thì in văn bản ra màn hình.

  OCR-TiengViet.exe --chinh-ta-tep <thư mục ra> <a.txt> [b.txt ...]
     Sửa chính tả các tệp văn bản UTF-8, ghi <thư mục ra>\<tên>.json (văn bản đã sửa + các chỗ sửa / cần xem).");
        }

        static int Cli(List<string> args)
        {
            var files = new List<string>();
            var o = new OcrOptions();
            string pages = "", word = null, nd30 = null, excel = null, json = null, kieu = KieuStore.MacDinh;
            for (int i = 0; i < args.Count; i++)
            {
                string a = args[i];
                Func<string> next = () => i + 1 < args.Count ? args[++i] : "";
                if (a == "--trang") pages = next();
                else if (a == "--khong-bang") o.Tables = false;
                else if (a == "--lang") o.Lang = next();
                else if (a == "--doc-ky") o.Careful = next();
                else if (a == "--psm") o.Psm = int.Parse(next());
                else if (a == "--chinh-ta") o.Spell = true;
                else if (a == "--word") word = next();
                else if (a == "--nd30") nd30 = next();
                else if (a == "--kieu") kieu = next();
                else if (a == "--excel") excel = next();
                else if (a == "--json") json = next();
                else files.Add(a);
            }
            if (files.Count == 0) { Help(); return 2; }
            OcrTemp.Sweep();
            var job = new OcrJob { Id = "cli", Name = Path.GetFileName(files[0]), Options = o };      // Dir = null: không ghi ảnh xem trước
            foreach (string f in files)
            {
                string ext = Path.GetExtension(f).ToLowerInvariant();
                if (ext == ".pdf")
                {
                    int n;
                    using (var pdf = new PdfDocument(f)) n = pdf.PageCount;
                    foreach (int pg in OcrPipeline.ParsePageRange(pages, n))
                        job.Pages.Add(new OcrPage { Label = Path.GetFileName(f) + " – trang " + (pg + 1) + "/" + n, Source = f, PageIndex = pg });
                }
                else
                {
                    int frames = Imaging.FrameCount(f);
                    for (int k = 0; k < frames; k++) job.Pages.Add(new OcrPage { Label = Path.GetFileName(f), Source = f, PageIndex = k });
                }
            }
            for (int i = 0; i < job.Pages.Count; i++)
            {
                var p = job.Pages[i];
                OcrPipeline.ProcessPage(job, p, i);
                p.Status = "done";
                Console.Error.WriteLine(p.Label + ": " + p.Model + (p.Careful ? ", doc ky" : "") + ", tin cay " + p.Confidence.ToString("0.0") + ", " + p.Seconds.ToString("0.0") + " giay");
            }
            if (word != null) DocxExport.Build(job.Pages.Select(OcrPipeline.MarkedText), word, o.PageBreak);
            if (nd30 != null) OcrPipeline.BuildNd30(job, nd30, kieu);
            if (excel != null) Console.Error.WriteLine("Excel: " + XlsxExport.Build(job, excel, kieu) + " bang");
            if (json != null)
            {
                var data = job.Pages.Select(p => (object)new Dictionary<string, object>
                {
                    { "label", p.Label }, { "page", p.PageIndex + 1 }, { "scan_dpi", p.ScanDpi }, { "model", p.Model }, { "careful", p.Careful },
                    { "confidence", p.Confidence }, { "seconds", p.Seconds }, { "text", p.Text }, { "fixes", p.Fixes.Select(f => (object)f.ToDict()).ToList() },
                    { "spell_error", p.SpellError },
                }).ToList();
                File.WriteAllText(json, Json.Serialize(data), new UTF8Encoding(false));
            }
            if (word == null && nd30 == null && excel == null && json == null)
                foreach (var p in job.Pages) Console.WriteLine(p.Text + "\n");
            SpellCorrector.Shutdown();
            return 0;
        }
    }
}
