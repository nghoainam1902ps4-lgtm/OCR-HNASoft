using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;

namespace OcrTiengViet
{
    public class OcrOptions
    {
        public int Psm = 3;
        public bool JoinLines = true;
        public string Lang = TesseractEngine.DefaultLang();
        public string Careful = "auto";       // auto | on | off
        public bool Spell;
        public bool PageBreak = true;
        public bool Tables = true;            // dựng lại bảng kẻ khung (BangBieu)
    }

    public class OcrPage
    {
        public string Label, Source;
        public int PageIndex;
        public string Status = "pending";    // pending | running | done | cancelled | error
        public string Text = "", Stage = "", Model = "", SpellError = "";
        public double Seconds, SpellSeconds, Confidence;
        public bool HasPreview, Careful;
        public int ScanDpi;
        public PageLayout Layout;
        public List<Fix> Fixes = new List<Fix>();
    }

    public class OcrJob
    {
        public string Id, Name, Dir, Error, DocxPath;
        public OcrOptions Options;
        public List<OcrPage> Pages = new List<OcrPage>();
        public string Status = "queued";      // queued | running | done | cancelled | error
        public volatile bool Cancel;
        public DateTime Created = DateTime.UtcNow;
        public DateTime? Started, Finished;
    }

    /// <summary>Thư mục tạm của app trong %TEMP% (ocr_tieng_viet): ảnh xem trước từng trang của một lần OCR, tệp Word giao cho
    /// add-in. Đó là ảnh và chữ của văn bản người dùng quét nên không để lại sau khi dùng xong. Mọi lệnh xoá chỉ nhận thư mục con
    /// trực tiếp của thư mục này (tên do app tự đặt, không lấy từ người dùng) và bỏ qua lỗi.</summary>
    public static class OcrTemp
    {
        public static string Root { get { return Path.Combine(Path.GetTempPath(), "ocr_tieng_viet"); } }

        /// <summary>Thư mục ảnh xem trước của một lần OCR; tên mang số tiến trình để lúc dọn biết app tạo ra nó còn chạy không.</summary>
        public static string JobDir(string id) { return Path.Combine(Root, "p" + Process.GetCurrentProcess().Id + "_" + id); }

        /// <summary>Xoá một thư mục con trực tiếp của thư mục tạm (thư mục ảnh của một lần OCR, thư mục tệp Word); đường dẫn khác thì bỏ qua.</summary>
        public static void Remove(string dir)
        {
            try
            {
                if (dir == null || !string.Equals(Path.GetDirectoryName(Path.GetFullPath(dir)), Path.GetFullPath(Root), StringComparison.OrdinalIgnoreCase)) return;
                if ((File.GetAttributes(dir) & FileAttributes.ReparsePoint) != 0) return;      // lối tắt thư mục: không phải của app
                Directory.Delete(dir, true);
            }
            catch { }
        }

        /// <summary>Thư mục p&lt;số tiến trình&gt;_… mà tiến trình đó không còn: app tạo ra nó đã tắt. Không chắc thì coi như còn chạy.</summary>
        static bool OwnerGone(string name)
        {
            var m = Regex.Match(name, @"^p(\d+)_");
            int pid;
            if (!m.Success || !int.TryParse(m.Groups[1].Value, out pid)) return false;
            try { using (Process.GetProcessById(pid)) return false; }
            catch (ArgumentException) { return true; }       // không còn tiến trình mang số này
            catch { return false; }
        }

        /// <summary>Dọn lúc mở / đóng app: xoá thư mục con của lần chạy trước bị tắt ngang (app tạo ra nó không còn chạy) và mọi
        /// thư mục đã quá một ngày. Thư mục của cửa sổ app khác đang mở, tệp Word vừa giao mà Word chưa mở xong thì để yên.
        /// Xoá cả thư mục ảnh xem trước của chế độ dòng lệnh bản cũ (ocr_tieng_viet_cli; nay không ghi nữa).</summary>
        public static void Sweep()
        {
            try
            {
                string cli = Root + "_cli";
                if (Directory.Exists(cli) && (File.GetAttributes(cli) & FileAttributes.ReparsePoint) == 0) Directory.Delete(cli, true);
            }
            catch { }
            try
            {
                var root = new DirectoryInfo(Root);
                if (!root.Exists) return;
                DateTime old = DateTime.UtcNow.AddDays(-1);
                foreach (var d in root.GetDirectories())
                    if ((d.CreationTimeUtc < old && d.LastWriteTimeUtc < old) || OwnerGone(d.Name)) Remove(d.FullName);
            }
            catch { }
        }
    }

    /// <summary>Xử lý trang: đọc ảnh, chọn model, OCR (tự đọc kỹ), sửa chính tả – như app._run_job bản Python.</summary>
    public static class OcrPipeline
    {
        public const int TesseractPdfDpi = 300;    // PDF chữ vector
        public static readonly string[] ImageExts = { ".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif" };

        /// <summary>'1-3,5' -> [0,1,2,4]; rỗng = tất cả.</summary>
        public static List<int> ParsePageRange(string spec, int nPages)
        {
            spec = (spec ?? "").Trim();
            if (spec.Length == 0) return Enumerable.Range(0, nPages).ToList();
            var picked = new List<int>();
            foreach (string part in Regex.Split(spec, @"[,;\s]+"))
            {
                if (part.Length == 0) continue;
                var m = Regex.Match(part, @"^(\d+)(?:\s*-\s*(\d+))?$");
                if (!m.Success) throw new ArgumentException("Khoảng trang không hợp lệ: '" + part + "' (ví dụ đúng: 1-3,5)");
                int a = int.Parse(m.Groups[1].Value), b = m.Groups[2].Success ? int.Parse(m.Groups[2].Value) : a;
                if (a > b) { int t = a; a = b; b = t; }
                for (int n = a; n <= b; n++)
                    if (n >= 1 && n <= nPages && !picked.Contains(n - 1)) picked.Add(n - 1);
            }
            if (picked.Count == 0) throw new ArgumentException("Không có trang nào nằm trong khoảng '" + spec + "' (file có " + nPages + " trang)");
            return picked;
        }

        /// <summary>Ảnh trang và độ phân giải đưa vào Tesseract. PDF scan: render đúng độ phân giải gốc (x2 nếu dưới 120 dpi,
        /// trong khoảng 100–400); PDF chữ: 300 dpi. scanDpi = độ phân giải gốc (ảnh tải lên: theo file hoặc ước theo A4).</summary>
        public static RgbImage LoadPage(OcrPage page, out int? ocrDpi, out int scanDpi)
        {
            if (Path.GetExtension(page.Source).ToLowerInvariant() == ".pdf")
            {
                using (var pdf = new PdfDocument(page.Source))
                {
                    scanDpi = 0;
                    int dpi = TesseractPdfDpi;
                    try
                    {
                        scanDpi = pdf.ScanDpi(page.PageIndex);
                        if (scanDpi > 0) dpi = Math.Min(Math.Max(scanDpi < 120 ? scanDpi * 2 : scanDpi, 100), 400);
                    }
                    catch { scanDpi = 0; }
                    ocrDpi = dpi;
                    return pdf.Render(page.PageIndex, dpi);
                }
            }
            var img = Imaging.LoadImage(page.Source, page.PageIndex);
            ocrDpi = null;
            scanDpi = img.Dpi >= 50 ? img.Dpi : (int)Math.Round(img.Width / (img.Width <= img.Height ? 8.27 : 11.69));
            return img;
        }

        public static void ProcessPage(OcrJob job, OcrPage page, int idx)
        {
            var o = job.Options;
            int? dpi;
            int scan;
            var image = LoadPage(page, out dpi, out scan);
            page.ScanDpi = scan;
            if (job.Dir != null)              // chế độ dòng lệnh không xem trước: không ghi ảnh trang ra đĩa
                try { Imaging.SavePreview(image, Path.Combine(job.Dir, "preview_" + idx + ".jpg")); page.HasPreview = true; } catch { }
            var sw = Stopwatch.StartNew();
            page.Model = TesseractEngine.ModelFor(o.Lang, page.ScanDpi);
            // Scan đủ nét: xoá dấu chìm xám, chữ thấm mặt sau, dấu đỏ trước khi nhận dạng
            bool cleaned = page.ScanDpi >= 200 && Path.GetExtension(page.Source).ToLowerInvariant() == ".pdf";
            GrayImage gray = cleaned ? Imaging.CleanScan(image) : null;
            List<Doubt> doubts = new List<Doubt>();
            List<BangTable> tables = null;
            if (o.Tables)                     // bảng kẻ khung: chữ trong bảng ghi thành bảng (markdown) theo vị trí từng từ
            {
                tables = BangBieu.Detect(gray ?? Imaging.ToGray(image), dpi ?? (page.ScanDpi > 0 ? page.ScanDpi : 300));
                if (tables.Count == 0) tables = null;
            }
            OcrResult first = null;
            if (o.Careful != "on")
            {
                first = cleaned ? TesseractEngine.Recognize(gray, o.Psm, dpi, o.JoinLines, page.Model, tables)
                                : TesseractEngine.Recognize(image, o.Psm, dpi, o.JoinLines, page.Model, tables);
                page.Text = first.Text; page.Confidence = first.Confidence; page.Layout = first.Layout;
            }
            if (o.Careful == "on" || (o.Careful == "auto" && TesseractEngine.NeedsCareful(first)))
            {
                page.Stage = "careful";
                page.Careful = true;
                PageLayout layout;
                page.Text = TesseractEngine.OcrCareful(gray ?? Imaging.ToGray(image), o.Psm, dpi, o.JoinLines, page.Model,
                                                       first != null ? first.LineHeight : 0.0, out doubts, out layout, tables);
                page.Layout = layout;
                page.Stage = "";
            }
            string ocrText = page.Text;
            if (o.Spell) SpellPage(page);
            if (doubts.Count > 0) page.Fixes = SpellCorrector.AddDoubts(ocrText, page.Fixes, doubts);
            page.Seconds = sw.Elapsed.TotalSeconds;
        }

        static void SpellPage(OcrPage page)
        {
            page.Stage = "spell";
            var sw = Stopwatch.StartNew();
            var errors = new List<string>();
            try
            {
                List<Fix> fixes;
                page.Text = SpellCorrector.CorrectText(page.Text, out fixes, errors);
                page.Fixes = fixes;
                if (errors.Count > 0) page.SpellError = "Bỏ qua luật cụm cố định ở " + errors.Count + " đoạn do lỗi: " + errors[0];
            }
            catch (Exception ex) { page.SpellError = "Không sửa được chính tả: " + ex.Message; }
            page.SpellSeconds = sw.Elapsed.TotalSeconds;
            page.Stage = "";
        }

        public static string MarkedText(OcrPage p) { return p.Fixes.Count > 0 ? SpellCorrector.Mark(p.Text, p.Fixes) : p.Text; }

        /// <summary>Chạy cả tác vụ: từng trang, rồi xuất Word.</summary>
        public static void Run(OcrJob job, string outputPath)
        {
            job.Status = "running";
            job.Started = DateTime.UtcNow;
            try
            {
                for (int i = 0; i < job.Pages.Count; i++)
                {
                    if (job.Cancel) break;
                    var page = job.Pages[i];
                    page.Status = "running";
                    try
                    {
                        ProcessPage(job, page, i);
                        page.Status = "done";
                    }
                    catch
                    {
                        page.Status = "error";
                        throw;
                    }
                }
                var texts = job.Pages.Where(p => (p.Status == "done" || p.Status == "cancelled") && p.Text.Trim().Length > 0).Select(MarkedText).ToList();
                if (texts.Count > 0) job.DocxPath = DocxExport.Build(texts, outputPath, job.Options.PageBreak);
                job.Status = job.Cancel ? "cancelled" : "done";
            }
            catch (Exception ex)
            {
                job.Error = ex.GetType().Name + ": " + ex.Message;
                job.Status = "error";
            }
            finally
            {
                job.Finished = DateTime.UtcNow;
                foreach (var p in job.Pages) if (p.Status == "pending") p.Status = "cancelled";
            }
        }

        /// <summary>Word căn chỉnh theo kiểu văn bản kieu (id kiểu hoặc «tu_dong»).</summary>
        public static string BuildNd30(OcrJob job, string path, string kieu = KieuStore.MacDinh, bool nested = true)
        {
            var pages = job.Pages.Where(p => (p.Status == "done" || p.Status == "cancelled") && p.Text.Trim().Length > 0)
                .Select(p => new PageInput(MarkedText(p), p.Layout));
            return Nd30Docx.Build(pages, path, kieu, nested);
        }
    }
}
