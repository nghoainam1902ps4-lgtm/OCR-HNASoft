using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;

namespace HnaVB.KhoiDong
{
    /// <summary>Gỡ add-in: bỏ khai báo với Word, và nếu người dùng chọn thì đưa thư mục add-in, cấu hình riêng vào Thùng rác.</summary>
    static class GoBo
    {
        /// <summary>Những mục do gói add-in đặt ra; tệp khác người dùng để chung thư mục không bị đụng tới.</summary>
        static readonly string[] Muc = { "Thu_vien", "OCR", "templates", "SpellCheck", "docs", "licenses" };

        public static string DuLieu { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "HnaVB"); } }

        /// <summary>Chương trình đang giữ tệp trong thư mục add-in; null: xóa được.</summary>
        public static string DangGiu(string dir)
        {
            int phien = Process.GetCurrentProcess().SessionId;
            if (Process.GetProcessesByName("WINWORD").Any(p => p.SessionId == phien)) return "Word đang mở. Hãy lưu tài liệu, đóng hết cửa sổ Word rồi bấm lại.";
            foreach (var p in Process.GetProcessesByName("OCR-TiengViet").Concat(Process.GetProcessesByName("HnaVB.ChinhTa")))
                try { if (p.MainModule.FileName.StartsWith(dir + "\\", StringComparison.OrdinalIgnoreCase)) return "Cửa sổ OCR của add-in đang mở. Hãy đóng lại rồi bấm lại."; }
                catch (Win32Exception) { } catch (InvalidOperationException) { }
            return null;
        }

        public static void Go(string dir, bool xoaThuMuc, bool xoaDuLieu)
        {
            string giu = xoaThuMuc || xoaDuLieu ? DangGiu(dir) : null;
            if (giu != null) throw new InvalidOperationException(giu);
            DangKy.Tat();
            if (xoaDuLieu && Directory.Exists(DuLieu)) ThungRac(DuLieu);
            if (!xoaThuMuc) return;
            Environment.CurrentDirectory = Path.GetTempPath();          // mở bằng Explorer thì thư mục làm việc là chính thư mục này
            foreach (var m in Muc) if (Directory.Exists(Path.Combine(dir, m))) ThungRac(Path.Combine(dir, m));
            // Chương trình đang chạy không tự xóa được mình: một bản sao ở thư mục tạm chờ cửa sổ này đóng rồi xóa nốt.
            string ban = Assembly.GetExecutingAssembly().Location, tam = Path.Combine(Path.GetTempPath(), TenTam + Guid.NewGuid().ToString("N").Substring(0, 8) + ".exe");
            try
            {
                File.Copy(ban, tam);
                Process.Start(new ProcessStartInfo(tam, "/don " + Process.GetCurrentProcess().Id + " \"" + ban + "\"") { UseShellExecute = false, WorkingDirectory = Path.GetTempPath() });
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is Win32Exception) { ConLai = ban; }
        }

        const string TenTam = "HNA-VanBan-don-";

        /// <summary>Tệp .exe không tự xóa được (máy chặn chạy chương trình ở thư mục tạm); null: không còn gì.</summary>
        public static string ConLai { get; private set; }

        /// <summary>Phần chạy trong bản sao: chờ cửa sổ chính đóng, đưa tệp .exe vào Thùng rác và bỏ thư mục nếu đã trống.</summary>
        public static void Don(int pid, string ban)
        {
            if (!Path.GetFileName(Assembly.GetExecutingAssembly().Location).StartsWith(TenTam, StringComparison.OrdinalIgnoreCase) || !Path.GetFileName(ban).EndsWith(".exe", StringComparison.OrdinalIgnoreCase)) return;
            try { using (var p = Process.GetProcessById(pid)) p.WaitForExit(); } catch (ArgumentException) { }
            System.Threading.Thread.Sleep(500);
            if (Directory.Exists(Path.Combine(Path.GetDirectoryName(ban), "Thu_vien"))) return;          // vừa giải nén lại vào đây
            ThungRac(ban);
            string dir = Path.GetDirectoryName(ban);
            if (!Directory.EnumerateFileSystemEntries(dir).Any()) Directory.Delete(dir);
        }

        public static void XoaBanTam()
        {
            foreach (var f in Directory.GetFiles(Path.GetTempPath(), TenTam + "*.exe")) try { File.Delete(f); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        struct SHFILEOPSTRUCT { public IntPtr hwnd; public uint wFunc; public string pFrom; public string pTo; public ushort fFlags; public bool fAnyOperationsAborted; public IntPtr hNameMappings; public string lpszProgressTitle; }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)] static extern int SHFileOperation(ref SHFILEOPSTRUCT op);

        static void ThungRac(string duong)
        {
            var op = new SHFILEOPSTRUCT { wFunc = 3, pFrom = duong + "\0\0", fFlags = 0x40 | 0x10 | 0x4 | 0x400 };          // xóa vào Thùng rác, không hỏi, không hiện lỗi
            int ma = SHFileOperation(ref op);
            if (ma != 0 || op.fAnyOperationsAborted || Directory.Exists(duong) || File.Exists(duong)) throw new IOException("Không xóa được " + duong + ". Có chương trình khác đang dùng; hãy đóng lại rồi bấm «Gỡ» lần nữa.");
        }
    }
}
