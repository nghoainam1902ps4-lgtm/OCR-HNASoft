using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;

namespace HnaVB.KhoiDong
{
    /// <summary>Khai báo add-in với Word cho người dùng hiện tại, trỏ thẳng vào thư mục đang chứa HNA-VanBan.exe. Không chép tệp, không cần quyền quản trị;
    /// chỉ ghi và xóa các khóa của chính add-in.</summary>
    static class DangKy
    {
        const string ClsAddin = "{2767BC02-F68C-4A6B-AD04-AB4E36B94231}", ClsPane = "{1B9A6C97-EFCB-4AED-8324-BD4D650831FE}";
        const string ProgId = "HnaVB.AddIn", PaneProgId = "HnaVB.Addin.TaskPaneControl", Lop = @"Software\Classes", Lop32 = @"Software\Classes\Wow6432Node";
        const string KhoaAddin = @"Software\Microsoft\Office\Word\Addins\" + ProgId;
        static readonly string[] Words = { "14.0", "15.0", "16.0" };          // Word 2010, 2013, 2016 trở lên

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool DeleteFile(string path);

        public static bool CoNet48()
        {
            using (var k = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full"))
                return k != null && Convert.ToInt32(k.GetValue("Release") ?? 0) >= 528040;
        }

        static Dictionary<string, string> BoNap()
        {
            // mỗi bản Word nạp bộ nạp cùng số bit; khóa của Word 32-bit trên Windows 64-bit nằm dưới Wow6432Node
            return Environment.Is64BitOperatingSystem ? new Dictionary<string, string> { { Lop, "HnaVB.Loader64.dll" }, { Lop32, "HnaVB.Loader32.dll" } }
                                                      : new Dictionary<string, string> { { Lop, "HnaVB.Loader32.dll" } };
        }

        static string Doc(string khoa, string ten) { using (var k = Registry.CurrentUser.OpenSubKey(khoa)) return k == null ? null : Convert.ToString(k.GetValue(ten)); }
        static void Ghi(string khoa, string ten, object giaTri) { using (var k = Registry.CurrentUser.CreateSubKey(khoa)) k.SetValue(ten, giaTri); }

        /// <summary>Thư mục add-in mà Word đang được khai báo; null: chưa bật.</summary>
        public static string DangBat()
        {
            string dll = Doc(Lop + @"\CLSID\" + ClsAddin + @"\InprocServer32", "");
            if (string.IsNullOrEmpty(dll) || Doc(KhoaAddin, "LoadBehavior") == null) return null;
            string dir = Path.GetDirectoryName(dll);
            return string.Equals(Path.GetFileName(dir), "Thu_vien", StringComparison.OrdinalIgnoreCase) ? Path.GetDirectoryName(dir) : dir;
        }

        /// <summary>Khai báo còn đủ cho thư mục này (đúng đường dẫn cả hai bộ nạp, Word chưa tự tắt và chưa chặn add-in).</summary>
        public static bool Du(string dir)
        {
            foreach (var b in BoNap())
                if (!string.Equals(Doc(b.Key + @"\CLSID\" + ClsAddin + @"\InprocServer32", ""), Path.Combine(dir, "Thu_vien", b.Value), StringComparison.OrdinalIgnoreCase)) return false;
            return Doc(KhoaAddin, "LoadBehavior") == "3" && !BiChan(false);
        }

        /// <summary>Word đang chặn chính add-in này: mục của nó trong Resiliency\DisabledItems, có sau một lần Word sập mà người dùng đồng ý tắt add-in
        /// (LoadBehavior vẫn là 3 nhưng Word không nạp). bo: bỏ các mục chặn đó, mục của add-in khác giữ nguyên.</summary>
        static bool BiChan(bool bo)
        {
            bool co = false;
            foreach (var v in Words)
                using (var k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\" + v + @"\Word\Resiliency\DisabledItems", bo))
                    if (k != null)
                        foreach (var n in k.GetValueNames())
                            if (k.GetValue(n) is byte[] b && Encoding.Unicode.GetString(b).IndexOf("HnaVB.Loader", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                co = true;
                                if (bo) k.DeleteValue(n);
                            }
            return co;
        }

        public static void Bat(string dir)
        {
            if (!CoNet48()) throw new InvalidOperationException("Máy chưa có .NET Framework 4.8. Hãy nhờ quản trị cài từ Windows Update.");
            foreach (var b in BoNap()) if (!File.Exists(Path.Combine(dir, "Thu_vien", b.Value))) throw new FileNotFoundException("Thiếu tệp trong thư mục Thu_vien. Hãy giải nén lại cả thư mục, không chạy thẳng trong tệp .zip.");
            if (OMang(dir)) throw new InvalidOperationException("Thư mục đang nằm trên ổ mạng, Word không nạp add-in từ đó. Hãy chép cả thư mục về ổ đĩa của máy rồi bật lại.");
            BoDauTai(dir);
            foreach (var b in BoNap())
                foreach (var c in new[] { new[] { ClsAddin, ProgId, "HnaVB.Addin.Connect" }, new[] { ClsPane, PaneProgId, PaneProgId } })
                {
                    string k = b.Key + @"\CLSID\" + c[0];
                    Registry.CurrentUser.DeleteSubKeyTree(k, false);
                    Ghi(k, "", c[2]);
                    Ghi(k + @"\InprocServer32", "", Path.Combine(dir, "Thu_vien", b.Value));
                    Ghi(k + @"\InprocServer32", "ThreadingModel", "Both");
                    Ghi(k + @"\ProgId", "", c[1]);
                    Ghi(b.Key + "\\" + c[1], "", c[2]);
                    Ghi(b.Key + "\\" + c[1] + @"\CLSID", "", c[0]);
                }
            Ghi(KhoaAddin, "FriendlyName", "HNA Văn bản");
            Ghi(KhoaAddin, "Description", "Chuẩn hóa thể thức văn bản và kiểm tra chính tả tiếng Việt - HNA Soft");
            Ghi(KhoaAddin, "LoadBehavior", 3);
            Ghi(KhoaAddin, "CommandLineSafe", 0);
            BiChan(true);
            foreach (var v in Words)
            {
                string word = @"Software\Microsoft\Office\" + v + @"\Word";
                // như bấm «Always enable this add-in»: Word 2013 trở lên hay tự tắt add-in khởi động quá 1 giây
                if (v != "14.0" && Registry.CurrentUser.OpenSubKey(word) != null) Ghi(word + @"\Resiliency\DoNotDisableAddinList", ProgId, 1);
            }
        }

        public static void Tat()
        {
            foreach (var g in new[] { Lop, Lop32 })
                foreach (var k in new[] { @"CLSID\" + ClsAddin, @"CLSID\" + ClsPane, ProgId, PaneProgId }) Registry.CurrentUser.DeleteSubKeyTree(g + "\\" + k, false);
            Registry.CurrentUser.DeleteSubKeyTree(KhoaAddin, false);
            foreach (var v in Words)
                using (var k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\" + v + @"\Word\Resiliency\DoNotDisableAddinList", true))
                    if (k != null) k.DeleteValue(ProgId, false);
        }

        static bool OMang(string dir)
        {
            if (dir.StartsWith(@"\\")) return true;
            try { return new DriveInfo(Path.GetPathRoot(dir)).DriveType == DriveType.Network; } catch (ArgumentException) { return false; }
        }

        /// <summary>Gói .zip tải từ mạng: mọi tệp giải nén mang dấu «tải từ Internet», .NET không nạp DLL có dấu này. Chỉ bỏ dấu của tệp trong thư mục add-in.</summary>
        static void BoDauTai(string dir)
        {
            foreach (var m in new[] { "Thu_vien", "OCR", "templates", "docs" })
            {
                string d = Path.Combine(dir, m);
                if (Directory.Exists(d)) foreach (var f in Directory.EnumerateFiles(d, "*", SearchOption.AllDirectories)) DeleteFile(f + ":Zone.Identifier");
            }
        }
    }
}
