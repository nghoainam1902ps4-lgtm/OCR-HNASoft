using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;

namespace HnaVB.KhoiDong
{
    sealed class BanWord
    {
        public string Tep; public int So; public bool Bit64;
        public string Ten { get { return (So == 14 ? "Word 2010" : So == 15 ? "Word 2013" : So == 12 ? "Word 2007" : So >= 16 ? "Word 2016 trở lên" : "Word " + So) + (Bit64 ? " (64-bit)" : " (32-bit)"); } }
        public bool DungDuoc { get { return So >= 14; } }
        public override string ToString() { return Ten + " – " + Path.GetDirectoryName(Tep); }
    }

    /// <summary>Tự tìm các bản Word trên máy: khai báo của Office, App Paths, COM, thư mục quen thuộc, Word đang chạy và tệp người dùng từng chỉ.</summary>
    static class TimWord
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] static extern uint GetLongPathName(string ngan, StringBuilder dai, uint n);
        [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)] static extern uint AssocQueryString(uint co, uint loai, string duoi, string them, StringBuilder ra, ref uint n);

        static string TepNho { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "HnaVB", "word.txt"); } }

        /// <summary>Tệp Word người dùng đã chọn; null: chưa chọn.</summary>
        static string DaNho() { try { return File.Exists(TepNho) ? File.ReadAllText(TepNho).Trim() : null; } catch (IOException) { return null; } }

        public static void Nho(string tep)
        {
            try { Directory.CreateDirectory(Path.GetDirectoryName(TepNho)); File.WriteAllText(TepNho, tep); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }

        /// <summary>Các bản tìm thấy, bản nên dùng đứng đầu: bản đã chọn lần trước, bản đang mở tệp .docx, rồi bản mới nhất.</summary>
        public static List<BanWord> TatCa()
        {
            string ep = Environment.GetEnvironmentVariable("HNA_WORD");          // thử nghiệm / quản trị: danh sách đường dẫn, cách nhau dấu |
            var tep = ep != null ? ep.Split('|').ToList() : DaNho() is string nho ? new[] { nho }.Concat(Nguon()).ToList() : Nguon().ToList();
            var ds = new List<BanWord>();
            foreach (var t in tep)
            {
                var b = Doc(t);
                if (b != null && !ds.Any(x => string.Equals(x.Tep, b.Tep, StringComparison.OrdinalIgnoreCase))) ds.Add(b);
            }
            string chon = Chuan(DaNho()), docx = ep != null ? null : Chuan(MoDocx());
            return ds.OrderByDescending(b => b.DungDuoc).ThenByDescending(b => Cung(b.Tep, chon)).ThenByDescending(b => Cung(b.Tep, docx)).ThenByDescending(b => b.So).ToList();
        }

        static bool Cung(string a, string b) { return b != null && string.Equals(a, b, StringComparison.OrdinalIgnoreCase); }

        static string Chuan(string tep)
        {
            if (string.IsNullOrWhiteSpace(tep)) return null;
            tep = tep.Trim().Trim('"');
            int i = tep.IndexOf(".exe", StringComparison.OrdinalIgnoreCase); if (i > 0) tep = tep.Substring(0, i + 4).TrimStart('"');
            var dai = new StringBuilder(1000);          // khai báo của Office hay dùng tên ngắn C:\PROGRA~1
            return GetLongPathName(tep, dai, 1000) > 0 ? dai.ToString() : tep;
        }

        public static BanWord Doc(string tep)
        {
            try
            {
                tep = Chuan(tep);
                if (tep == null || !File.Exists(tep) || !Path.GetFileName(tep).Equals("WINWORD.EXE", StringComparison.OrdinalIgnoreCase)) return null;
                var b = new BanWord { Tep = tep, So = FileVersionInfo.GetVersionInfo(tep).FileMajorPart };
                using (var r = new BinaryReader(File.Open(tep, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)))
                {
                    r.BaseStream.Position = 0x3C; r.BaseStream.Position = r.ReadInt32() + 4;
                    ushort may = r.ReadUInt16(); b.Bit64 = may == 0x8664 || may == 0xAA64;
                }
                return b;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is ArgumentException || ex is NotSupportedException) { return null; }
        }

        static string MoDocx()
        {
            uint n = 1000; var s = new StringBuilder(1000);
            return AssocQueryString(0, 2, ".docx", "open", s, ref n) == 0 ? s.ToString() : null;
        }

        static IEnumerable<string> Nguon()
        {
            var ds = new List<string>();
            foreach (var goc in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
                foreach (var nhin in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                    try
                    {
                        using (var k = RegistryKey.OpenBaseKey(goc, nhin))
                        {
                            Func<string, string, string> doc = (khoa, ten) => { using (var c = k.OpenSubKey(khoa)) return c == null ? null : c.GetValue(ten) as string; };
                            ds.Add(doc(@"Software\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe", ""));
                            for (int v = 20; v >= 12; v--)
                            {
                                string p = doc(@"Software\Microsoft\Office\" + v + @".0\Word\InstallRoot", "Path");
                                if (!string.IsNullOrEmpty(p)) ds.Add(Path.Combine(p, "WINWORD.EXE"));
                            }
                            string c2r = doc(@"Software\Microsoft\Office\ClickToRun\Configuration", "InstallationPath");
                            if (!string.IsNullOrEmpty(c2r)) for (int v = 20; v >= 15; v--) ds.Add(Path.Combine(c2r, "root", "Office" + v, "WINWORD.EXE"));
                            ds.Add(doc(@"Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32", ""));
                        }
                    }
                    catch (Exception ex) when (ex is UnauthorizedAccessException || ex is System.Security.SecurityException || ex is IOException || ex is ArgumentException) { }
            foreach (var pf in new[] { Environment.GetEnvironmentVariable("ProgramW6432"), Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86) }.Where(x => !string.IsNullOrEmpty(x)).Distinct())
                try
                {
                    foreach (var d in Directory.GetDirectories(pf, "Microsoft Office*"))
                        for (int v = 20; v >= 12; v--) { ds.Add(Path.Combine(d, "Office" + v, "WINWORD.EXE")); ds.Add(Path.Combine(d, "root", "Office" + v, "WINWORD.EXE")); }
                }
                catch (Exception ex) when (ex is UnauthorizedAccessException || ex is IOException) { }
            foreach (var p in Process.GetProcessesByName("WINWORD")) try { ds.Add(p.MainModule.FileName); } catch (System.ComponentModel.Win32Exception) { } catch (InvalidOperationException) { }
            return ds.Where(x => !string.IsNullOrEmpty(x));
        }
    }
}
