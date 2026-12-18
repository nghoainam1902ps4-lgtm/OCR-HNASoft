using System;
using System.IO;
using System.Runtime.InteropServices;

namespace OcrTiengViet
{
    /// <summary>Thư viện DLL của app nằm trong thư mục con Thu_vien (cho thư mục app gọn): DLL .NET tìm qua
    /// &lt;probing privatePath="Thu_vien"/&gt; trong OCR-TiengViet.exe.config; DLL gốc (onnxruntime, pdfium, Visual C++)
    /// tìm qua SetDllDirectory – gọi Ensure() trước lần dùng đầu tiên. Không có thư mục Thu_vien thì tìm cạnh exe như cũ.</summary>
    public static class NativeLibs
    {
        public const string Folder = "Thu_vien";
        static readonly object Lock = new object();
        static bool done;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool SetDllDirectory(string path);

        /// <summary>Thư mục chứa DLL: BaseDir\Thu_vien nếu có, không thì BaseDir.</summary>
        public static string Dir
        {
            get
            {
                string d = Path.Combine(TesseractEngine.BaseDir, Folder);
                return Directory.Exists(d) ? d : TesseractEngine.BaseDir;
            }
        }

        public static string PathOf(string dll) { return Path.Combine(Dir, dll); }

        public static void Ensure()
        {
            lock (Lock)
            {
                if (done) return;
                done = true;
                string d = Path.Combine(TesseractEngine.BaseDir, Folder);
                if (Directory.Exists(d)) SetDllDirectory(d);
            }
        }
    }
}
