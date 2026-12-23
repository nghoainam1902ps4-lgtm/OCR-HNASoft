using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

namespace OcrTiengViet.App
{
    /// <summary>App OCR mở từ add-in Word «HNA Văn bản» (OCR-TiengViet.exe --word). Hai bên nói chuyện bằng JSON từng dòng:
    /// app -> Word (stdout): {"lenh": "tai_lieu_moi" | "chen", "tep": đường dẫn .docx tạm, "ten": tên gợi ý};
    /// Word -> app (stdin): {"lenh": "hien"} đưa cửa sổ lên trước, {"lenh": "ket_qua", "loi": ""}. Word đóng (hết stdin) thì app vẫn
    /// chạy tiếp như app OCR thường.</summary>
    static class WordLink
    {
        static StreamWriter output;
        static readonly object Lock = new object();

        public static bool Active { get; private set; }
        /// <summary>Gọi từ luồng nền.</summary>
        public static event Action Show, Closed;
        public static event Action<string> Result;

        [DllImport("user32.dll")] static extern bool AllowSetForegroundWindow(int pid);

        public static void Start()
        {
            output = new StreamWriter(Console.OpenStandardOutput(), new UTF8Encoding(false)) { AutoFlush = true };
            Active = true;
            new Thread(Read) { IsBackground = true, Name = "Word" }.Start();
        }

        static void Read()
        {
            try
            {
                using (var input = new StreamReader(Console.OpenStandardInput(), new UTF8Encoding(false)))
                {
                    string line;
                    while ((line = input.ReadLine()) != null)
                    {
                        Dictionary<string, object> msg;
                        try { msg = Json.Parse(line.Trim('\uFEFF', ' ')) as Dictionary<string, object>; } catch (Exception) { continue; }
                        string cmd = Json.Str(msg, "lenh");
                        if (cmd == "hien" && Show != null) Show();
                        else if (cmd == "ket_qua" && Result != null) Result(Json.Str(msg, "loi"));
                    }
                }
            }
            catch (IOException) { }
            Active = false;
            if (Closed != null) Closed();
        }

        /// <summary>Đường dẫn tệp tạm để giao cho Word (Word mở xong thì add-in xóa).</summary>
        public static string TempFile(string name)
        {
            string dir = Path.Combine(OcrTemp.Root, "word_" + Guid.NewGuid().ToString("N").Substring(0, 8));
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, name + ".docx");
        }

        /// <summary>Xoá tệp tạm của TempFile (cả thư mục word_… của nó) khi không giao được cho Word.</summary>
        public static void Discard(string path) { OcrTemp.Remove(Path.GetDirectoryName(path)); }

        /// <summary>Giao tệp cho Word; false nếu Word đã đóng.</summary>
        public static bool Send(string command, string path, string name)
        {
            lock (Lock)
            {
                if (!Active) return false;
                try
                {
                    AllowSetForegroundWindow(-1);                      // cho Word tự lên trước khi mở xong
                    output.WriteLine(Json.Serialize(new Dictionary<string, object> { { "lenh", command }, { "tep", path }, { "ten", name } }));
                    return true;
                }
                catch (IOException) { Active = false; return false; }
            }
        }
    }
}
