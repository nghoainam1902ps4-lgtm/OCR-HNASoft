using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;

namespace OcrTiengViet.KieuUI
{
    /// <summary>Sao chép chữ vào bộ nhớ tạm bằng hàm của Windows, dùng chung cho app OCR và add-in Word. Clipboard.SetText của .NET chép
    /// xong còn gọi OleFlushClipboard; chương trình khác (điều khiển từ xa, quản lý bộ nhớ tạm …) đọc chen vào lúc đó là nó báo lỗi dù
    /// chữ đã chép được.</summary>
    static class BoNhoTam
    {
        [DllImport("user32.dll", SetLastError = true)] static extern bool OpenClipboard(IntPtr owner);
        [DllImport("user32.dll")] static extern bool CloseClipboard();
        [DllImport("user32.dll")] static extern bool EmptyClipboard();
        [DllImport("user32.dll")] static extern IntPtr SetClipboardData(uint format, IntPtr data);
        [DllImport("user32.dll")] static extern IntPtr GetOpenClipboardWindow();
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out int pid);
        [DllImport("kernel32.dll")] static extern IntPtr GlobalAlloc(uint flags, UIntPtr size);
        [DllImport("kernel32.dll")] static extern IntPtr GlobalLock(IntPtr data);
        [DllImport("kernel32.dll")] static extern bool GlobalUnlock(IntPtr data);
        [DllImport("kernel32.dll")] static extern IntPtr GlobalFree(IntPtr data);
        const uint UnicodeText = 13, Moveable = 2;

        /// <summary>null: đã chép; không thì lời báo cho người dùng. Bộ nhớ tạm đang bị chương trình khác giữ thì thử lại tới 2 giây.</summary>
        public static string Chep(string text)
        {
            text = text.Replace("\r\n", "\n").Replace("\n", "\r\n");
            string who = "";
            for (int i = 0; i < 40; i++)
            {
                if (OpenClipboard(IntPtr.Zero))
                {
                    try { return Write(text) ? null : "Không chép được vào bộ nhớ tạm. Hãy thử lại."; }
                    finally { CloseClipboard(); }
                }
                string holder = Holder();
                if (holder.Length > 0) who = holder;
                Thread.Sleep(50);
            }
            return "Chưa sao chép được: bộ nhớ tạm đang bị " + (who.Length > 0 ? "«" + who + "»" : "chương trình khác") + " sử dụng. Đợi vài giây rồi bấm lại.";
        }

        static bool Write(string text)
        {
            int bytes = (text.Length + 1) * 2;
            IntPtr data = GlobalAlloc(Moveable, (UIntPtr)(uint)bytes);
            if (data == IntPtr.Zero) return false;
            IntPtr p = GlobalLock(data);
            if (p != IntPtr.Zero)
            {
                Marshal.Copy((text + "\0").ToCharArray(), 0, p, text.Length + 1);
                GlobalUnlock(data);
                if (EmptyClipboard() && SetClipboardData(UnicodeText, data) != IntPtr.Zero) return true;       // từ đây vùng nhớ là của Windows
            }
            GlobalFree(data);
            return false;
        }

        static string Holder()
        {
            try
            {
                int pid;
                IntPtr w = GetOpenClipboardWindow();
                if (w == IntPtr.Zero || GetWindowThreadProcessId(w, out pid) == 0) return "";
                using (var p = Process.GetProcessById(pid)) return p.ProcessName;
            }
            catch (Exception) { return ""; }
        }
    }
}
