using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Office.Interop.Word;

namespace HnaVB.WordEngine.Interop
{
	/// <summary>Mã cửa sổ (HWND) của một cửa sổ Word. Window.Hwnd chỉ có từ Word 2013: gọi trên Word 2010 là nhảy vào địa
	/// chỉ ngoài bảng hàm COM và làm SẬP Word (try/catch không bắt được) – mọi nơi phải lấy mã cửa sổ qua lớp này.</summary>
	public static class WordWindow
	{
		private delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);

		[DllImport("user32.dll")]
		private static extern bool EnumWindows(EnumProc callback, IntPtr lParam);

		[DllImport("user32.dll")]
		private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

		[DllImport("user32.dll")]
		private static extern bool IsWindowVisible(IntPtr hWnd);

		[DllImport("user32.dll", CharSet = CharSet.Unicode)]
		private static extern int GetClassName(IntPtr hWnd, StringBuilder text, int max);

		[DllImport("user32.dll", CharSet = CharSet.Unicode)]
		private static extern int GetWindowText(IntPtr hWnd, StringBuilder text, int max);

		private static int _major;

		/// <summary>Số phiên bản Word đang chạy: 14 = 2010, 15 = 2013, 16 = 2016 trở lên.</summary>
		public static int MajorVersion(Application app)
		{
			if (_major == 0 && app != null)
			{
				int.TryParse((app.Version ?? "").Split('.')[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out _major);
			}
			return _major;
		}

		/// <summary>0 nếu không xác định được.</summary>
		public static int Hwnd(Window window)
		{
			if (window == null)
			{
				return 0;
			}
			return (MajorVersion(window.Application) >= 15) ? NativeHwnd(window) : FindByTitle(window);
		}

		// tách riêng để trên Word 2010 lời gọi này không bao giờ được chạy tới
		[MethodImpl(MethodImplOptions.NoInlining)]
		private static int NativeHwnd(Window window)
		{
			return window.Hwnd;
		}

		/// <summary>Word 2010: mỗi tài liệu một cửa sổ lớp OpusApp, tiêu đề bắt đầu bằng Window.Caption. EnumWindows liệt kê
		/// theo thứ tự từ trên xuống, nên cửa sổ đang dùng đứng trước khi trùng tiêu đề.</summary>
		private static int FindByTitle(Window window)
		{
			uint pid = (uint)Process.GetCurrentProcess().Id;
			List<KeyValuePair<IntPtr, string>> found = new List<KeyValuePair<IntPtr, string>>();
			EnumWindows(delegate(IntPtr hWnd, IntPtr lParam)
			{
				GetWindowThreadProcessId(hWnd, out var owner);
				if (owner == pid && IsWindowVisible(hWnd))
				{
					StringBuilder text = new StringBuilder(512);
					GetClassName(hWnd, text, text.Capacity);
					if (text.ToString() == "OpusApp")
					{
						text.Length = 0;
						GetWindowText(hWnd, text, text.Capacity);
						found.Add(new KeyValuePair<IntPtr, string>(hWnd, text.ToString()));
					}
				}
				return true;
			}, IntPtr.Zero);
			if (found.Count == 0)
			{
				return 0;
			}
			if (found.Count > 1)
			{
				string caption = window.Caption ?? "";
				// tiêu đề dài nhất khớp trước: «Document1» không nhận nhầm cửa sổ của «Document12»
				foreach (KeyValuePair<IntPtr, string> item in found)
				{
					if (caption.Length > 0 && item.Value.StartsWith(caption, StringComparison.CurrentCultureIgnoreCase) && (item.Value.Length == caption.Length || !char.IsLetterOrDigit(item.Value[caption.Length])))
					{
						return item.Key.ToInt32();
					}
				}
			}
			return found[0].Key.ToInt32();
		}
	}
}
