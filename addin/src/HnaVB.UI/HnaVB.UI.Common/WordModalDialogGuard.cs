using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

namespace HnaVB.UI.Common;

public static class WordModalDialogGuard
{
	private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

	private struct RECT
	{
		public int Left;

		public int Top;

		public int Right;

		public int Bottom;
	}

	private struct GUITHREADINFO
	{
		public int cbSize;

		public uint flags;

		public IntPtr hwndActive;

		public IntPtr hwndFocus;

		public IntPtr hwndCapture;

		public IntPtr hwndMenuOwner;

		public IntPtr hwndMoveSize;

		public IntPtr hwndCaret;

		public RECT rcCaret;
	}

	private static readonly uint CurrentProcessId = InitCurrentProcessId();

	private const uint GA_ROOT = 2u;

	private const uint GW_OWNER = 4u;

	private const uint GW_ENABLEDPOPUP = 6u;

	private const int GWL_EXSTYLE = -20;

	private const int WS_EX_TOOLWINDOW = 128;

	private const uint GUI_INMOVESIZE = 2u;

	private const uint GUI_INMENUMODE = 4u;

	private const uint GUI_SYSTEMMENUMODE = 8u;

	private const uint GUI_POPUPMENUMODE = 16u;

	private const uint GUI_BLOCKING_FLAGS = 30u;

	private static uint InitCurrentProcessId()
	{
		try
		{
			using Process process = Process.GetCurrentProcess();
			return (uint)process.Id;
		}
		catch
		{
			return 0u;
		}
	}

	[DllImport("user32.dll")]
	private static extern IntPtr GetForegroundWindow();

	[DllImport("user32.dll")]
	private static extern IntPtr GetAncestor(IntPtr hwnd, uint gaFlags);

	[DllImport("user32.dll")]
	private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

	[DllImport("user32.dll")]
	[return: MarshalAs(UnmanagedType.Bool)]
	private static extern bool IsWindowVisible(IntPtr hWnd);

	[DllImport("user32.dll")]
	[return: MarshalAs(UnmanagedType.Bool)]
	private static extern bool IsWindowEnabled(IntPtr hWnd);

	[DllImport("user32.dll")]
	private static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

	[DllImport("user32.dll", CharSet = CharSet.Auto)]
	private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

	[DllImport("user32.dll", CharSet = CharSet.Auto)]
	private static extern int GetWindowTextLength(IntPtr hWnd);

	[DllImport("user32.dll")]
	private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

	[DllImport("user32.dll", EntryPoint = "GetWindowLong")]
	private static extern int GetWindowLong32(IntPtr hWnd, int nIndex);

	[DllImport("user32.dll")]
	private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

	[DllImport("user32.dll")]
	private static extern bool EnumThreadWindows(uint dwThreadId, EnumWindowsProc lpfn, IntPtr lParam);

	[DllImport("user32.dll")]
	[return: MarshalAs(UnmanagedType.Bool)]
	private static extern bool GetGUIThreadInfo(uint idThread, ref GUITHREADINFO lpgui);

	[DllImport("kernel32.dll")]
	private static extern uint GetCurrentThreadId();

	public static string GetWindowClassName(IntPtr hWnd)
	{
		if (hWnd == IntPtr.Zero)
		{
			return string.Empty;
		}
		try
		{
			StringBuilder stringBuilder = new StringBuilder(96);
			GetClassName(hWnd, stringBuilder, stringBuilder.Capacity);
			return stringBuilder.ToString();
		}
		catch
		{
			return string.Empty;
		}
	}

	public static bool IsKnownDialogOrPopupClass(string clsName)
	{
		if (string.IsNullOrEmpty(clsName))
		{
			return false;
		}
		if (clsName.StartsWith("bosa_sdm_", StringComparison.OrdinalIgnoreCase))
		{
			return true;
		}
		if (clsName.Equals("NUIDialog", StringComparison.OrdinalIgnoreCase) || clsName.Equals("#32770", StringComparison.Ordinal) || clsName.Equals("#32768", StringComparison.Ordinal) || clsName.Equals("ComboLBox", StringComparison.OrdinalIgnoreCase) || clsName.Equals("OAlert", StringComparison.OrdinalIgnoreCase) || clsName.Equals("wndclass_desked_gsk", StringComparison.OrdinalIgnoreCase))
		{
			return true;
		}
		if (clsName.IndexOf("Net UI Tool Window", StringComparison.OrdinalIgnoreCase) >= 0 || clsName.IndexOf("NetUIToolWindow", StringComparison.OrdinalIgnoreCase) >= 0 || clsName.IndexOf("MsoCommandBarPopup", StringComparison.OrdinalIgnoreCase) >= 0 || clsName.IndexOf("MSO_Balloons", StringComparison.OrdinalIgnoreCase) >= 0 || clsName.IndexOf("OfficeTooltip", StringComparison.OrdinalIgnoreCase) >= 0)
		{
			return true;
		}
		return false;
	}

	public static IntPtr GetActiveWordOpusHwnd(uint targetPid = 0u)
	{
		uint pid = ((targetPid != 0) ? targetPid : CurrentProcessId);
		if (pid == 0)
		{
			return IntPtr.Zero;
		}
		try
		{
			IntPtr foregroundWindow = GetForegroundWindow();
			if (foregroundWindow != IntPtr.Zero)
			{
				GetWindowThreadProcessId(foregroundWindow, out var lpdwProcessId);
				if (lpdwProcessId == pid)
				{
					IntPtr intPtr = GetAncestor(foregroundWindow, 2u);
					if (intPtr == IntPtr.Zero)
					{
						intPtr = foregroundWindow;
					}
					if (GetWindowClassName(intPtr).Equals("OpusApp", StringComparison.Ordinal))
					{
						return intPtr;
					}
				}
			}
			IntPtr firstEnabled = IntPtr.Zero;
			IntPtr firstVisible = IntPtr.Zero;
			EnumWindows(delegate(IntPtr hWnd, IntPtr lParam)
			{
				if (!IsWindowVisible(hWnd))
				{
					return true;
				}
				GetWindowThreadProcessId(hWnd, out var lpdwProcessId2);
				if (lpdwProcessId2 != pid)
				{
					return true;
				}
				if (GetWindowClassName(hWnd).Equals("OpusApp", StringComparison.Ordinal))
				{
					if (firstVisible == IntPtr.Zero)
					{
						firstVisible = hWnd;
					}
					if (IsWindowEnabled(hWnd))
					{
						firstEnabled = hWnd;
						return false;
					}
				}
				return true;
			}, IntPtr.Zero);
			return (firstEnabled != IntPtr.Zero) ? firstEnabled : firstVisible;
		}
		catch
		{
			return IntPtr.Zero;
		}
	}

	public static bool IsWordModalDialogOrMenuOpen(IntPtr excludeHwnd = default(IntPtr), IntPtr targetWordHwnd = default(IntPtr), uint targetPid = 0u)
	{
		uint pid = ((targetPid != 0) ? targetPid : CurrentProcessId);
		if (pid == 0)
		{
			return false;
		}
		try
		{
			IntPtr foregroundWindow = GetForegroundWindow();
			if (foregroundWindow != IntPtr.Zero && foregroundWindow != excludeHwnd)
			{
				GetWindowThreadProcessId(foregroundWindow, out var lpdwProcessId);
				if (lpdwProcessId == pid)
				{
					IntPtr intPtr = GetAncestor(foregroundWindow, 2u);
					if (intPtr == IntPtr.Zero)
					{
						intPtr = foregroundWindow;
					}
					if (intPtr != excludeHwnd && IsKnownDialogOrPopupClass(GetWindowClassName(intPtr)))
					{
						return true;
					}
				}
			}
			bool anyOpusDisabled = false;
			uint wordTid = 0u;
			if (targetWordHwnd != IntPtr.Zero)
			{
				if (!IsWindowEnabled(targetWordHwnd))
				{
					return true;
				}
				IntPtr window = GetWindow(targetWordHwnd, 6u);
				if (window != IntPtr.Zero && window != excludeHwnd)
				{
					return true;
				}
				wordTid = GetWindowThreadProcessId(targetWordHwnd, out var _);
			}
			EnumWindows(delegate(IntPtr hWnd, IntPtr lParam)
			{
				if (!IsWindowVisible(hWnd))
				{
					return true;
				}
				uint lpdwProcessId3;
				uint windowThreadProcessId = GetWindowThreadProcessId(hWnd, out lpdwProcessId3);
				if (lpdwProcessId3 != pid)
				{
					return true;
				}
				if (GetWindowClassName(hWnd).Equals("OpusApp", StringComparison.Ordinal))
				{
					if (wordTid == 0)
					{
						wordTid = windowThreadProcessId;
					}
					if (!IsWindowEnabled(hWnd))
					{
						anyOpusDisabled = true;
						return false;
					}
					IntPtr window2 = GetWindow(hWnd, 6u);
					if (window2 != IntPtr.Zero && window2 != excludeHwnd)
					{
						anyOpusDisabled = true;
						return false;
					}
				}
				return true;
			}, IntPtr.Zero);
			if (anyOpusDisabled)
			{
				return true;
			}
			if (wordTid == 0)
			{
				wordTid = GetCurrentThreadId();
			}
			GUITHREADINFO lpgui = new GUITHREADINFO
			{
				cbSize = Marshal.SizeOf(typeof(GUITHREADINFO))
			};
			if (GetGUIThreadInfo(wordTid, ref lpgui))
			{
				if ((lpgui.flags & 0x1E) != 0 || lpgui.hwndMenuOwner != IntPtr.Zero || lpgui.hwndMoveSize != IntPtr.Zero)
				{
					return true;
				}
				if (lpgui.hwndCapture != IntPtr.Zero && lpgui.hwndCapture != excludeHwnd)
				{
					IntPtr ancestor = GetAncestor(lpgui.hwndCapture, 2u);
					if (ancestor != IntPtr.Zero && ancestor != excludeHwnd && !GetWindowClassName(ancestor).Equals("OpusApp", StringComparison.Ordinal))
					{
						return true;
					}
				}
			}
			bool foundBlocking = false;
			EnumThreadWindows(wordTid, delegate(IntPtr hWnd, IntPtr lParam)
			{
				if (hWnd == excludeHwnd || hWnd == targetWordHwnd || !IsWindowVisible(hWnd))
				{
					return true;
				}
				string windowClassName = GetWindowClassName(hWnd);
				if (IsKnownDialogOrPopupClass(windowClassName))
				{
					foundBlocking = true;
					return false;
				}
				if (windowClassName.StartsWith("HwndWrapper[", StringComparison.Ordinal))
				{
					IntPtr window2 = GetWindow(hWnd, 4u);
					if (excludeHwnd != IntPtr.Zero && window2 == excludeHwnd)
					{
						return true;
					}
					int windowLong = GetWindowLong32(hWnd, -20);
					int windowTextLength = GetWindowTextLength(hWnd);
					if ((windowLong & 0x80) != 0 && windowTextLength == 0)
					{
						return true;
					}
					if (windowTextLength > 0 && GetWindowRect(hWnd, out var lpRect) && lpRect.Right - lpRect.Left > 120 && lpRect.Bottom - lpRect.Top > 80)
					{
						foundBlocking = true;
						return false;
					}
					return true;
				}
				if (targetWordHwnd != IntPtr.Zero && GetWindow(hWnd, 4u) == targetWordHwnd && !windowClassName.Equals("OpusApp", StringComparison.Ordinal) && !windowClassName.Equals("MsoWorkPane", StringComparison.OrdinalIgnoreCase) && !windowClassName.Equals("MsoCommandBar", StringComparison.OrdinalIgnoreCase))
				{
					foundBlocking = true;
					return false;
				}
				return true;
			}, IntPtr.Zero);
			return foundBlocking;
		}
		catch
		{
			return false;
		}
	}
}
