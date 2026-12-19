#define TRACE
using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Forms;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public static class ChinhtaAIService
{
	private static bool _initialized;

	[DllImport("user32.dll")]
	private static extern bool IsWindow(IntPtr hWnd);

	internal static void EnsureWpfApplication()
	{
		try
		{
			if (System.Windows.Application.Current == null)
			{
				new System.Windows.Application().ShutdownMode = ShutdownMode.OnExplicitShutdown;
			}
		}
		catch (Exception ex)
		{
			Trace.WriteLine("[ChinhtaAIService] EnsureWpfApplication error: " + ex.Message);
		}
	}

	internal static IntPtr ResolveOwnerHwnd(IntPtr ownerHwnd)
	{
		try
		{
			if (ownerHwnd != IntPtr.Zero && IsWindow(ownerHwnd))
			{
				return ownerHwnd;
			}
		}
		catch
		{
		}
		try
		{
			IntPtr mainWindowHandle = Process.GetCurrentProcess().MainWindowHandle;
			if (mainWindowHandle != IntPtr.Zero && IsWindow(mainWindowHandle))
			{
				return mainWindowHandle;
			}
		}
		catch
		{
		}
		return IntPtr.Zero;
	}

	public static void Initialize()
	{
		EnsureWpfApplication();
		if (_initialized)
		{
			return;
		}
		try
		{
			ChinhtaAICustomDictionary.Load();
			ChinhtaAIWrongWordDictionary.Load();
			_initialized = true;
		}
		catch (Exception ex)
		{
			Trace.WriteLine("[ChinhtaAIService] Initialize error: " + ex.Message);
		}
	}

	private static IWin32Window GetOwner(IntPtr ownerHwnd)
	{
		IntPtr intPtr = ResolveOwnerHwnd(ownerHwnd);
		if (!(intPtr != IntPtr.Zero))
		{
			return null;
		}
		return new WindowWrapper(intPtr);
	}

	public static void ShowAddWord(string initialWord = null, IntPtr ownerHwnd = default(IntPtr))
	{
		Initialize();
		IntPtr ownerHwnd2 = ResolveOwnerHwnd(ownerHwnd);
		try
		{
			AddWordDialog.Show(initialWord, isWrongWord: false, ownerHwnd2);
		}
		catch (Exception ex)
		{
			Trace.WriteLine("[ChinhtaAIService] ShowAddWord error: " + ex);
			IWin32Window owner = GetOwner(ownerHwnd2);
			if (owner != null)
			{
				System.Windows.Forms.MessageBox.Show(owner, "Lỗi mở Thêm từ đúng: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Hand);
			}
			else
			{
				System.Windows.Forms.MessageBox.Show("Lỗi mở Thêm từ đúng: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Hand);
			}
		}
	}

	public static void ShowAddWrongWord(string initialWord = null, IntPtr ownerHwnd = default(IntPtr))
	{
		Initialize();
		IntPtr ownerHwnd2 = ResolveOwnerHwnd(ownerHwnd);
		try
		{
			AddWordDialog.Show(initialWord, isWrongWord: true, ownerHwnd2);
		}
		catch (Exception ex)
		{
			Trace.WriteLine("[ChinhtaAIService] ShowAddWrongWord error: " + ex);
			IWin32Window owner = GetOwner(ownerHwnd2);
			if (owner != null)
			{
				System.Windows.Forms.MessageBox.Show(owner, "Lỗi mở Thêm từ sai: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Hand);
			}
			else
			{
				System.Windows.Forms.MessageBox.Show("Lỗi mở Thêm từ sai: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Hand);
			}
		}
	}

	public static void ShowViewDictionary(IntPtr ownerHwnd = default(IntPtr))
	{
		Initialize();
		IntPtr ownerHwnd2 = ResolveOwnerHwnd(ownerHwnd);
		try
		{
			DictionaryManagerDialog.Show(ownerHwnd2);
		}
		catch (Exception ex)
		{
			Trace.WriteLine("[ChinhtaAIService] ShowViewDictionary error: " + ex);
			IWin32Window owner = GetOwner(ownerHwnd2);
			if (owner != null)
			{
				System.Windows.Forms.MessageBox.Show(owner, "Lỗi mở Quản lý từ điển: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Hand);
			}
			else
			{
				System.Windows.Forms.MessageBox.Show("Lỗi mở Quản lý từ điển: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Hand);
			}
		}
	}

}
