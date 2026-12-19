#define TRACE
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using Microsoft.Win32;
using HnaVB.Core.Common;

namespace HnaVB.UI.Common;

public static class UserGuideHelper
{
	public const string GuideFileName = "HuongDan_HNA_VanBan.html";

	public static string ResolveUserGuidePdfPath()
	{
		List<string> list = new List<string>();
		try
		{
			string location = typeof(UserGuideHelper).Assembly.Location;
			if (!string.IsNullOrEmpty(location))
			{
				AddDirAndParents(list, Path.GetDirectoryName(location));
			}
		}
		catch
		{
		}
		try
		{
			string codeBase = typeof(UserGuideHelper).Assembly.CodeBase;
			if (!string.IsNullOrEmpty(codeBase))
			{
				AddDirAndParents(list, Path.GetDirectoryName(new Uri(codeBase).LocalPath));
			}
		}
		catch
		{
		}
		try
		{
			string text = Assembly.GetEntryAssembly()?.Location;
			if (!string.IsNullOrEmpty(text))
			{
				AddDirAndParents(list, Path.GetDirectoryName(text));
			}
		}
		catch
		{
		}
		try
		{
			list.Add(Constants.ProgramDirectory);
			list.Add(Constants.AppDataDirectory);
			list.Add(AppDomain.CurrentDomain.BaseDirectory);
		}
		catch
		{
		}
		try
		{
			using RegistryKey registryKey = Registry.CurrentUser.OpenSubKey("Software\\Classes\\CLSID\\{2767BC02-F68C-4A6B-AD04-AB4E36B94231}\\InprocServer32");
			string text2 = registryKey?.GetValue("CodeBase") as string;
			if (!string.IsNullOrEmpty(text2))
			{
				AddDirAndParents(list, Path.GetDirectoryName(new Uri(text2).LocalPath));
			}
		}
		catch
		{
		}
		foreach (string item in list.Where((string d) => !string.IsNullOrWhiteSpace(d)).Distinct(StringComparer.OrdinalIgnoreCase))
		{
			try
			{
				string text3 = Path.Combine(item, "docs", "HuongDan_HNA_VanBan.html");
				if (File.Exists(text3))
				{
					return text3;
				}
				string text4 = Path.Combine(item, "HuongDan_HNA_VanBan.html");
				if (File.Exists(text4))
				{
					return text4;
				}
			}
			catch
			{
			}
		}
		return null;
	}

	private static void AddDirAndParents(List<string> dirs, string startDir)
	{
		if (string.IsNullOrWhiteSpace(startDir))
		{
			return;
		}
		dirs.Add(startDir);
		try
		{
			DirectoryInfo directoryInfo = new DirectoryInfo(startDir);
			for (int i = 0; i < 3; i++)
			{
				if (directoryInfo.Parent == null)
				{
					break;
				}
				directoryInfo = directoryInfo.Parent;
				dirs.Add(directoryInfo.FullName);
			}
		}
		catch
		{
		}
	}

	public static bool OpenUserGuidePdf(IntPtr ownerHwnd = default(IntPtr))
	{
		try
		{
			string text = ResolveUserGuidePdfPath();
			if (string.IsNullOrEmpty(text) || !File.Exists(text))
			{
				ModernMessageDialog.ShowWarning("Không tìm thấy trang hướng dẫn (docs\\HuongDan_HNA_VanBan.html) trong thư mục cài đặt.", "Hướng dẫn sử dụng HNA Văn bản", (ownerHwnd != IntPtr.Zero) ? new IntPtr?(ownerHwnd) : ((IntPtr?)null));
				return false;
			}
			Process.Start(new ProcessStartInfo
			{
				FileName = text,
				UseShellExecute = true
			});
			return true;
		}
		catch (Exception ex)
		{
			Trace.WriteLine("UserGuideHelper.OpenUserGuidePdf Error: " + ex.Message);
			ModernMessageDialog.ShowError("Không mở được trang hướng dẫn:\r\n" + ex.Message, "Hướng dẫn sử dụng HNA Văn bản", (ownerHwnd != IntPtr.Zero) ? new IntPtr?(ownerHwnd) : ((IntPtr?)null));
			return false;
		}
	}
}
