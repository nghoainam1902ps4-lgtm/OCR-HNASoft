using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace HnaVB.Addin
{
	/// <summary>Icon trên ribbon: cắt từ các tấm ảnh nhúng trong add-in (vẽ bằng addin/icon_ribbon/ve_icon.py), đúng mức phóng to của màn
	/// hình; Word 2016 trở lên đang dùng giao diện đen thì lấy bộ nét sáng.</summary>
	internal static class RibbonIcons
	{
		private const int SmallColumns = 22;

		private static readonly int[] Scales = { 100, 125, 150, 200 };

		private static readonly object Gate = new object();

		private static readonly Dictionary<string, Bitmap> Sheets = new Dictionary<string, Bitmap>();

		private static List<string> big, small;

		/// <summary>Các mục dùng chung hình với mục khác: mẫu đã lưu 1, 2, 3… lấy hình của menu chứa nó.</summary>
		private static string IconName(string controlId)
		{
			if (controlId == "btnInsQuocHieuAuto" || controlId.StartsWith("btnInsAdmin", StringComparison.Ordinal)) return "mnuSubAdminAgencies";
			if (controlId.StartsWith("btnInsMarkSaved", StringComparison.Ordinal)) return "mnuSubSpecialMarks";
			if (controlId.StartsWith("btnInsDocTitleSaved", StringComparison.Ordinal)) return "mnuSubTitles";
			if (controlId.StartsWith("btnInsSig", StringComparison.Ordinal)) return "mnuSubSavedSigners";
			if (controlId == "btnPageSetupA4_Quick") return "btnPageSetupA4";
			if (controlId == "btnCalcCell" || controlId.StartsWith("mnuCtx", StringComparison.Ordinal)) return "btnCalcExpression";
			if (controlId.StartsWith("btnCtx", StringComparison.Ordinal))                  // mục bấm chuột phải trong bảng
			{
				if (controlId.EndsWith("SumAbove", StringComparison.Ordinal)) return "btnCalcSumColumn";
				if (controlId.EndsWith("SumLeft", StringComparison.Ordinal)) return "btnCalcSumRow";
				if (controlId.EndsWith("Product", StringComparison.Ordinal)) return "btnCalcProduct";
				return controlId.EndsWith("Check", StringComparison.Ordinal) ? "btnCalcCheck" : "btnCalcExpression";
			}
			return controlId;
		}

		public static Bitmap Get(string controlId, string wordVersion)
		{
			lock (Gate)
			{
				if (big == null) LoadNames();
				string name = IconName(controlId);
				int at = big.IndexOf(name), scale = Scale();
				bool large = at >= 0;
				if (!large) at = small.IndexOf(name);
				if (at < 0)
				{
					Trace.WriteLine("Ribbon icon missing: " + controlId);
					return null;
				}
				int size = (large ? 32 : 16) * scale / 100, columns = large ? big.Count : SmallColumns;
				var area = new Rectangle(at % columns * size, (large ? 0 : 32 * scale / 100) + at / columns * size, size, size);
				return Sheet("ribbon_" + scale + (IsBlackTheme(wordVersion) ? "_toi" : "") + ".png").Clone(area, PixelFormat.Format32bppArgb);
			}
		}

		private static void LoadNames()
		{
			using (var reader = new StreamReader(Open("ten.txt")))
			{
				var lines = reader.ReadToEnd().Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
				small = lines.Where(l => l.StartsWith("nho ", StringComparison.Ordinal)).Select(l => l.Substring(4)).ToList();
				big = lines.Where(l => l.StartsWith("lon ", StringComparison.Ordinal)).Select(l => l.Substring(4)).ToList();
			}
		}

		private static Stream Open(string file)
		{
			return Assembly.GetExecutingAssembly().GetManifestResourceStream("icon." + file) ?? throw new FileNotFoundException(file);
		}

		private static Bitmap Sheet(string file)
		{
			if (!Sheets.TryGetValue(file, out var sheet))
			{
				using (var stream = Open(file))
				using (var raw = new Bitmap(stream)) Sheets[file] = sheet = raw.Clone(new Rectangle(0, 0, raw.Width, raw.Height), PixelFormat.Format32bppArgb);
			}
			return sheet;
		}

		private static int Scale()
		{
			float percent;
			using (var screen = Graphics.FromHwnd(IntPtr.Zero)) percent = screen.DpiX / 96f * 100f;
			return Scales.FirstOrDefault(s => s >= percent - 1f) is int s && s > 0 ? s : Scales[Scales.Length - 1];
		}

		/// <summary>Word 2016 trở lên, giao diện «Đen», hoặc «theo hệ thống» khi Windows đang ở chế độ tối.</summary>
		private static bool IsBlackTheme(string wordVersion)
		{
			try
			{
				if (!int.TryParse(Regex.Match(wordVersion ?? "", "^[0-9]+").Value, out int major) || major < 16) return false;
				object theme = Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Office\" + major + @".0\Common", "UI Theme", null);
				if (!(theme is int value)) return false;
				if (value == 4) return true;
				return value == 6 && Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", "AppsUseLightTheme", 1) is int light && light == 0;
			}
			catch (Exception ex)
			{
				Trace.WriteLine("Ribbon theme: " + ex.Message);
				return false;
			}
		}
	}
}
