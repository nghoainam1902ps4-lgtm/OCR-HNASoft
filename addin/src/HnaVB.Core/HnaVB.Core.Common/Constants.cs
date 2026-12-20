using System;
using System.IO;

namespace HnaVB.Core.Common
{
	public static class Constants
	{
		public const string CurrentVersion = "1.0.10";

		public const string AppDisplayName = "HNA Văn bản";

		public const string AppDisplayNameUpper = "HNA Văn bản";

		public const string VersionBadge = "v1.0.10";

		public const float A4WidthMm = 210f;

		public const float A4HeightMm = 297f;

		public const float DefaultMarginTopMm = 20f;

		public const float DefaultMarginBottomMm = 20f;

		public const float DefaultMarginLeftMm = 30f;

		public const float DefaultMarginRightMm = 15f;

		public const float DefaultDuplexMarginLeftMm = 15f;

		public const float DefaultDuplexMarginRightMm = 30f;

		public const float DefaultHeaderDistanceMm = 10f;

		public const float DefaultFooterDistanceMm = 10f;

		public const string StandardFontName = "Times New Roman";

		public const string StandardEncoding = "Unicode TCVN 6909:2001";

		public const string StandardFontColorHex = "#000000";

		public const float DefaultBodyFontSizePt = 14f;

		public const float OptionalBodyFontSizePt = 13f;

		public const float DefaultLineSpacingMultiple = 1.15f;

		public const float DefaultLineSpacingExactlyPt = 20f;

		public const float DefaultSpacingBeforePt = 0f;

		public const float DefaultSpacingAfterPt = 6f;

		public const float PartySpacingAfterPt = 0f;

		public const float DefaultFirstLineIndentMm = 10f;

		public const float DefaultPageNumberSizePt = 14f;

		public const float MilitaryPageNumberSizePt = 14f;

		public const float AdminPageNumberSizePt = 14f;

		public const string AddinProgId = "HnaVB.AddIn";

		public const string AddinFriendlyName = "HNA Văn bản";

		public const string AddinDescription = "Chuẩn hóa thể thức văn bản và kiểm tra chính tả tiếng Việt - HNA Soft";

		public const string AddinRegistryPath = "Software\\Microsoft\\Office\\Word\\Addins\\HnaVB.AddIn";

		public const string AppFolder = "HnaVB";

		public const string ConfigFileName = "hnavb_presets.json";

		public const string LicenseFileName = "hnavb_license.lic";

		public const string UpdaterExeName = "HnaVB.Updater.exe";

		public static string AppDataDirectory
		{
			get
			{
				string text = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "HnaVB");
				if (!Directory.Exists(text))
				{
					try
					{
						Directory.CreateDirectory(text);
					}
					catch
					{
					}
				}
				return text;
			}
		}

		public static string ProgramDirectory => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs", "HnaVB");

		/// <summary>Thư mục gốc của bản add-in đang chạy (chứa OCR, templates, SpellCheck, docs); các DLL nằm trong thư mục con Thu_vien.</summary>
		public static string InstallDirectory
		{
			get
			{
				string dir = Path.GetDirectoryName(typeof(Constants).Assembly.Location) ?? ProgramDirectory;
				return string.Equals(Path.GetFileName(dir), "Thu_vien", StringComparison.OrdinalIgnoreCase) ? Path.GetDirectoryName(dir) : dir;
			}
		}

		public static string UpdateTempDirectory
		{
			get
			{
				string text = Path.Combine(Path.GetTempPath(), "HnaVBUpdate");
				if (!Directory.Exists(text))
				{
					try
					{
						Directory.CreateDirectory(text);
					}
					catch
					{
					}
				}
				return text;
			}
		}

		public static string ConfigFilePath => Path.Combine(AppDataDirectory, "hnavb_presets.json");
	}
}
