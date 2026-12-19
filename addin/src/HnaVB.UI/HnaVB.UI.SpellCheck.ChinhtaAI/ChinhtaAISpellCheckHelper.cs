using System;
using System.IO;
using HnaVB.Core.Common;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

/// <summary>Đường dẫn của bộ chính tả: tiến trình HnaVB.ChinhTa.exe (thư mục con OCR của add-in, chung thư viện và mô hình với app OCR) và từ điển riêng
/// của người dùng (%APPDATA%\HnaVB\tu_dien – cập nhật add-in không mất).</summary>
public static class ChinhtaAISpellCheckHelper
{
	public const string WorkerExe = "HnaVB.ChinhTa.exe";

	public static string GetWorkerPath()
	{
		string path = Path.Combine(Constants.InstallDirectory, "OCR", WorkerExe);
		return File.Exists(path) ? path : Path.Combine(Constants.ProgramDirectory, "OCR", WorkerExe);
	}

	public static string UserDictionaryDirectory
	{
		get
		{
			string dir = Path.Combine(Constants.AppDataDirectory, "tu_dien");
			Directory.CreateDirectory(dir);
			return dir;
		}
	}

	public static string GetCorrectWordsFilePath()
	{
		return Path.Combine(UserDictionaryDirectory, "tudung.txt");
	}

	public static string GetIncorrectWordsFilePath()
	{
		return Path.Combine(UserDictionaryDirectory, "tusai.txt");
	}
}
