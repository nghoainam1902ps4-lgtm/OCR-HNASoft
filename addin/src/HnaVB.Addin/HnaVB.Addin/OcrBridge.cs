using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using HnaVB.Core.Common;
using HnaVB.UI.SpellCheck.ChinhtaAI;
using Microsoft.Office.Interop.Word;
using OcrTiengViet;

namespace HnaVB.Addin
{
	/// <summary>App OCR kèm trong add-in (thư mục OCR, chính là bản OCR-TiengViet .NET): mở từ ribbon, nhận tệp Word app giao lại
	/// và mở thành tài liệu mới hoặc chèn tại con trỏ. Giao thức: dotnet/OcrApp/WordLink.cs. Tiến trình riêng 64-bit nên dùng được
	/// với Word 32-bit lẫn 64-bit.</summary>
	internal sealed class OcrBridge
	{
		private const int BusyRetries = 40;                 // Word đang bận (hộp thoại đang mở): thử lại mỗi nhịp, khoảng 20 giây

		private readonly Application _word;
		private readonly ConcurrentQueue<Dictionary<string, object>> _inbox = new ConcurrentQueue<Dictionary<string, object>>();
		private Process _process;
		private Dictionary<string, object> _pending;
		private int _tries;

		public OcrBridge(Application word)
		{
			_word = word;
		}

		[DllImport("user32.dll")]
		private static extern bool AllowSetForegroundWindow(int pid);

		[DllImport("user32.dll")]
		private static extern bool SetForegroundWindow(IntPtr hwnd);

		public static string ExePath
		{
			get
			{
				string beside = Path.Combine(Constants.InstallDirectory, "OCR", "OCR-TiengViet.exe");
				return File.Exists(beside) ? beside : Path.Combine(Constants.ProgramDirectory, "OCR", "OCR-TiengViet.exe");
			}
		}

		/// <summary>Mở cửa sổ OCR, hoặc đưa cửa sổ đang mở lên trước. Ném lỗi kèm lời giải thích nếu không mở được.</summary>
		public void Open()
		{
			if (_process != null && !_process.HasExited)
			{
				AllowSetForegroundWindow(_process.Id);
				Send(new Dictionary<string, object> { { "lenh", "hien" } });
				return;
			}
			if (!Environment.Is64BitOperatingSystem)
			{
				throw new PlatformNotSupportedException("OCR cần Windows 64-bit (Word 32-bit hay 64-bit đều được).");
			}
			if (!File.Exists(ExePath))
			{
				throw new FileNotFoundException("Không thấy phần OCR của add-in. Hãy giải nén lại cả thư mục HNA-VanBan.", ExePath);
			}
			var info = new ProcessStartInfo(ExePath, "--word")
			{
				UseShellExecute = false, RedirectStandardInput = true, RedirectStandardOutput = true, StandardOutputEncoding = new UTF8Encoding(false), WorkingDirectory = Path.GetDirectoryName(ExePath),
			};
			info.EnvironmentVariables["TU_DIEN_DIR"] = ChinhtaAISpellCheckHelper.UserDictionaryDirectory;          // chung từ điển riêng với phần chính tả
			var p = Process.Start(info);
			p.OutputDataReceived += (s, e) =>
			{
				if (string.IsNullOrWhiteSpace(e.Data)) return;
				try
				{
					if (Json.Parse(e.Data) is Dictionary<string, object> msg) _inbox.Enqueue(msg);
				}
				catch (FormatException)
				{
				}
			};
			p.BeginOutputReadLine();
			_process = p;
		}

		private void Send(Dictionary<string, object> msg)
		{
			try
			{
				byte[] line = new UTF8Encoding(false).GetBytes(Json.Serialize(msg) + "\n");
				_process.StandardInput.BaseStream.Write(line, 0, line.Length);
				_process.StandardInput.BaseStream.Flush();
			}
			catch (Exception ex) when (ex is IOException || ex is InvalidOperationException || ex is ObjectDisposedException)
			{
				Trace.WriteLine("OcrBridge.Send: " + ex.Message);
			}
		}

		/// <summary>Gọi đều đặn từ luồng giao diện của Word: xử lý tệp app OCR vừa giao.</summary>
		public void Pump()
		{
			if (_pending == null)
			{
				if (!_inbox.TryDequeue(out _pending)) return;
				_tries = 0;
			}
			string path = Json.Str(_pending, "tep"), error = "";
			try
			{
				if (Json.Str(_pending, "lenh") == "chen") Insert(path);
				else OpenNew(path);
			}
			catch (COMException ex)
			{
				if (++_tries < BusyRetries) return;
				error = ex.Message;
			}
			catch (Exception ex)
			{
				error = ex.Message;
			}
			_pending = null;
			Send(new Dictionary<string, object> { { "lenh", "ket_qua" }, { "loi", error } });
			try
			{
				File.Delete(path);
				Directory.Delete(Path.GetDirectoryName(path));
			}
			catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
			{
			}
		}

		/// <summary>Tài liệu mới chưa lưu có nội dung của tệp: người dùng tự đặt tên khi lưu.</summary>
		private void OpenNew(string path)
		{
			Document doc = _word.Documents.Add(path);
			try
			{
				doc.set_AttachedTemplate("");                    // không giữ liên kết tới tệp tạm
			}
			catch (COMException)
			{
			}
			doc.Activate();
			BringToFront(doc);
		}

		private void Insert(string path)
		{
			if (_word.Documents.Count == 0)
			{
				OpenNew(path);
				return;
			}
			_word.Selection.InsertFile(path, "", false, false, false);
			BringToFront(_word.ActiveDocument);
		}

		private void BringToFront(Document doc)
		{
			try
			{
				_word.Activate();
				int hwnd = HnaVB.WordEngine.Interop.WordWindow.Hwnd(doc.ActiveWindow);
				if (hwnd != 0) SetForegroundWindow(new IntPtr(hwnd));
			}
			catch (Exception ex)
			{
				Trace.WriteLine("OcrBridge.BringToFront: " + ex.Message);
			}
		}

		/// <summary>Word đóng: ngắt liên lạc, cửa sổ OCR (nếu còn) chạy tiếp một mình.</summary>
		public void Close()
		{
			try
			{
				if (_process != null && !_process.HasExited) _process.StandardInput.Close();
			}
			catch (Exception ex) when (ex is IOException || ex is InvalidOperationException)
			{
			}
			_process = null;
		}
	}
}
