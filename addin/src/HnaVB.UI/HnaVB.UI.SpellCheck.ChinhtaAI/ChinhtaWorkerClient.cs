#define TRACE
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public sealed class ChinhtaWorkerClient : IDisposable
{
	private static readonly Lazy<ChinhtaWorkerClient> _instance = new Lazy<ChinhtaWorkerClient>(() => new ChinhtaWorkerClient());

	private readonly object _processLock = new object();

	private readonly object _sendLock = new object();

	private readonly JavaScriptSerializer _serializer;

	private Process _workerProcess;

	private StreamWriter _stdinWriter;

	private Thread _stdoutThread;

	private Thread _stderrThread;

	private ChinhtaWorkerState _state;

	private string _statusMessage = "Chưa khởi động";

	private int _dictRevision = 1;

	private string _activeRequestId;

	private readonly HashSet<string> _cancelledRequestIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

	public static ChinhtaWorkerClient Instance => _instance.Value;

	public ChinhtaWorkerState State
	{
		get
		{
			return _state;
		}
		private set
		{
			if (_state != value)
			{
				_state = value;
				this.OnStateChanged?.Invoke(_state, _statusMessage);
			}
		}
	}

	public string StatusMessage => _statusMessage;

	public int DictRevision => _dictRevision;

	public event Action<ChinhtaWorkerState, string> OnStateChanged;

	public event Action<string, int, int> OnScanProgress;

	public event Action<string, string, int, List<ChinhtaMistakeItem>> OnScanResult;

	public event Action<string> OnScanCancelled;

	public event Action<string, bool> OnWorkerError;

	public event Action OnDictionariesReloaded;

	private ChinhtaWorkerClient()
	{
		_serializer = new JavaScriptSerializer
		{
			MaxJsonLength = 20971520
		};
	}

	public void Start()
	{
		lock (_processLock)
		{
			if (_workerProcess != null && !_workerProcess.HasExited)
			{
				return;
			}
			try
			{
				_statusMessage = "Đang khởi tạo tiến trình AI...";
				State = ChinhtaWorkerState.Starting;
				if (!Environment.Is64BitOperatingSystem)
				{
					throw new PlatformNotSupportedException("Chính tả AI cần Windows 64-bit (Word 32-bit hay 64-bit đều được).");
				}
				string workerPath = ChinhtaAISpellCheckHelper.GetWorkerPath();
				if (!File.Exists(workerPath))
				{
					throw new FileNotFoundException("Thiếu bộ chính tả: " + workerPath);
				}
				ProcessStartInfo processStartInfo = new ProcessStartInfo
				{
					FileName = workerPath,
					Arguments = "\"" + ChinhtaAISpellCheckHelper.UserDictionaryDirectory + "\"",
					WorkingDirectory = Path.GetDirectoryName(workerPath),
					UseShellExecute = false,
					CreateNoWindow = true,
					RedirectStandardInput = true,
					RedirectStandardOutput = true,
					RedirectStandardError = true,
					StandardOutputEncoding = Encoding.UTF8,
					StandardErrorEncoding = Encoding.UTF8
				};
				_workerProcess = new Process
				{
					StartInfo = processStartInfo,
					EnableRaisingEvents = true
				};
				Process process = _workerProcess;
				process.Exited += delegate
				{
					HandleProcessExited(process);
				};
				if (!_workerProcess.Start())
				{
					throw new InvalidOperationException("Không khởi động được bộ chính tả.");
				}
				_stdinWriter = new StreamWriter(_workerProcess.StandardInput.BaseStream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false))
				{
					AutoFlush = true
				};
				_stdoutThread = new Thread((ThreadStart)delegate
				{
					ReadStdoutLoop(process);
				})
				{
					IsBackground = true,
					Name = "ChinhtaAI_StdoutReader"
				};
				_stdoutThread.Start();
				_stderrThread = new Thread((ThreadStart)delegate
				{
					ReadStderrLoop(process);
				})
				{
					IsBackground = true,
					Name = "ChinhtaAI_StderrReader"
				};
				_stderrThread.Start();
			}
			catch (Exception ex)
			{
				_statusMessage = "Lỗi khởi động AI: " + ex.Message;
				State = ChinhtaWorkerState.Error;
				this.OnWorkerError?.Invoke(_statusMessage, arg2: true);
			}
		}
	}

	private void ReadStdoutLoop(Process process)
	{
		try
		{
			StreamReader standardOutput = process.StandardOutput;
			string text;
			while ((text = standardOutput.ReadLine()) != null)
			{
				text = text.Trim();
				if (string.IsNullOrEmpty(text))
				{
					continue;
				}
				try
				{
					ChinhtaProtocolMessage chinhtaProtocolMessage = _serializer.Deserialize<ChinhtaProtocolMessage>(text);
					if (chinhtaProtocolMessage != null && process == _workerProcess)
					{
						HandleProtocolMessage(chinhtaProtocolMessage);
					}
				}
				catch (Exception ex)
				{
					Trace.WriteLine("[ChinhtaClient] JSON parse error: " + ex.Message + " -> " + text);
				}
			}
		}
		catch (Exception ex2)
		{
			Trace.WriteLine("[ChinhtaClient] Stdout reader error: " + ex2.Message);
		}
	}

	private void ReadStderrLoop(Process process)
	{
		try
		{
			StreamReader standardError = process.StandardError;
			string text;
			while ((text = standardError.ReadLine()) != null)
			{
				Trace.WriteLine("[ChinhtaWorker Diagnostic] " + text);
			}
		}
		catch
		{
		}
	}

	private void HandleProtocolMessage(ChinhtaProtocolMessage msg)
	{
		bool flag = false;
		if (!string.IsNullOrEmpty(msg.requestId))
		{
			lock (_cancelledRequestIds)
			{
				flag = _cancelledRequestIds.Contains(msg.requestId);
			}
		}
		string type = msg.type;
		if (type == null)
		{
			return;
		}
		switch (type.Length)
		{
		case 5:
			switch (type[0])
			{
			case 'h':
				if (type == "hello")
				{
					_statusMessage = "Đã kết nối với tiến trình AI.";
				}
				break;
			case 'r':
				if (type == "ready")
				{
					_statusMessage = "Sẵn sàng kiểm tra";
					State = ChinhtaWorkerState.Ready;
					int dictionaryRevision2 = msg.GetDictionaryRevision();
					if (dictionaryRevision2 > 0)
					{
						_dictRevision = Math.Max(_dictRevision, dictionaryRevision2);
					}
				}
				break;
			case 'e':
				if (!(type == "error"))
				{
					break;
				}
				if (!string.IsNullOrEmpty(msg.requestId) && (flag || msg.requestId != _activeRequestId))
				{
					lock (_cancelledRequestIds)
					{
						_cancelledRequestIds.Remove(msg.requestId);
						break;
					}
				}
				_activeRequestId = null;
				_statusMessage = msg.message ?? "Lỗi xử lý trong động cơ AI";
				if (msg.fatal)
				{
					State = ChinhtaWorkerState.Error;
				}
				else if (State == ChinhtaWorkerState.Scanning)
				{
					State = ChinhtaWorkerState.Ready;
				}
				this.OnWorkerError?.Invoke(_statusMessage, msg.fatal);
				break;
			}
			break;
		case 7:
			switch (type[0])
			{
			case 'l':
				if (type == "loading")
				{
					_statusMessage = (string.IsNullOrEmpty(msg.message) ? "Đang nạp mô hình trí tuệ nhân tạo..." : msg.message);
					State = ChinhtaWorkerState.Starting;
					this.OnStateChanged?.Invoke(State, _statusMessage);
				}
				break;
			case 'g':
				if (type == "goodbye")
				{
					_statusMessage = "Đã ngắt kết nối";
				}
				break;
			}
			break;
		case 8:
			if (type == "progress" && !flag && !(msg.requestId != _activeRequestId))
			{
				this.OnScanProgress?.Invoke(msg.requestId, msg.current, msg.total);
			}
			break;
		case 6:
			if (!(type == "result"))
			{
				break;
			}
			if (flag || msg.requestId != _activeRequestId)
			{
				if (flag && !string.IsNullOrEmpty(msg.requestId))
				{
					lock (_cancelledRequestIds)
					{
						_cancelledRequestIds.Remove(msg.requestId);
						break;
					}
				}
			}
			else
			{
				_activeRequestId = null;
				_statusMessage = $"Hoàn tất quét (tìm thấy {msg.mistakes?.Count ?? 0} lỗi)";
				State = ChinhtaWorkerState.Ready;
				int dictionaryRevision3 = msg.GetDictionaryRevision();
				this.OnScanResult?.Invoke(msg.requestId, msg.snapshotId, dictionaryRevision3, msg.mistakes);
			}
			break;
		case 9:
			if (!(type == "cancelled"))
			{
				break;
			}
			if (!string.IsNullOrEmpty(msg.requestId))
			{
				lock (_cancelledRequestIds)
				{
					_cancelledRequestIds.Remove(msg.requestId);
				}
			}
			if (!(msg.requestId != _activeRequestId) || flag)
			{
				if (msg.requestId == _activeRequestId)
				{
					_activeRequestId = null;
					_statusMessage = "Đã hủy phiên quét";
					State = ChinhtaWorkerState.Ready;
				}
				this.OnScanCancelled?.Invoke(msg.requestId);
			}
			break;
		case 19:
			if (type == "dictionaries_loaded")
			{
				int dictionaryRevision = msg.GetDictionaryRevision();
				if (dictionaryRevision > 0)
				{
					_dictRevision = Math.Max(_dictRevision, dictionaryRevision);
				}
				this.OnDictionariesReloaded?.Invoke();
			}
			break;
		}
	}

	private void HandleProcessExited(Process process)
	{
		lock (_processLock)
		{
			if (process == _workerProcess)
			{
				_workerProcess = null;
				_stdinWriter = null;
				_activeRequestId = null;
				lock (_cancelledRequestIds)
				{
					_cancelledRequestIds.Clear();
				}
				_statusMessage = "Tiến trình AI đã dừng. Vui lòng kiểm tra lại.";
				State = ChinhtaWorkerState.Error;
			}
		}
	}

	public bool SendScan(string requestId, string snapshotId, string text, string mode = "hybrid")
	{
		if (State != ChinhtaWorkerState.Ready)
		{
			return false;
		}
		string text2 = (string.Equals(mode, "ultra", StringComparison.OrdinalIgnoreCase) ? "ultra" : "hybrid");
		lock (_cancelledRequestIds)
		{
			_cancelledRequestIds.Remove(requestId);
		}
		_activeRequestId = requestId;
		_statusMessage = ((text2 == "ultra") ? "Đang kiểm tra toàn diện văn bản..." : "Đang phân tích chính tả văn bản...");
		State = ChinhtaWorkerState.Scanning;
		ChinhtaScanCommand cmdObj = new ChinhtaScanCommand
		{
			cmd = "scan",
			requestId = requestId,
			snapshotId = snapshotId,
			mode = text2,
			dictionaryRevision = _dictRevision,
			dictionary_revision = _dictRevision,
			revision = _dictRevision,
			text = text
		};
		return SendCommand(cmdObj);
	}

	public bool CancelScan(string requestId)
	{
		if (string.IsNullOrEmpty(requestId))
		{
			return false;
		}
		lock (_cancelledRequestIds)
		{
			_cancelledRequestIds.Add(requestId);
		}
		if (_activeRequestId == requestId)
		{
			_activeRequestId = null;
			_statusMessage = "Đã hủy phiên quét";
			State = ChinhtaWorkerState.Ready;
			this.OnScanCancelled?.Invoke(requestId);
		}
		ChinhtaCancelCommand cmdObj = new ChinhtaCancelCommand
		{
			cmd = "cancel",
			requestId = requestId
		};
		return SendCommand(cmdObj);
	}

	public bool ReloadDictionaries()
	{
		bool flag;
		lock (_processLock)
		{
			_dictRevision++;
			flag = _workerProcess != null && !_workerProcess.HasExited && _stdinWriter != null && _state != ChinhtaWorkerState.Stopped && _state != ChinhtaWorkerState.Error;
		}
		if (!flag)
		{
			return false;
		}
		ChinhtaReloadDictionariesCommand cmdObj = new ChinhtaReloadDictionariesCommand
		{
			cmd = "reload_dictionaries",
			revision = _dictRevision,
			dictionaryRevision = _dictRevision,
			dictionary_revision = _dictRevision
		};
		return SendCommand(cmdObj);
	}

	private bool SendCommand(object cmdObj)
	{
		lock (_sendLock)
		{
			try
			{
				if (_stdinWriter == null)
				{
					throw new IOException("Chưa kết nối tới tiến trình AI.");
				}
				string value = _serializer.Serialize(cmdObj);
				_stdinWriter.WriteLine(value);
				return true;
			}
			catch (Exception ex)
			{
				Trace.WriteLine("[ChinhtaClient] SendCommand error: " + ex.Message);
				_statusMessage = "Không gửi được yêu cầu tới AI: " + ex.Message;
				State = ChinhtaWorkerState.Error;
				this.OnWorkerError?.Invoke(_statusMessage, arg2: true);
				return false;
			}
		}
	}

	public void Shutdown()
	{
		lock (_processLock)
		{
			if (_workerProcess == null)
			{
				return;
			}
			try
			{
				SendCommand(new ChinhtaShutdownCommand());
				if (!_workerProcess.WaitForExit(1500))
				{
					_workerProcess.Kill();
				}
			}
			catch
			{
			}
			finally
			{
				_workerProcess = null;
				_stdinWriter = null;
				_activeRequestId = null;
				State = ChinhtaWorkerState.Stopped;
			}
		}
	}

	public void Dispose()
	{
		Shutdown();
	}
}
