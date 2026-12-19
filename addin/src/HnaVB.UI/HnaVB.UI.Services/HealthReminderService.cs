using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using HnaVB.Core.Personalization;
using HnaVB.UI.Common;

namespace HnaVB.UI.Services;

public class HealthReminderService
{
	private struct LASTINPUTINFO
	{
		public uint cbSize;

		public uint dwTime;
	}

	private static readonly Lazy<HealthReminderService> _instance = new Lazy<HealthReminderService>(() => new HealthReminderService());

	private static readonly uint CurrentWordProcessId = InitializeCurrentProcessId();

	private Timer _monitorTimer;

	private readonly Stopwatch _tickStopwatch = new Stopwatch();

	private ReminderForm _activeReminderForm;

	private double _continuousActiveSeconds;

	private double _awayFromWordSeconds;

	private double _snoozeRemainingSeconds;

	private DateTime _shiftStartTime = DateTime.MinValue;

	private int _remindersInCurrentShift;

	private readonly TimeSpan _shiftDuration = TimeSpan.FromHours(4.0);

	private const double IDLE_AWAY_THRESHOLD_SEC = 180.0;

	private const uint ACTIVE_INPUT_WINDOW_MS = 3500u;

	public static HealthReminderService Instance => _instance.Value;

	public bool Enabled { get; private set; } = true;

	public int IntervalMinutes { get; private set; } = 60;

	public int SnoozeMinutes { get; private set; } = 30;

	public int MaxRemindersPerShift { get; private set; } = 2;

	[DllImport("user32.dll")]
	private static extern bool GetLastInputInfo(ref LASTINPUTINFO plii);

	[DllImport("user32.dll")]
	private static extern IntPtr GetForegroundWindow();

	[DllImport("user32.dll")]
	private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

	[DllImport("user32.dll")]
	[return: MarshalAs(UnmanagedType.Bool)]
	private static extern bool IsWindowEnabled(IntPtr hWnd);

	[DllImport("user32.dll", CharSet = CharSet.Auto)]
	private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

	private static uint InitializeCurrentProcessId()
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

	private static uint GetSystemIdleTimeMs()
	{
		LASTINPUTINFO plii = new LASTINPUTINFO
		{
			cbSize = (uint)Marshal.SizeOf(typeof(LASTINPUTINFO))
		};
		if (GetLastInputInfo(ref plii))
		{
			return (uint)Environment.TickCount - plii.dwTime;
		}
		return 0u;
	}

	private static bool IsWordActiveWindow()
	{
		IntPtr foregroundWindow = GetForegroundWindow();
		if (foregroundWindow == IntPtr.Zero)
		{
			return false;
		}
		GetWindowThreadProcessId(foregroundWindow, out var lpdwProcessId);
		return lpdwProcessId == CurrentWordProcessId;
	}

	private static bool IsWordModalDialogOpen()
	{
		return WordModalDialogGuard.IsWordModalDialogOrMenuOpen((IntPtr)0, (IntPtr)0);
	}

	private HealthReminderService()
	{
	}

	public void Configure(bool enabled, int intervalMinutes, int snoozeMinutes, int maxRemindersPerShift = 2)
	{
		Enabled = enabled;
		IntervalMinutes = ((intervalMinutes > 0) ? intervalMinutes : 60);
		SnoozeMinutes = ((snoozeMinutes > 0) ? snoozeMinutes : 30);
		MaxRemindersPerShift = ((maxRemindersPerShift > 0) ? maxRemindersPerShift : 2);
		if (!Enabled)
		{
			CloseActivePopupIfOpen();
			ResetWorkSession();
		}
	}

	public void ConfigureFromPersonalization(UserPersonalization p)
	{
		if (p != null)
		{
			Configure(p.HealthReminderEnabled, p.HealthReminderIntervalMinutes, p.HealthReminderSnoozeMinutes, p.HealthReminderMaxPerShift);
		}
	}

	public void Start()
	{
		if (_monitorTimer == null)
		{
			_tickStopwatch.Start();
			_monitorTimer = new Timer
			{
				Interval = 2000
			};
			_monitorTimer.Tick += MonitorTimer_Tick;
			_monitorTimer.Start();
		}
	}

	public void Stop()
	{
		if (_monitorTimer != null)
		{
			_monitorTimer.Stop();
			_monitorTimer.Dispose();
			_monitorTimer = null;
		}
		_tickStopwatch.Stop();
		CloseActivePopupIfOpen();
	}

	private void MonitorTimer_Tick(object sender, EventArgs e)
	{
		if (!Enabled)
		{
			return;
		}
		double totalSeconds = _tickStopwatch.Elapsed.TotalSeconds;
		_tickStopwatch.Restart();
		if (totalSeconds > 180.0)
		{
			ResetWorkSession();
			CloseActivePopupIfOpen();
			return;
		}
		uint systemIdleTimeMs = GetSystemIdleTimeMs();
		if ((double)systemIdleTimeMs >= 180000.0)
		{
			ResetWorkSession();
			CloseActivePopupIfOpen();
		}
		else
		{
			if (_activeReminderForm != null && !_activeReminderForm.IsDisposed)
			{
				return;
			}
			bool num = IsWordActiveWindow();
			bool flag = systemIdleTimeMs <= 3500;
			if (num && flag)
			{
				_continuousActiveSeconds += totalSeconds;
				_awayFromWordSeconds = 0.0;
			}
			else
			{
				_awayFromWordSeconds += totalSeconds;
				if (_awayFromWordSeconds >= 180.0)
				{
					ResetWorkSession();
					return;
				}
			}
			if (_snoozeRemainingSeconds > 0.0)
			{
				_snoozeRemainingSeconds -= totalSeconds;
				if (_snoozeRemainingSeconds <= 0.0)
				{
					_snoozeRemainingSeconds = 0.0;
					TriggerReminderNotification();
				}
			}
			else
			{
				double num2 = (double)IntervalMinutes * 60.0;
				if (_continuousActiveSeconds >= num2)
				{
					TriggerReminderNotification();
				}
			}
		}
	}

	public void ShowPreview()
	{
		CloseActivePopupIfOpen();
		_activeReminderForm = new ReminderForm(IntervalMinutes, SnoozeMinutes);
		_activeReminderForm.ActionSelected += OnReminderActionSelected;
		_activeReminderForm.FormClosed += delegate
		{
			_activeReminderForm = null;
		};
		_activeReminderForm.Show();
	}

	private void TriggerReminderNotification()
	{
		if (IsWordModalDialogOpen())
		{
			return;
		}
		DateTime now = DateTime.Now;
		if (_shiftStartTime == DateTime.MinValue || now - _shiftStartTime >= _shiftDuration)
		{
			_shiftStartTime = now;
			_remindersInCurrentShift = 0;
		}
		if (_remindersInCurrentShift >= MaxRemindersPerShift)
		{
			ResetWorkSession();
			return;
		}
		_remindersInCurrentShift++;
		CloseActivePopupIfOpen();
		_activeReminderForm = new ReminderForm(IntervalMinutes, SnoozeMinutes);
		_activeReminderForm.ActionSelected += OnReminderActionSelected;
		_activeReminderForm.FormClosed += delegate
		{
			_activeReminderForm = null;
		};
		_activeReminderForm.Show();
	}

	private void OnReminderActionSelected(ReminderForm.ReminderAction action)
	{
		switch (action)
		{
		case ReminderForm.ReminderAction.Ok:
			ResetWorkSession();
			break;
		case ReminderForm.ReminderAction.Snooze:
			_snoozeRemainingSeconds = (double)SnoozeMinutes * 60.0;
			break;
		}
	}

	private void ResetWorkSession()
	{
		_continuousActiveSeconds = 0.0;
		_awayFromWordSeconds = 0.0;
		_snoozeRemainingSeconds = 0.0;
	}

	private void CloseActivePopupIfOpen()
	{
		if (_activeReminderForm != null && !_activeReminderForm.IsDisposed)
		{
			try
			{
				_activeReminderForm.Close();
			}
			catch
			{
			}
			_activeReminderForm = null;
		}
	}
}
