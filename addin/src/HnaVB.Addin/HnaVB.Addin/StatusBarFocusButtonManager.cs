#define TRACE
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Shapes;
using System.Windows.Threading;
using Microsoft.Office.Interop.Word;
using Microsoft.Win32;
using HnaVB.UI.Common;

namespace HnaVB.Addin
{
	public static class StatusBarFocusButtonManager
	{
		private enum LayoutDensityMode
		{
			Full,
			Compact,
			Mini
		}

		private struct StatusBarGapInfo
		{
			public bool Valid;

			public int GapStartPx;

			public int GapEndPx;

			public bool IsDarkTheme;
		}

		private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

		private delegate void WinEventDelegate(IntPtr hWinEventHook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint dwEventThread, uint dwmsEventTime);

		private struct RECT
		{
			public int Left;

			public int Top;

			public int Right;

			public int Bottom;
		}

		private static Microsoft.Office.Interop.Word.Application _wordApp;

		private static System.Windows.Window _overlayWindow;

		private static volatile bool _isShuttingDown;

		private static System.Windows.Controls.Border _btnStandardize;

		private static Path _iconStandardize;

		private static TextBlock _textStandardize;

		private static System.Windows.Controls.Border _divider;

		private static System.Windows.Controls.Border _btnShortcuts;

		private static Path _iconShortcuts;

		private static TextBlock _textShortcuts;

		private static StackPanel _container;

		private static DispatcherTimer _trackerTimer;

		private static IntPtr _lastWordHwnd = IntPtr.Zero;

		private static IntPtr _lastOwnerHwnd = IntPtr.Zero;

		private static uint _targetWordPid = 0u;

		private static RECT _lastWordWindowRect;

		private static RECT _lastStatusBarRect;

		private static int _lastOverlayLeft = int.MinValue;

		private static int _lastOverlayTop = int.MinValue;

		private static int _scanCooldown = 0;

		private static StatusBarGapInfo _cachedGap;

		private static LayoutDensityMode _currentDensity = LayoutDensityMode.Full;

		private static bool _isDarkTheme = false;

		private static int _blockedUntilTick = 0;

		private static bool _refreshQueued = false;

		private static IntPtr _winEventHook = IntPtr.Zero;

		private static WinEventDelegate _winEventDelegate;

		private const double BUTTON_HEIGHT = 20.0;

		private const double FULL_MODE_WIDTH = 222.0;

		private const double COMPACT_MODE_WIDTH = 176.0;

		private const double MINI_MODE_WIDTH = 98.0;

		private const double RIGHT_GAP_PADDING_DIP = 8.0;

		private const double LEFT_GAP_PADDING_DIP = 8.0;

		private const int GWLP_HWNDPARENT = -8;

		private const int GWL_EXSTYLE = -20;

		private const int WS_EX_NOACTIVATE = 134217728;

		private const int WS_EX_TOOLWINDOW = 128;

		private const uint CLR_INVALID = uint.MaxValue;

		private const uint GA_ROOT = 2u;

		private const int LOGPIXELSX = 88;

		private const int LOGPIXELSY = 90;

		private const int SRCCOPY = 13369376;

		private const int SW_HIDE = 0;

		private const int SW_SHOWNOACTIVATE = 4;

		private const uint WINEVENT_OUTOFCONTEXT = 0u;

		private const uint EVENT_SYSTEM_FOREGROUND = 3u;

		private const uint EVENT_SYSTEM_MENUSTART = 4u;

		private const uint EVENT_SYSTEM_MENUEND = 5u;

		private const uint EVENT_SYSTEM_MENUPOPUPSTART = 6u;

		private const uint EVENT_SYSTEM_MENUPOPUPEND = 7u;

		private const uint EVENT_SYSTEM_MOVESIZESTART = 10u;

		private const uint EVENT_SYSTEM_MOVESIZEEND = 11u;

		private const uint EVENT_SYSTEM_DIALOGSTART = 16u;

		private const uint EVENT_SYSTEM_DIALOGEND = 17u;

		[DllImport("user32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

		[DllImport("user32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		private static extern bool IsIconic(IntPtr hWnd);

		[DllImport("user32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		private static extern bool IsWindowVisible(IntPtr hWnd);

		[DllImport("user32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		private static extern bool IsWindowEnabled(IntPtr hWnd);

		[DllImport("user32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		private static extern bool SetForegroundWindow(IntPtr hWnd);

		[DllImport("user32.dll")]
		private static extern IntPtr GetForegroundWindow();

		[DllImport("user32.dll")]
		private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

		[DllImport("user32.dll", EntryPoint = "GetWindowLong")]
		private static extern int GetWindowLong32(IntPtr hWnd, int nIndex);

		[DllImport("user32.dll", EntryPoint = "SetWindowLong")]
		private static extern int SetWindowLong32(IntPtr hWnd, int nIndex, int dwNewLong);

		[DllImport("user32.dll", EntryPoint = "SetWindowLongPtr")]
		private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int nIndex, IntPtr dwNewLong);

		[DllImport("user32.dll")]
		private static extern IntPtr GetAncestor(IntPtr hwnd, uint gaFlags);

		[DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
		private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

		[DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
		private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

		[DllImport("user32.dll", SetLastError = true)]
		private static extern int GetWindowTextLength(IntPtr hWnd);

		[DllImport("user32.dll")]
		private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

		[DllImport("user32.dll")]
		private static extern bool EnumChildWindows(IntPtr hwndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

		[DllImport("user32.dll")]
		private static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

		[DllImport("user32.dll")]
		private static extern bool EnumThreadWindows(uint dwThreadId, EnumWindowsProc lpfn, IntPtr lParam);

		[DllImport("kernel32.dll")]
		private static extern uint GetCurrentThreadId();

		[DllImport("user32.dll")]
		private static extern uint GetDpiForWindow(IntPtr hWnd);

		[DllImport("user32.dll")]
		private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

		[DllImport("user32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

		[DllImport("user32.dll")]
		private static extern IntPtr GetDC(IntPtr hwnd);

		[DllImport("user32.dll")]
		private static extern int ReleaseDC(IntPtr hwnd, IntPtr hdc);

		[DllImport("gdi32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		private static extern bool BitBlt(IntPtr hdcDest, int nXDest, int nYDest, int nWidth, int nHeight, IntPtr hdcSrc, int nXSrc, int nYSrc, int dwRop);

		[DllImport("gdi32.dll")]
		private static extern uint GetPixel(IntPtr hdc, int nXPos, int nYPos);

		[DllImport("gdi32.dll")]
		private static extern int GetDeviceCaps(IntPtr hdc, int nIndex);

		[DllImport("user32.dll")]
		private static extern IntPtr SetWinEventHook(uint eventMin, uint eventMax, IntPtr hmodWinEventProc, WinEventDelegate lpfnWinEventProc, uint idProcess, uint idThread, uint dwFlags);

		[DllImport("user32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		private static extern bool UnhookWinEvent(IntPtr hWinEventHook);

		private static void SetOwnerSafe(IntPtr childHwnd, IntPtr ownerHwnd)
		{
			if (childHwnd == IntPtr.Zero)
			{
				return;
			}
			try
			{
				if (IntPtr.Size == 8)
				{
					SetWindowLongPtr64(childHwnd, -8, ownerHwnd);
				}
				else
				{
					SetWindowLong32(childHwnd, -8, ownerHwnd.ToInt32());
				}
			}
			catch
			{
			}
		}

		public static void Initialize(Microsoft.Office.Interop.Word.Application wordApp)
		{
			try
			{
				_isShuttingDown = false;
				_wordApp = wordApp;
				_targetWordPid = 0u;
				try
				{
					if (wordApp?.ActiveWindow != null)
					{
						int hwnd = HnaVB.WordEngine.Interop.WordWindow.Hwnd(wordApp.ActiveWindow);
						if (hwnd != 0)
						{
							GetWindowThreadProcessId(new IntPtr(hwnd), out _targetWordPid);
						}
					}
				}
				catch
				{
				}
				Connect.EnsureWpfApplication();
				if (System.Windows.Application.Current != null)
				{
					System.Windows.Application.Current.Dispatcher.Invoke(EnsureWindowAndStartTracking);
				}
				else
				{
					EnsureWindowAndStartTracking();
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("StatusBarFocusButtonManager.Initialize Error: " + ex.Message);
			}
		}

		public static void Shutdown()
		{
			_isShuttingDown = true;
			try
			{
				if (_winEventHook != IntPtr.Zero)
				{
					try
					{
						UnhookWinEvent(_winEventHook);
					}
					catch
					{
					}
					_winEventHook = IntPtr.Zero;
				}
				_winEventDelegate = null;
				if (_trackerTimer != null)
				{
					_trackerTimer.Stop();
					_trackerTimer = null;
				}
				if (_overlayWindow != null)
				{
					try
					{
						WindowInteropHelper windowInteropHelper = new WindowInteropHelper(_overlayWindow);
						if (windowInteropHelper.Handle != IntPtr.Zero)
						{
							ShowWindow(windowInteropHelper.Handle, 0);
							SetOwnerSafe(windowInteropHelper.Handle, IntPtr.Zero);
						}
					}
					catch
					{
					}
					try
					{
						_overlayWindow.Close();
					}
					catch
					{
					}
					_overlayWindow = null;
				}
				_wordApp = null;
				_container = null;
				_btnStandardize = null;
				_iconStandardize = null;
				_textStandardize = null;
				_divider = null;
				_btnShortcuts = null;
				_iconShortcuts = null;
				_textShortcuts = null;
				_lastWordHwnd = IntPtr.Zero;
				_lastOwnerHwnd = IntPtr.Zero;
				_targetWordPid = 0u;
				_cachedGap = default(StatusBarGapInfo);
				_blockedUntilTick = 0;
				_refreshQueued = false;
			}
			catch (Exception ex)
			{
				Trace.WriteLine("StatusBarFocusButtonManager.Shutdown Error: " + ex.Message);
			}
		}

		private static bool IsInDialogCooldown()
		{
			if (_blockedUntilTick != 0)
			{
				return Environment.TickCount - _blockedUntilTick < 0;
			}
			return false;
		}

		private static void SetDialogCooldown(int durationMs)
		{
			int num = Environment.TickCount + durationMs;
			if (_blockedUntilTick == 0 || num - _blockedUntilTick > 0)
			{
				_blockedUntilTick = num;
			}
		}

		private static void HideOverlayAndCooldown(int cooldownMs)
		{
			SetDialogCooldown(cooldownMs);
			HideOverlay();
		}

		private static void EnsureWinEventHookInstalled()
		{
			if (_winEventHook != IntPtr.Zero)
			{
				return;
			}
			try
			{
				uint idProcess = ((_targetWordPid != 0) ? _targetWordPid : ((uint)Process.GetCurrentProcess().Id));
				_winEventDelegate = OnWordWinEvent;
				_winEventHook = SetWinEventHook(3u, 17u, IntPtr.Zero, _winEventDelegate, idProcess, 0u, 0u);
			}
			catch (Exception ex)
			{
				Trace.WriteLine("StatusBarFocusButtonManager.EnsureWinEventHookInstalled Error: " + ex.Message);
			}
		}

		private static void OnWordWinEvent(IntPtr hWinEventHook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint dwEventThread, uint dwmsEventTime)
		{
			try
			{
				if (_isShuttingDown || _overlayWindow == null)
				{
					return;
				}
				switch (eventType)
				{
				case 4u:
				case 6u:
				case 10u:
				case 16u:
					HideOverlayAndCooldown(500);
					break;
				case 5u:
				case 7u:
				case 11u:
				case 17u:
					HideOverlayAndCooldown(450);
					break;
				case 3u:
				{
					if (!(hwnd != IntPtr.Zero))
					{
						break;
					}
					IntPtr intPtr = IntPtr.Zero;
					try
					{
						intPtr = new WindowInteropHelper(_overlayWindow).Handle;
					}
					catch
					{
					}
					if (hwnd != intPtr)
					{
						IntPtr intPtr2 = GetAncestor(hwnd, 2u);
						if (intPtr2 == IntPtr.Zero)
						{
							intPtr2 = hwnd;
						}
						if (!string.Equals(WordModalDialogGuard.GetWindowClassName(intPtr2), "OpusApp", StringComparison.Ordinal))
						{
							HideOverlayAndCooldown(400);
						}
					}
					break;
				}
				case 8u:
				case 9u:
				case 12u:
				case 13u:
				case 14u:
				case 15u:
					break;
				}
			}
			catch
			{
			}
		}

		public static void UpdateActiveWindow()
		{
			try
			{
				if (!_isShuttingDown && _overlayWindow != null && !IsInDialogCooldown() && !_refreshQueued)
				{
					_refreshQueued = true;
					_overlayWindow.Dispatcher.BeginInvoke(DispatcherPriority.Background, (Action)delegate
					{
						_refreshQueued = false;
						UpdatePosition();
					});
				}
			}
			catch
			{
				_refreshQueued = false;
			}
		}

		public static void HideOverlay()
		{
			try
			{
				if (_isShuttingDown || _overlayWindow == null)
				{
					return;
				}
				if (!_overlayWindow.Dispatcher.CheckAccess())
				{
					_overlayWindow.Dispatcher.BeginInvoke(new Action(HideOverlay));
					return;
				}
				_lastOverlayLeft = int.MinValue;
				_lastOverlayTop = int.MinValue;
				IntPtr intPtr = IntPtr.Zero;
				try
				{
					intPtr = new WindowInteropHelper(_overlayWindow).Handle;
				}
				catch
				{
				}
				if (intPtr != IntPtr.Zero)
				{
					if (IsWindowVisible(intPtr))
					{
						ShowWindow(intPtr, 0);
					}
				}
				else if (_overlayWindow.Visibility != Visibility.Hidden)
				{
					_overlayWindow.Visibility = Visibility.Hidden;
				}
			}
			catch
			{
			}
		}

		private static void EnsureWindowAndStartTracking()
		{
			if (_overlayWindow == null)
			{
				_overlayWindow = new System.Windows.Window
				{
					WindowStyle = WindowStyle.None,
					AllowsTransparency = true,
					Background = System.Windows.Media.Brushes.Transparent,
					ShowInTaskbar = false,
					Focusable = false,
					Topmost = false,
					Height = 20.0,
					SizeToContent = SizeToContent.Width,
					ShowActivated = false
				};
				_overlayWindow.SourceInitialized += delegate
				{
					try
					{
						WindowInteropHelper windowInteropHelper = new WindowInteropHelper(_overlayWindow);
						int windowLong = GetWindowLong32(windowInteropHelper.Handle, -20);
						SetWindowLong32(windowInteropHelper.Handle, -20, windowLong | 0x8000000 | 0x80);
						if (_lastWordHwnd != IntPtr.Zero)
						{
							SetOwnerSafe(windowInteropHelper.Handle, _lastWordHwnd);
							_lastOwnerHwnd = _lastWordHwnd;
						}
					}
					catch
					{
					}
				};
				_container = new StackPanel
				{
					Orientation = Orientation.Horizontal,
					VerticalAlignment = VerticalAlignment.Center
				};
				_btnStandardize = new System.Windows.Controls.Border
				{
					CornerRadius = new CornerRadius(3.0),
					Background = new SolidColorBrush(System.Windows.Media.Color.FromArgb(1, 0, 0, 0)),
					Cursor = Cursors.Hand,
					Padding = new Thickness(5.0, 0.0, 5.0, 0.0),
					BorderThickness = new Thickness(1.0),
					BorderBrush = System.Windows.Media.Brushes.Transparent,
					SnapsToDevicePixels = true,
					Height = 20.0
				};
				StackPanel stackPanel = new StackPanel
				{
					Orientation = Orientation.Horizontal,
					VerticalAlignment = VerticalAlignment.Center,
					HorizontalAlignment = HorizontalAlignment.Center
				};
				_iconStandardize = new Path
				{
					Data = Geometry.Parse("M7.5,5.6 L5,7 L6.4,4.5 L5,2 L7.5,3.4 L10,2 L8.6,4.5 L10,7 L7.5,5.6 Z M13.34,12.78 L15.78,10.34 L13.66,8.22 L11.22,10.66 L13.34,12.78 Z M2.5,21.5 L3.91,22.91 L12.28,14.55 L10.87,13.13 L2.5,21.5 Z"),
					Width = 11.0,
					Height = 11.0,
					Stretch = Stretch.Uniform,
					Margin = new Thickness(0.0, 0.0, 4.0, 0.0),
					VerticalAlignment = VerticalAlignment.Center
				};
				stackPanel.Children.Add(_iconStandardize);
				_textStandardize = new TextBlock
				{
					Text = "Chuẩn hoá VB",
					FontSize = 11.0,
					FontWeight = FontWeights.SemiBold,
					VerticalAlignment = VerticalAlignment.Center
				};
				stackPanel.Children.Add(_textStandardize);
				_btnStandardize.Child = stackPanel;
				AttachButtonInteractivity(_btnStandardize, _iconStandardize, _textStandardize, OnStandardizeClick);
				_container.Children.Add(_btnStandardize);
				_divider = new System.Windows.Controls.Border
				{
					Width = 1.0,
					Height = 12.0,
					Margin = new Thickness(2.5, 0.0, 2.5, 0.0),
					VerticalAlignment = VerticalAlignment.Center,
					SnapsToDevicePixels = true
				};
				_container.Children.Add(_divider);
				_btnShortcuts = new System.Windows.Controls.Border
				{
					CornerRadius = new CornerRadius(3.0),
					Background = new SolidColorBrush(System.Windows.Media.Color.FromArgb(1, 0, 0, 0)),
					Cursor = Cursors.Hand,
					Padding = new Thickness(5.0, 0.0, 5.0, 0.0),
					BorderThickness = new Thickness(1.0),
					BorderBrush = System.Windows.Media.Brushes.Transparent,
					SnapsToDevicePixels = true,
					Height = 20.0
				};
				StackPanel stackPanel2 = new StackPanel
				{
					Orientation = Orientation.Horizontal,
					VerticalAlignment = VerticalAlignment.Center,
					HorizontalAlignment = HorizontalAlignment.Center
				};
				_iconShortcuts = new Path
				{
					Data = Geometry.Parse("M20,5 H4 C2.9,5 2,5.9 2,7 V17 C2,18.1 2.9,19 4,19 H20 C21.1,19 22,18.1 22,17 V7 C22,5.9 21.1,5 20,5 Z M11,8 H13 V10 H11 V8 Z M11,11 H13 V13 H11 V11 Z M8,8 H10 V10 H8 V8 Z M8,11 H10 V13 H8 V11 Z M5,11 H7 V13 H5 V11 Z M5,8 H7 V10 H5 V8 Z M16,16 H8 V15 H16 V16 Z M19,13 H17 V11 H19 V13 Z M19,10 H17 V8 H19 V10 Z M16,13 H14 V11 H16 V13 Z M16,10 H14 V8 H16 V10 Z"),
					Width = 12.0,
					Height = 10.0,
					Stretch = Stretch.Uniform,
					Margin = new Thickness(0.0, 0.0, 4.0, 0.0),
					VerticalAlignment = VerticalAlignment.Center
				};
				stackPanel2.Children.Add(_iconShortcuts);
				_textShortcuts = new TextBlock
				{
					Text = "Gợi ý phím tắt",
					FontSize = 11.0,
					FontWeight = FontWeights.SemiBold,
					VerticalAlignment = VerticalAlignment.Center
				};
				stackPanel2.Children.Add(_textShortcuts);
				_btnShortcuts.Child = stackPanel2;
				AttachButtonInteractivity(_btnShortcuts, _iconShortcuts, _textShortcuts, OnShortcutsClick);
				_container.Children.Add(_btnShortcuts);
				_overlayWindow.Content = _container;
				_isDarkTheme = DetectIfDarkThemeFromRegistryOrScreen(0, 0);
				ApplyThemeStyles(_isDarkTheme);
			}
			EnsureWinEventHookInstalled();
			if (_trackerTimer == null)
			{
				_trackerTimer = new DispatcherTimer(DispatcherPriority.Background)
				{
					Interval = TimeSpan.FromMilliseconds(350.0)
				};
				_trackerTimer.Tick += delegate
				{
					UpdatePosition();
				};
				_trackerTimer.Start();
			}
			UpdatePosition();
		}

		private static void ApplyDensityMode(LayoutDensityMode mode)
		{
			if (_currentDensity == mode && _textStandardize != null)
			{
				return;
			}
			_currentDensity = mode;
			if (_textStandardize != null && _textShortcuts != null && _iconStandardize != null && _iconShortcuts != null)
			{
				switch (mode)
				{
				case LayoutDensityMode.Full:
					_textStandardize.Text = "Chuẩn hoá VB";
					_textStandardize.Visibility = Visibility.Visible;
					_iconStandardize.Margin = new Thickness(0.0, 0.0, 4.0, 0.0);
					_textShortcuts.Text = "Gợi ý phím tắt";
					_textShortcuts.Visibility = Visibility.Visible;
					_iconShortcuts.Margin = new Thickness(0.0, 0.0, 4.0, 0.0);
					break;
				case LayoutDensityMode.Compact:
					_textStandardize.Text = "Chuẩn hoá VB";
					_textStandardize.Visibility = Visibility.Visible;
					_iconStandardize.Margin = new Thickness(0.0, 0.0, 4.0, 0.0);
					_textShortcuts.Text = "Phím tắt";
					_textShortcuts.Visibility = Visibility.Visible;
					_iconShortcuts.Margin = new Thickness(0.0, 0.0, 4.0, 0.0);
					break;
				case LayoutDensityMode.Mini:
					_textStandardize.Text = "HNA";
					_textStandardize.Visibility = Visibility.Visible;
					_iconStandardize.Margin = new Thickness(0.0, 0.0, 3.5, 0.0);
					_textShortcuts.Visibility = Visibility.Collapsed;
					_iconShortcuts.Margin = new Thickness(0.0);
					break;
				}
				_overlayWindow?.UpdateLayout();
			}
		}

		private static double GetMeasuredContainerWidth(LayoutDensityMode mode)
		{
			if (_container != null)
			{
				try
				{
					_container.Measure(new System.Windows.Size(double.PositiveInfinity, 20.0));
					if (_container.DesiredSize.Width > 10.0)
					{
						return Math.Ceiling(_container.DesiredSize.Width);
					}
				}
				catch
				{
				}
			}
			return GetEstimatedWidth(mode);
		}

		private static double GetEstimatedWidth(LayoutDensityMode mode)
		{
			switch (mode)
			{
			case LayoutDensityMode.Full:
				return 222.0;
			case LayoutDensityMode.Compact:
				return 176.0;
			case LayoutDensityMode.Mini:
				return 98.0;
			default:
				return 222.0;
			}
		}

		private static void AttachButtonInteractivity(System.Windows.Controls.Border border, Path icon, TextBlock text, Action onClick)
		{
			SolidColorBrush idleHitBg = new SolidColorBrush(System.Windows.Media.Color.FromArgb(1, 0, 0, 0));
			border.MouseEnter += delegate
			{
				if (_isDarkTheme)
				{
					border.Background = new SolidColorBrush(System.Windows.Media.Color.FromArgb(42, byte.MaxValue, byte.MaxValue, byte.MaxValue));
					border.BorderBrush = new SolidColorBrush(System.Windows.Media.Color.FromArgb(75, byte.MaxValue, byte.MaxValue, byte.MaxValue));
					text.Foreground = System.Windows.Media.Brushes.White;
					icon.Fill = new SolidColorBrush(System.Windows.Media.Color.FromRgb(125, 211, 252));
				}
				else
				{
					border.Background = new SolidColorBrush(System.Windows.Media.Color.FromArgb(28, 15, 108, 189));
					border.BorderBrush = new SolidColorBrush(System.Windows.Media.Color.FromArgb(65, 15, 108, 189));
					text.Foreground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(15, 108, 189));
					icon.Fill = new SolidColorBrush(System.Windows.Media.Color.FromRgb(15, 108, 189));
				}
			};
			border.MouseLeave += delegate
			{
				border.Background = idleHitBg;
				border.BorderBrush = System.Windows.Media.Brushes.Transparent;
				ApplyElementTheme(icon, text, _isDarkTheme);
			};
			border.MouseLeftButtonDown += delegate(object s, MouseButtonEventArgs e)
			{
				if (_isDarkTheme)
				{
					border.Background = new SolidColorBrush(System.Windows.Media.Color.FromArgb(68, byte.MaxValue, byte.MaxValue, byte.MaxValue));
				}
				else
				{
					border.Background = new SolidColorBrush(System.Windows.Media.Color.FromArgb(48, 15, 108, 189));
				}
				e.Handled = true;
			};
			border.MouseLeftButtonUp += delegate(object s, MouseButtonEventArgs e)
			{
				border.Background = (_isDarkTheme ? new SolidColorBrush(System.Windows.Media.Color.FromArgb(42, byte.MaxValue, byte.MaxValue, byte.MaxValue)) : new SolidColorBrush(System.Windows.Media.Color.FromArgb(28, 15, 108, 189)));
				e.Handled = true;
				onClick?.Invoke();
			};
		}

		private static void ApplyElementTheme(Path icon, TextBlock text, bool isDark)
		{
			if (icon != null && text != null)
			{
				if (isDark)
				{
					icon.Fill = new SolidColorBrush(System.Windows.Media.Color.FromRgb(56, 189, 248));
					text.Foreground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(248, 250, 252));
				}
				else
				{
					icon.Fill = new SolidColorBrush(System.Windows.Media.Color.FromRgb(15, 108, 189));
					text.Foreground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(30, 41, 59));
				}
			}
		}

		private static void ApplyThemeStyles(bool isDark)
		{
			ApplyElementTheme(_iconStandardize, _textStandardize, isDark);
			ApplyElementTheme(_iconShortcuts, _textShortcuts, isDark);
			if (_divider != null)
			{
				_divider.Background = (isDark ? new SolidColorBrush(System.Windows.Media.Color.FromArgb(65, byte.MaxValue, byte.MaxValue, byte.MaxValue)) : new SolidColorBrush(System.Windows.Media.Color.FromArgb(60, 0, 0, 0)));
			}
			if (_btnStandardize != null)
			{
				_btnStandardize.ToolTip = BuildStandardizeTooltip();
			}
			if (_btnShortcuts != null)
			{
				_btnShortcuts.ToolTip = BuildShortcutsTooltip();
			}
		}

		private static ToolTip BuildStandardizeTooltip()
		{
			ToolTip obj = new ToolTip
			{
				Background = new SolidColorBrush(System.Windows.Media.Color.FromRgb(30, 41, 59)),
				BorderBrush = new SolidColorBrush(System.Windows.Media.Color.FromRgb(71, 85, 105)),
				BorderThickness = new Thickness(1.0),
				Padding = new Thickness(11.0, 8.0, 11.0, 8.0),
				HasDropShadow = true
			};
			StackPanel stackPanel = new StackPanel
			{
				MaxWidth = 260.0
			};
			stackPanel.Children.Add(new TextBlock
			{
				Text = "Chuẩn hoá VB",
				FontWeight = FontWeights.Bold,
				FontSize = 12.0,
				Foreground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(56, 189, 248)),
				Margin = new Thickness(0.0, 0.0, 0.0, 4.0)
			});
			stackPanel.Children.Add(new TextBlock
			{
				Text = "Mở hoặc đóng Bảng điều khiển (Taskpane) Chuẩn hoá thể thức văn bản & Kiểm tra chính tả AI.",
				FontSize = 11.0,
				Foreground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(241, 245, 249)),
				TextWrapping = TextWrapping.Wrap,
				LineHeight = 16.0
			});
			obj.Content = stackPanel;
			return obj;
		}

		private static ToolTip BuildShortcutsTooltip()
		{
			ToolTip obj = new ToolTip
			{
				Background = new SolidColorBrush(System.Windows.Media.Color.FromRgb(30, 41, 59)),
				BorderBrush = new SolidColorBrush(System.Windows.Media.Color.FromRgb(71, 85, 105)),
				BorderThickness = new Thickness(1.0),
				Padding = new Thickness(11.0, 8.0, 11.0, 8.0),
				HasDropShadow = true
			};
			StackPanel stackPanel = new StackPanel
			{
				MaxWidth = 260.0
			};
			stackPanel.Children.Add(new TextBlock
			{
				Text = "Gợi ý phím tắt",
				FontWeight = FontWeights.Bold,
				FontSize = 12.0,
				Foreground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(56, 189, 248)),
				Margin = new Thickness(0.0, 0.0, 0.0, 4.0)
			});
			stackPanel.Children.Add(new TextBlock
			{
				Text = "Mở bảng tra cứu nhanh các phím tắt thông dụng trong Microsoft Word với sơ đồ trực quan và dễ nhớ.",
				FontSize = 11.0,
				Foreground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(241, 245, 249)),
				TextWrapping = TextWrapping.Wrap,
				LineHeight = 16.0
			});
			obj.Content = stackPanel;
			return obj;
		}

		private static void OnStandardizeClick()
		{
			try
			{
				if (Connect.Instance == null)
				{
					return;
				}
				IntPtr lastWordHwnd = _lastWordHwnd;
				if (lastWordHwnd != IntPtr.Zero)
				{
					try
					{
						SetForegroundWindow(lastWordHwnd);
					}
					catch
					{
					}
					Connect.Instance.ToggleTaskPaneForHwnd(lastWordHwnd);
				}
				else
				{
					Connect.Instance.Ribbon_ToggleTaskPane(null);
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("StatusBarFocusButtonManager.OnStandardizeClick Error: " + ex.Message);
			}
		}

		private static void OnShortcutsClick()
		{
			try
			{
				IntPtr lastWordHwnd = _lastWordHwnd;
				if (lastWordHwnd != IntPtr.Zero)
				{
					try
					{
						SetForegroundWindow(lastWordHwnd);
					}
					catch
					{
					}
				}
				Connect.EnsureWpfApplication();
				WordShortcutsDialog.ShowShortcuts(lastWordHwnd);
			}
			catch (Exception ex)
			{
				Trace.WriteLine("StatusBarFocusButtonManager.OnShortcutsClick Error: " + ex.Message);
			}
		}

		private static void GetDpiScale(IntPtr hwnd, out double dpiX, out double dpiY)
		{
			dpiX = 1.0;
			dpiY = 1.0;
			if (hwnd != IntPtr.Zero)
			{
				try
				{
					uint dpiForWindow = GetDpiForWindow(hwnd);
					if (dpiForWindow != 0)
					{
						dpiX = (double)dpiForWindow / 96.0;
						dpiY = (double)dpiForWindow / 96.0;
						return;
					}
				}
				catch
				{
				}
			}
			if (_overlayWindow != null)
			{
				try
				{
					DpiScale dpi = VisualTreeHelper.GetDpi(_overlayWindow);
					if (dpi.DpiScaleX > 0.0 && dpi.DpiScaleY > 0.0)
					{
						dpiX = dpi.DpiScaleX;
						dpiY = dpi.DpiScaleY;
						return;
					}
				}
				catch
				{
				}
			}
			try
			{
				IntPtr dC = GetDC(IntPtr.Zero);
				if (!(dC != IntPtr.Zero))
				{
					return;
				}
				try
				{
					int deviceCaps = GetDeviceCaps(dC, 88);
					int deviceCaps2 = GetDeviceCaps(dC, 90);
					if (deviceCaps > 0 && deviceCaps2 > 0)
					{
						dpiX = (double)deviceCaps / 96.0;
						dpiY = (double)deviceCaps2 / 96.0;
					}
				}
				finally
				{
					ReleaseDC(IntPtr.Zero, dC);
				}
			}
			catch
			{
			}
		}

		private static IntPtr FindWordStatusBar(IntPtr wordHwnd, double dpiY, out RECT sbRect)
		{
			sbRect = default(RECT);
			if (wordHwnd == IntPtr.Zero || !GetWindowRect(wordHwnd, out var winRect))
			{
				return IntPtr.Zero;
			}
			int minH = (int)Math.Round(14.0 * dpiY);
			int maxH = (int)Math.Round(54.0 * dpiY);
			int minW = (int)Math.Round(160.0 * dpiY);
			IntPtr exactMatch = IntPtr.Zero;
			RECT exactRect = default(RECT);
			IntPtr dockBottomHwnd = IntPtr.Zero;
			IntPtr fallbackBottomBar = IntPtr.Zero;
			RECT fallbackRect = default(RECT);
			EnumChildWindows(wordHwnd, delegate(IntPtr hwnd, IntPtr lParam)
			{
				if (!IsWindowVisible(hwnd))
				{
					return true;
				}
				if (!GetWindowRect(hwnd, out var lpRect))
				{
					return true;
				}
				int num = lpRect.Bottom - lpRect.Top;
				if (lpRect.Right - lpRect.Left < minW)
				{
					return true;
				}
				StringBuilder stringBuilder = new StringBuilder(64);
				GetClassName(hwnd, stringBuilder, 64);
				string text = stringBuilder.ToString();
				StringBuilder stringBuilder2 = new StringBuilder(64);
				GetWindowText(hwnd, stringBuilder2, 64);
				string text2 = stringBuilder2.ToString();
				bool flag = text.IndexOf("MsoCommandBar", StringComparison.OrdinalIgnoreCase) >= 0 || text.IndexOf("MsoWorkPane", StringComparison.OrdinalIgnoreCase) >= 0;
				if (flag && text2.IndexOf("Status Bar", StringComparison.OrdinalIgnoreCase) >= 0 && num >= minH && num <= maxH)
				{
					if (exactMatch == IntPtr.Zero || text.IndexOf("MsoCommandBar", StringComparison.OrdinalIgnoreCase) >= 0)
					{
						exactMatch = hwnd;
						exactRect = lpRect;
					}
					return true;
				}
				if (text.IndexOf("MsoCommandBarDock", StringComparison.OrdinalIgnoreCase) >= 0 && text2.IndexOf("MsoDockBottom", StringComparison.OrdinalIgnoreCase) >= 0)
				{
					dockBottomHwnd = hwnd;
				}
				if (num >= minH && num <= maxH && lpRect.Bottom >= winRect.Bottom - (int)Math.Round(24.0 * dpiY) && (text.IndexOf("NetUIHWND", StringComparison.OrdinalIgnoreCase) >= 0 || flag) && (fallbackBottomBar == IntPtr.Zero || lpRect.Bottom >= fallbackRect.Bottom))
				{
					fallbackBottomBar = hwnd;
					fallbackRect = lpRect;
				}
				return true;
			}, IntPtr.Zero);
			if (exactMatch != IntPtr.Zero)
			{
				sbRect = exactRect;
				return exactMatch;
			}
			if (dockBottomHwnd != IntPtr.Zero)
			{
				IntPtr bottomChild = IntPtr.Zero;
				RECT bottomChildRect = default(RECT);
				EnumChildWindows(dockBottomHwnd, delegate(IntPtr ch, IntPtr lp)
				{
					if (!IsWindowVisible(ch))
					{
						return true;
					}
					if (!GetWindowRect(ch, out var lpRect))
					{
						return true;
					}
					int num = lpRect.Bottom - lpRect.Top;
					int num2 = lpRect.Right - lpRect.Left;
					if (num >= minH && num <= maxH && num2 >= minW && (bottomChild == IntPtr.Zero || lpRect.Bottom >= bottomChildRect.Bottom))
					{
						bottomChild = ch;
						bottomChildRect = lpRect;
					}
					return true;
				}, IntPtr.Zero);
				if (bottomChild != IntPtr.Zero)
				{
					sbRect = bottomChildRect;
					return bottomChild;
				}
			}
			if (fallbackBottomBar != IntPtr.Zero)
			{
				sbRect = fallbackRect;
				return fallbackBottomBar;
			}
			return IntPtr.Zero;
		}

		private static StatusBarGapInfo ScanStatusBarGap(IntPtr sbHwnd, IntPtr overlayHwnd, double dpiX)
		{
			StatusBarGapInfo result = new StatusBarGapInfo
			{
				Valid = false
			};
			if (sbHwnd == IntPtr.Zero || !GetWindowRect(sbHwnd, out var lpRect))
			{
				return result;
			}
			int num = lpRect.Right - lpRect.Left;
			int num2 = lpRect.Bottom - lpRect.Top;
			if (num < 200 || num2 < 12 || num > 12000 || num2 > 160)
			{
				return result;
			}
			int num3 = -1;
			int num4 = -1;
			if (overlayHwnd != IntPtr.Zero && IsWindowVisible(overlayHwnd) && GetWindowRect(overlayHwnd, out var lpRect2))
			{
				num3 = Math.Max(0, lpRect2.Left - lpRect.Left - 3);
				num4 = Math.Min(num - 1, lpRect2.Right - lpRect.Left + 3);
			}
			try
			{
				using (Bitmap bitmap = new Bitmap(num, num2, System.Drawing.Imaging.PixelFormat.Format32bppRgb))
				{
					IntPtr dC = GetDC(IntPtr.Zero);
					if (dC == IntPtr.Zero)
					{
						return result;
					}
					try
					{
						using (Graphics graphics = Graphics.FromImage(bitmap))
						{
							IntPtr hdc = graphics.GetHdc();
							try
							{
								if (!BitBlt(hdc, 0, 0, num, num2, dC, lpRect.Left, lpRect.Top, 13369376))
								{
									return result;
								}
							}
							finally
							{
								graphics.ReleaseHdc(hdc);
							}
						}
					}
					finally
					{
						ReleaseDC(IntPtr.Zero, dC);
					}
					BitmapData bitmapData = bitmap.LockBits(new System.Drawing.Rectangle(0, 0, num, num2), ImageLockMode.ReadOnly, System.Drawing.Imaging.PixelFormat.Format32bppRgb);
					try
					{
						int stride = bitmapData.Stride;
						int num5 = Math.Abs(stride) * num2;
						byte[] array = new byte[num5];
						Marshal.Copy(bitmapData.Scan0, array, 0, num5);
						int y = Math.Min(2, num2 - 1);
						if (!TryDetectBackgroundColor(array, stride, num, y, num3, num4, out var bgR, out var bgG, out var bgB))
						{
							return result;
						}
						double num6 = 0.299 * (double)bgR + 0.587 * (double)bgG + 0.114 * (double)bgB;
						result.IsDarkTheme = num6 < 135.0;
						int num7 = Math.Max(2, num2 / 4);
						int num8 = Math.Min(num2 - 3, num2 * 3 / 4);
						bool[] array2 = new bool[num];
						int num9 = 0;
						for (int i = 0; i < num; i++)
						{
							if (num3 >= 0 && i >= num3 && i <= num4)
							{
								continue;
							}
							int num10 = i * 4;
							for (int j = num7; j <= num8; j++)
							{
								int num11 = j * stride + num10;
								byte b = array[num11];
								byte b2 = array[num11 + 1];
								if (Math.Abs(array[num11 + 2] - bgR) + Math.Abs(b2 - bgG) + Math.Abs(b - bgB) > 16)
								{
									array2[i] = true;
									num9++;
									break;
								}
							}
						}
						if (num9 < 12)
						{
							return result;
						}
						int num12 = -1;
						int num13 = 0;
						int num14 = -1;
						for (int k = 0; k < num; k++)
						{
							if (!array2[k])
							{
								if (num14 < 0)
								{
									num14 = k;
								}
							}
							else if (num14 >= 0)
							{
								int num15 = k - num14;
								if (num15 > num13)
								{
									num13 = num15;
									num12 = num14;
								}
								num14 = -1;
							}
						}
						if (num14 >= 0)
						{
							int num16 = num - num14;
							if (num16 > num13)
							{
								num13 = num16;
								num12 = num14;
							}
						}
						int num17 = (int)Math.Round(30.0 * dpiX);
						if (num12 >= 0 && num13 >= num17)
						{
							result.Valid = true;
							result.GapStartPx = num12;
							result.GapEndPx = num12 + num13;
						}
					}
					finally
					{
						bitmap.UnlockBits(bitmapData);
					}
				}
			}
			catch
			{
			}
			return result;
		}

		private static bool TryDetectBackgroundColor(byte[] pixels, int stride, int width, int y, int maskStart, int maskEnd, out int bgR, out int bgG, out int bgB)
		{
			bgR = 243;
			bgG = 243;
			bgB = 243;
			Dictionary<int, int> dictionary = new Dictionary<int, int>();
			int num = 0;
			int num2 = 0;
			int num3 = 11;
			for (int i = 1; i <= num3; i++)
			{
				int num4 = (int)((double)(width * i) / ((double)num3 + 1.0));
				if (num4 >= 0 && num4 < width && (maskStart < 0 || num4 < maskStart || num4 > maskEnd))
				{
					int num5 = y * stride + num4 * 4;
					int num6 = pixels[num5];
					int num7 = pixels[num5 + 1];
					int num8 = (pixels[num5 + 2] << 16) | (num7 << 8) | num6;
					dictionary.TryGetValue(num8, out var value);
					value = (dictionary[num8] = value + 1);
					if (value > num2)
					{
						num2 = value;
						num = num8;
					}
				}
			}
			if (num2 == 0)
			{
				return false;
			}
			bgR = (num >> 16) & 0xFF;
			bgG = (num >> 8) & 0xFF;
			bgB = num & 0xFF;
			return true;
		}

		private static IntPtr FindEnabledTopLevelOpusApp(uint targetPid)
		{
			IntPtr found = IntPtr.Zero;
			EnumWindows(delegate(IntPtr hwnd, IntPtr lParam)
			{
				if (IsWindowVisible(hwnd) && IsWindowEnabled(hwnd))
				{
					GetWindowThreadProcessId(hwnd, out var lpdwProcessId);
					if (lpdwProcessId == targetPid && string.Equals(WordModalDialogGuard.GetWindowClassName(hwnd), "OpusApp", StringComparison.Ordinal))
					{
						found = hwnd;
						return false;
					}
				}
				return true;
			}, IntPtr.Zero);
			return found;
		}

		private static bool HasBlockingDialogOrPopupOnThread(IntPtr wordHwnd, IntPtr overlayHwnd)
		{
			uint targetPid = ((_targetWordPid != 0) ? _targetWordPid : ((uint)Process.GetCurrentProcess().Id));
			return WordModalDialogGuard.IsWordModalDialogOrMenuOpen(overlayHwnd, wordHwnd, targetPid);
		}

		private static void UpdatePosition()
		{
			try
			{
				if (_isShuttingDown || _overlayWindow == null)
				{
					return;
				}
				if (IsInDialogCooldown())
				{
					HideOverlay();
					return;
				}
				IntPtr intPtr = IntPtr.Zero;
				try
				{
					intPtr = new WindowInteropHelper(_overlayWindow).Handle;
				}
				catch
				{
				}
				IntPtr foregroundWindow = GetForegroundWindow();
				if (foregroundWindow == IntPtr.Zero)
				{
					HideOverlay();
					return;
				}
				uint num = ((_targetWordPid != 0) ? _targetWordPid : ((uint)Process.GetCurrentProcess().Id));
				GetWindowThreadProcessId(foregroundWindow, out var lpdwProcessId);
				if (lpdwProcessId != num)
				{
					HideOverlay();
					return;
				}
				IntPtr zero = IntPtr.Zero;
				if (intPtr != IntPtr.Zero && foregroundWindow == intPtr && _lastWordHwnd != IntPtr.Zero)
				{
					zero = _lastWordHwnd;
				}
				else
				{
					IntPtr intPtr2 = GetAncestor(foregroundWindow, 2u);
					if (intPtr2 == IntPtr.Zero)
					{
						intPtr2 = foregroundWindow;
					}
					string windowClassName = WordModalDialogGuard.GetWindowClassName(intPtr2);
					if (string.Equals(windowClassName, "OpusApp", StringComparison.Ordinal))
					{
						zero = intPtr2;
					}
					else
					{
						if ((!string.Equals(windowClassName, "MsoWorkPane", StringComparison.OrdinalIgnoreCase) && !string.Equals(windowClassName, "MsoCommandBar", StringComparison.OrdinalIgnoreCase)) || WordModalDialogGuard.IsWordModalDialogOrMenuOpen(intPtr, IntPtr.Zero, num))
						{
							HideOverlayAndCooldown(450);
							return;
						}
						zero = FindEnabledTopLevelOpusApp(num);
					}
				}
				if (zero == IntPtr.Zero)
				{
					HideOverlay();
				}
				else
				{
					UpdatePositionForWindow(zero);
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("StatusBarFocusButtonManager.UpdatePosition Error: " + ex.Message);
			}
		}

		internal static void UpdatePositionForWindow(IntPtr wordHwnd)
		{
			try
			{
				if (_overlayWindow == null || wordHwnd == IntPtr.Zero)
				{
					return;
				}
				if (IsInDialogCooldown())
				{
					HideOverlay();
					return;
				}
				IntPtr intPtr = IntPtr.Zero;
				try
				{
					intPtr = new WindowInteropHelper(_overlayWindow).Handle;
				}
				catch
				{
				}
				if (IsIconic(wordHwnd) || !IsWindowVisible(wordHwnd) || !IsWindowEnabled(wordHwnd) || HasBlockingDialogOrPopupOnThread(wordHwnd, intPtr))
				{
					HideOverlayAndCooldown(450);
					return;
				}
				if (_lastWordHwnd != wordHwnd)
				{
					_lastWordHwnd = wordHwnd;
					_scanCooldown = 0;
					_lastOverlayLeft = int.MinValue;
					_lastOverlayTop = int.MinValue;
					_cachedGap = default(StatusBarGapInfo);
					if (intPtr != IntPtr.Zero && _lastOwnerHwnd != wordHwnd)
					{
						SetOwnerSafe(intPtr, wordHwnd);
						_lastOwnerHwnd = wordHwnd;
					}
				}
				if (!GetWindowRect(wordHwnd, out var lpRect))
				{
					return;
				}
				bool flag = lpRect.Left != _lastWordWindowRect.Left || lpRect.Top != _lastWordWindowRect.Top || lpRect.Right != _lastWordWindowRect.Right || lpRect.Bottom != _lastWordWindowRect.Bottom;
				_lastWordWindowRect = lpRect;
				GetDpiScale(wordHwnd, out var dpiX, out var dpiY);
				RECT sbRect;
				IntPtr intPtr2 = FindWordStatusBar(wordHwnd, dpiY, out sbRect);
				if (intPtr2 == IntPtr.Zero || sbRect.Bottom - sbRect.Top < (int)(12.0 * dpiY))
				{
					HideOverlay();
					return;
				}
				bool flag2 = sbRect.Left != _lastStatusBarRect.Left || sbRect.Top != _lastStatusBarRect.Top || sbRect.Right != _lastStatusBarRect.Right || sbRect.Bottom != _lastStatusBarRect.Bottom;
				_lastStatusBarRect = sbRect;
				bool flag3 = intPtr == IntPtr.Zero || !IsWindowVisible(intPtr) || _overlayWindow.Visibility != Visibility.Visible;
				_scanCooldown--;
				if (_scanCooldown <= 0 || flag || flag2 || !_cachedGap.Valid)
				{
					_scanCooldown = 43;
					StatusBarGapInfo cachedGap = ScanStatusBarGap(intPtr2, intPtr, dpiX);
					if (cachedGap.Valid)
					{
						_cachedGap = cachedGap;
						if (cachedGap.IsDarkTheme != _isDarkTheme)
						{
							_isDarkTheme = cachedGap.IsDarkTheme;
							ApplyThemeStyles(_isDarkTheme);
						}
					}
					else if (flag3 || flag)
					{
						int sampleScreenX = (sbRect.Left + sbRect.Right) / 2;
						int sampleScreenY = sbRect.Top + 2;
						bool flag4 = DetectIfDarkThemeFromRegistryOrScreen(sampleScreenX, sampleScreenY);
						if (flag4 != _isDarkTheme)
						{
							_isDarkTheme = flag4;
							ApplyThemeStyles(_isDarkTheme);
						}
					}
				}
				double num = (double)sbRect.Left / dpiX;
				double num2 = (double)sbRect.Right / dpiX;
				double num3 = (double)sbRect.Top / dpiY;
				double num4 = (double)(sbRect.Bottom - sbRect.Top) / dpiY;
				double num5;
				double num6;
				if (_cachedGap.Valid)
				{
					num5 = num + (double)_cachedGap.GapStartPx / dpiX + 8.0;
					num6 = num + (double)_cachedGap.GapEndPx / dpiX - 8.0;
				}
				else
				{
					num5 = num + 260.0;
					num6 = num2 - 390.0;
				}
				double num7 = num6 - num5;
				LayoutDensityMode layoutDensityMode;
				if (num7 >= 222.0)
				{
					layoutDensityMode = LayoutDensityMode.Full;
				}
				else if (num7 >= 176.0)
				{
					layoutDensityMode = LayoutDensityMode.Compact;
				}
				else
				{
					if (!(num7 >= 98.0))
					{
						HideOverlay();
						return;
					}
					layoutDensityMode = LayoutDensityMode.Mini;
				}
				ApplyDensityMode(layoutDensityMode);
				double measuredContainerWidth = GetMeasuredContainerWidth(layoutDensityMode);
				if (measuredContainerWidth > num7)
				{
					if (layoutDensityMode == LayoutDensityMode.Full && num7 >= 176.0)
					{
						ApplyDensityMode(LayoutDensityMode.Compact);
						measuredContainerWidth = GetMeasuredContainerWidth(LayoutDensityMode.Compact);
					}
					else if (layoutDensityMode != LayoutDensityMode.Mini && num7 >= 98.0)
					{
						ApplyDensityMode(LayoutDensityMode.Mini);
						measuredContainerWidth = GetMeasuredContainerWidth(LayoutDensityMode.Mini);
					}
					if (measuredContainerWidth > num7)
					{
						HideOverlay();
						return;
					}
				}
				double num8 = Math.Max(num5, num6 - measuredContainerWidth);
				double num9 = num3 + (num4 - 20.0) / 2.0;
				int num10 = (int)Math.Round(num8);
				int num11 = (int)Math.Round(num9);
				bool flag5 = num10 != _lastOverlayLeft || num11 != _lastOverlayTop || flag || flag2;
				if (flag3 || flag5)
				{
					_overlayWindow.Left = num8;
					_overlayWindow.Top = num9;
					_lastOverlayLeft = num10;
					_lastOverlayTop = num11;
				}
				if (!flag3)
				{
					return;
				}
				if (!IsWindowEnabled(wordHwnd) || HasBlockingDialogOrPopupOnThread(wordHwnd, intPtr))
				{
					HideOverlayAndCooldown(450);
					return;
				}
				if (!_overlayWindow.IsLoaded)
				{
					_overlayWindow.Show();
				}
				if (intPtr == IntPtr.Zero)
				{
					try
					{
						intPtr = new WindowInteropHelper(_overlayWindow).Handle;
					}
					catch
					{
					}
				}
				if (intPtr != IntPtr.Zero)
				{
					if (_lastOwnerHwnd != wordHwnd)
					{
						SetOwnerSafe(intPtr, wordHwnd);
						_lastOwnerHwnd = wordHwnd;
					}
					ShowWindow(intPtr, 4);
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("StatusBarFocusButtonManager.UpdatePosition Error: " + ex.Message);
			}
		}

		private static bool DetectIfDarkThemeFromRegistryOrScreen(int sampleScreenX, int sampleScreenY)
		{
			try
			{
				using (RegistryKey registryKey = Registry.CurrentUser.OpenSubKey("Software\\Microsoft\\Office\\16.0\\Common"))
				{
					if (registryKey != null)
					{
						object value = registryKey.GetValue("UI Theme");
						if (value != null)
						{
							switch (Convert.ToInt32(value))
							{
							case 3:
							case 4:
								return true;
							case 0:
							case 5:
								return false;
							case 6:
							{
								using (RegistryKey registryKey2 = Registry.CurrentUser.OpenSubKey("Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize"))
								{
									object obj = registryKey2?.GetValue("AppsUseLightTheme");
									if (obj != null && Convert.ToInt32(obj) == 0)
									{
										return true;
									}
								}
								break;
							}
							}
						}
					}
				}
			}
			catch
			{
			}
			try
			{
				if (sampleScreenX > 0 && sampleScreenY > 0)
				{
					IntPtr dC = GetDC(IntPtr.Zero);
					if (dC != IntPtr.Zero)
					{
						try
						{
							uint pixel = GetPixel(dC, sampleScreenX, sampleScreenY);
							if (pixel != uint.MaxValue)
							{
								int num = (int)(pixel & 0xFF);
								int num2 = (int)((pixel >> 8) & 0xFF);
								int num3 = (int)((pixel >> 16) & 0xFF);
								return 0.299 * (double)num + 0.587 * (double)num2 + 0.114 * (double)num3 < 135.0;
							}
						}
						finally
						{
							ReleaseDC(IntPtr.Zero, dC);
						}
					}
				}
			}
			catch
			{
			}
			return false;
		}
	}
}
