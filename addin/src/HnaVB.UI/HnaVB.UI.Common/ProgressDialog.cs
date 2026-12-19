using System;
using System.Security.Permissions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Threading;

namespace HnaVB.UI.Common;

public partial class ProgressDialog : Window, IComponentConnector
{
	private static readonly SolidColorBrush BrushDoneBg;

	private static readonly SolidColorBrush BrushDoneBorder;

	private static readonly SolidColorBrush BrushDoneFg;

	private static readonly SolidColorBrush BrushActiveBg;

	private static readonly SolidColorBrush BrushActiveBorder;

	private static readonly SolidColorBrush BrushActiveFg;

	private static readonly SolidColorBrush BrushPendingBg;

	private static readonly SolidColorBrush BrushPendingBorder;

	private static readonly SolidColorBrush BrushPendingFg;

	public double CurrentFillRatio
	{
		get
		{
			if (colFill == null || colEmpty == null)
			{
				return 0.0;
			}
			double value = colFill.Width.Value;
			double value2 = colEmpty.Width.Value;
			double num = value + value2;
			if (!(num > 0.0))
			{
				return 0.0;
			}
			return value / num * 100.0;
		}
	}

	public bool IsCancelRequested { get; private set; }

	public event Action CancelRequested;

	static ProgressDialog()
	{
		BrushDoneBg = new SolidColorBrush(Color.FromArgb(byte.MaxValue, 220, 252, 231));
		BrushDoneBorder = new SolidColorBrush(Color.FromArgb(byte.MaxValue, 134, 239, 172));
		BrushDoneFg = new SolidColorBrush(Color.FromArgb(byte.MaxValue, 21, 128, 61));
		BrushActiveBg = new SolidColorBrush(Color.FromArgb(byte.MaxValue, 239, 246, byte.MaxValue));
		BrushActiveBorder = new SolidColorBrush(Color.FromArgb(byte.MaxValue, 147, 197, 253));
		BrushActiveFg = new SolidColorBrush(Color.FromArgb(byte.MaxValue, 29, 78, 216));
		BrushPendingBg = new SolidColorBrush(Color.FromArgb(0, 0, 0, 0));
		BrushPendingBorder = new SolidColorBrush(Color.FromArgb(byte.MaxValue, 241, 245, 249));
		BrushPendingFg = new SolidColorBrush(Color.FromArgb(byte.MaxValue, 148, 163, 184));
		BrushDoneBg.Freeze();
		BrushDoneBorder.Freeze();
		BrushDoneFg.Freeze();
		BrushActiveBg.Freeze();
		BrushActiveBorder.Freeze();
		BrushActiveFg.Freeze();
		BrushPendingBg.Freeze();
		BrushPendingBorder.Freeze();
		BrushPendingFg.Freeze();
	}

	public ProgressDialog()
	{
		InitializeComponent();
	}

	public ProgressDialog(string title, string statusMessage = "")
		: this()
	{
		if (!string.IsNullOrEmpty(title))
		{
			lblTitle.Text = title;
		}
		if (!string.IsNullOrEmpty(statusMessage))
		{
			lblStatus.Text = statusMessage;
		}
		UpdateMilestones(0);
	}

	public void UpdateProgress(int percent, string statusMessage, string title = null)
	{
		if (!base.Dispatcher.CheckAccess())
		{
			base.Dispatcher.Invoke(delegate
			{
				UpdateProgress(percent, statusMessage, title);
			});
			return;
		}
		if (percent < 0)
		{
			percent = 0;
		}
		if (percent > 100)
		{
			percent = 100;
		}
		if (!string.IsNullOrEmpty(title))
		{
			lblTitle.Text = title;
		}
		if (!string.IsNullOrEmpty(statusMessage))
		{
			lblStatus.Text = statusMessage;
		}
		lblPercent.Text = $"{percent}%";
		if (colFill != null && colEmpty != null)
		{
			if (percent <= 0)
			{
				colFill.Width = new GridLength(0.0, GridUnitType.Star);
				colEmpty.Width = new GridLength(100.0, GridUnitType.Star);
				if (barFill != null)
				{
					barFill.Visibility = Visibility.Collapsed;
				}
			}
			else
			{
				if (barFill != null)
				{
					barFill.Visibility = Visibility.Visible;
				}
				colFill.Width = new GridLength(percent, GridUnitType.Star);
				colEmpty.Width = new GridLength(Math.Max(0, 100 - percent), GridUnitType.Star);
			}
		}
		UpdateMilestones(percent);
		UpdateLayout();
		DoEvents();
	}

	private void UpdateMilestones(int percent)
	{
		try
		{
			UpdateMilestoneItem(itemM1, iconM1, labelM1, percent, 0, 15);
			UpdateMilestoneItem(itemM2, iconM2, labelM2, percent, 15, 30);
			UpdateMilestoneItem(itemM3, iconM3, labelM3, percent, 30, 50);
			UpdateMilestoneItem(itemM4, iconM4, labelM4, percent, 50, 75);
			UpdateMilestoneItem(itemM5, iconM5, labelM5, percent, 75, 88);
			UpdateMilestoneItem(itemM6, iconM6, labelM6, percent, 88, 100);
		}
		catch
		{
		}
	}

	private void UpdateMilestoneItem(Border border, TextBlock icon, TextBlock label, int percent, int startPct, int endPct)
	{
		if (border != null && icon != null && label != null)
		{
			if (percent >= endPct || percent >= 100)
			{
				border.Background = BrushDoneBg;
				border.BorderBrush = BrushDoneBorder;
				icon.Text = "✔";
				icon.Foreground = BrushDoneFg;
				label.Foreground = BrushDoneFg;
				label.FontWeight = FontWeights.SemiBold;
			}
			else if (percent >= startPct)
			{
				border.Background = BrushActiveBg;
				border.BorderBrush = BrushActiveBorder;
				icon.Text = "➤";
				icon.Foreground = BrushActiveFg;
				label.Foreground = BrushActiveFg;
				label.FontWeight = FontWeights.Bold;
			}
			else
			{
				border.Background = BrushPendingBg;
				border.BorderBrush = BrushPendingBorder;
				icon.Text = "○";
				icon.Foreground = BrushPendingFg;
				label.Foreground = BrushPendingFg;
				label.FontWeight = FontWeights.Normal;
			}
		}
	}

	public void EnableCancel(bool enabled)
	{
		if (btnCancel != null)
		{
			btnCancel.Visibility = ((!enabled) ? Visibility.Collapsed : Visibility.Visible);
		}
	}

	private void BtnCancel_Click(object sender, RoutedEventArgs e)
	{
		if (IsCancelRequested)
		{
			return;
		}
		IsCancelRequested = true;
		btnCancel.IsEnabled = false;
		btnCancel.Content = "Đang dừng...";
		lblHint.Text = "Sẽ dừng ngay sau bước đang chạy...";
		Action action = this.CancelRequested;
		if (action == null)
		{
			return;
		}
		try
		{
			action();
		}
		catch
		{
		}
	}

	private void Window_MouseDown(object sender, MouseButtonEventArgs e)
	{
		if (e.LeftButton == MouseButtonState.Pressed)
		{
			try
			{
				DragMove();
			}
			catch
			{
			}
		}
	}

	public void CloseProgress()
	{
		if (!base.Dispatcher.CheckAccess())
		{
			base.Dispatcher.Invoke(CloseProgress);
			return;
		}
		try
		{
			Close();
		}
		catch
		{
		}
	}

	[SecurityPermission(SecurityAction.Demand, Flags = SecurityPermissionFlag.UnmanagedCode)]
	public static void DoEvents()
	{
		DispatcherFrame dispatcherFrame = new DispatcherFrame();
		Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new DispatcherOperationCallback(ExitFrame), dispatcherFrame);
		Dispatcher.PushFrame(dispatcherFrame);
	}

	private static object ExitFrame(object frame)
	{
		((DispatcherFrame)frame).Continue = false;
		return null;
	}
}
