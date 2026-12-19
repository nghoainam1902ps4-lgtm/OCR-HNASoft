using System;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;
using System.Windows.Media;
using HnaVB.UI.Common;

namespace HnaVB.UI.TaskPane;

public partial class QuickGuideDialog : Window, IComponentConnector
{
	private int _currentTabIndex;

	public Action OpenFormatConfigAction { get; set; }

	public Action OpenAgencyManageAction { get; set; }

	public Action OpenTemplateLibraryAction { get; set; }

	public Action OpenDetailedPdfGuideAction { get; set; }

	public Action<bool> DismissCallback { get; set; }

	public bool DontShowAgain => ChkDontShowAgain.IsChecked == true;

	public QuickGuideDialog()
	{
		InitializeComponent();
		SwitchTab(0);
	}

	public QuickGuideDialog(int initialTabIndex)
		: this()
	{
		SwitchTab(initialTabIndex);
	}

	public void SwitchTab(int tabIndex)
	{
		_currentTabIndex = ((tabIndex == 1) ? 1 : 0);
		SolidColorBrush background = (SolidColorBrush)new BrushConverter().ConvertFrom("#AE1C3F");
		SolidColorBrush white = Brushes.White;
		SolidColorBrush transparent = Brushes.Transparent;
		SolidColorBrush solidColorBrush = (SolidColorBrush)new BrushConverter().ConvertFrom("#475569");
		if (_currentTabIndex == 0)
		{
			if (ScrollTab0 != null)
			{
				ScrollTab0.Visibility = Visibility.Visible;
			}
			if (ScrollTab1 != null)
			{
				ScrollTab1.Visibility = Visibility.Collapsed;
			}
			if (TabBg0 != null)
			{
				TabBg0.Background = background;
			}
			if (TabIcon0 != null)
			{
				TabIcon0.Fill = white;
			}
			if (TabText0 != null)
			{
				TabText0.Foreground = white;
				TabText0.FontWeight = FontWeights.Bold;
			}
			if (TabBg1 != null)
			{
				TabBg1.Background = transparent;
			}
			if (TabIcon1 != null)
			{
				TabIcon1.Fill = solidColorBrush;
			}
			if (TabText1 != null)
			{
				TabText1.Foreground = solidColorBrush;
				TabText1.FontWeight = FontWeights.SemiBold;
			}
			if (TxtNextStep != null)
			{
				TxtNextStep.Text = "Xem Bước 2: Quản lý mẫu";
			}
		}
		else
		{
			if (ScrollTab0 != null)
			{
				ScrollTab0.Visibility = Visibility.Collapsed;
			}
			if (ScrollTab1 != null)
			{
				ScrollTab1.Visibility = Visibility.Visible;
			}
			if (TabBg0 != null)
			{
				TabBg0.Background = transparent;
			}
			if (TabIcon0 != null)
			{
				TabIcon0.Fill = solidColorBrush;
			}
			if (TabText0 != null)
			{
				TabText0.Foreground = solidColorBrush;
				TabText0.FontWeight = FontWeights.SemiBold;
			}
			if (TabBg1 != null)
			{
				TabBg1.Background = background;
			}
			if (TabIcon1 != null)
			{
				TabIcon1.Fill = white;
			}
			if (TabText1 != null)
			{
				TabText1.Foreground = white;
				TabText1.FontWeight = FontWeights.Bold;
			}
			if (TxtNextStep != null)
			{
				TxtNextStep.Text = "Quay lại Bước 1: Cấu hình";
			}
		}
	}

	private void BtnTab0_Click(object sender, MouseButtonEventArgs e)
	{
		SwitchTab(0);
	}

	private void BtnTab1_Click(object sender, MouseButtonEventArgs e)
	{
		SwitchTab(1);
	}

	private void BtnNextStep_Click(object sender, MouseButtonEventArgs e)
	{
		if (_currentTabIndex == 0)
		{
			SwitchTab(1);
		}
		else
		{
			SwitchTab(0);
		}
	}

	private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
	{
		if (e.ButtonState == MouseButtonState.Pressed)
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

	private void BtnClose_Click(object sender, RoutedEventArgs e)
	{
		DismissCallback?.Invoke(DontShowAgain);
		Close();
	}

	private void BtnDismiss_Click(object sender, RoutedEventArgs e)
	{
		DismissCallback?.Invoke(DontShowAgain);
		Close();
	}

	private void BtnOpenFormatConfig_Click(object sender, RoutedEventArgs e)
	{
		DismissCallback?.Invoke(DontShowAgain);
		Close();
		OpenFormatConfigAction?.Invoke();
	}

	private void BtnOpenAgencyManage_Click(object sender, RoutedEventArgs e)
	{
		DismissCallback?.Invoke(DontShowAgain);
		Close();
		OpenAgencyManageAction?.Invoke();
	}

	private void BtnOpenTemplateLibrary_Click(object sender, RoutedEventArgs e)
	{
		DismissCallback?.Invoke(DontShowAgain);
		Close();
		OpenTemplateLibraryAction?.Invoke();
	}

	private void BtnOpenDetailedPdfGuide_Click(object sender, RoutedEventArgs e)
	{
		if (OpenDetailedPdfGuideAction != null)
		{
			OpenDetailedPdfGuideAction();
			return;
		}
		IntPtr ownerHwnd = IntPtr.Zero;
		try
		{
			ownerHwnd = new WindowInteropHelper(this).Handle;
		}
		catch
		{
		}
		UserGuideHelper.OpenUserGuidePdf(ownerHwnd);
	}
}
