using System;
using System.Diagnostics;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using HnaVB.Core.Common;

namespace HnaVB.UI.Common;

public partial class AboutAppDialog : Window
{
	private const string Phone = "0972173064";

	public AboutAppDialog()
	{
		InitializeComponent();
		TxtVersionBadge.Text = Constants.VersionBadge;
	}

	public static void ShowAbout(IntPtr ownerHwnd = default(IntPtr))
	{
		AboutAppDialog dialog = new AboutAppDialog();
		if (ownerHwnd != IntPtr.Zero)
		{
			new WindowInteropHelper(dialog).Owner = ownerHwnd;
			dialog.WindowStartupLocation = WindowStartupLocation.CenterOwner;
		}
		dialog.ShowDialog();
	}

	private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
	{
		if (e.ButtonState == MouseButtonState.Pressed)
		{
			DragMove();
		}
	}

	private void OpenZalo_Click(object sender, RoutedEventArgs e)
	{
		try
		{
			Process.Start(new ProcessStartInfo("https://zalo.me/" + Phone) { UseShellExecute = true });
		}
		catch (Exception ex)
		{
			Note("Không mở được trình duyệt: " + ex.Message);
		}
	}

	private void CopyPhone_Click(object sender, RoutedEventArgs e)
	{
		try
		{
			Clipboard.SetText(Phone);
			Note("Đã chép số điện thoại.");
		}
		catch (Exception)
		{
			Note("Không chép được. Số điện thoại: " + Phone);
		}
	}

	private void Note(string text)
	{
		TxtFeedback.Text = text;
		TxtFeedback.Visibility = Visibility.Visible;
	}

	private void Close_Click(object sender, RoutedEventArgs e)
	{
		Close();
	}
}
