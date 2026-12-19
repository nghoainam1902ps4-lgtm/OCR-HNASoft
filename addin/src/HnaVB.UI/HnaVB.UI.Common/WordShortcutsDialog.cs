#define TRACE
using System;
using System.Diagnostics;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;

namespace HnaVB.UI.Common;

public partial class WordShortcutsDialog : Window, IComponentConnector
{
	private static WordShortcutsDialog _currentDialog;

	public WordShortcutsViewModel ViewModel { get; }

	public WordShortcutsDialog()
	{
		InitializeComponent();
		ViewModel = new WordShortcutsViewModel();
		base.DataContext = ViewModel;
		base.PreviewKeyDown += WordShortcutsDialog_PreviewKeyDown;
	}

	private void WordShortcutsDialog_PreviewKeyDown(object sender, KeyEventArgs e)
	{
		try
		{
			if (e.Key == Key.Escape)
			{
				Close();
				e.Handled = true;
				return;
			}
			Key key = ((e.Key == Key.System) ? e.SystemKey : e.Key);
			if (key != Key.LeftCtrl && key != Key.RightCtrl && key != Key.LeftShift && key != Key.RightShift && key != Key.LeftAlt && key != Key.RightAlt && ViewModel.HighlightMatchedKey(key, Keyboard.Modifiers) != null)
			{
				e.Handled = true;
			}
		}
		catch (Exception ex)
		{
			Trace.WriteLine("WordShortcutsDialog_PreviewKeyDown Error: " + ex.Message);
		}
	}

	public static void ShowShortcuts(IntPtr ownerHwnd = default(IntPtr))
	{
		try
		{
			if (_currentDialog != null && _currentDialog.IsLoaded)
			{
				_currentDialog.Activate();
				_currentDialog.Focus();
				return;
			}
			WordShortcutsDialog dialog = new WordShortcutsDialog();
			_currentDialog = dialog;
			dialog.Closed += delegate
			{
				if (_currentDialog == dialog)
				{
					_currentDialog = null;
				}
			};
			if (ownerHwnd == IntPtr.Zero)
			{
				try
				{
					ownerHwnd = Process.GetCurrentProcess().MainWindowHandle;
				}
				catch
				{
				}
			}
			if (ownerHwnd != IntPtr.Zero)
			{
				try
				{
					new WindowInteropHelper(dialog).Owner = ownerHwnd;
				}
				catch
				{
				}
			}
			dialog.ShowDialog();
		}
		catch (Exception ex)
		{
			Trace.WriteLine("ShowShortcuts Error: " + ex.Message);
		}
	}

	private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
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

	private void Close_Click(object sender, RoutedEventArgs e)
	{
		Close();
	}
}
