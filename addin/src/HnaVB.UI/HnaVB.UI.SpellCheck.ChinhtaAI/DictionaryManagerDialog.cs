#define TRACE
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;
using System.Windows.Media;
using HnaVB.UI.Common;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public partial class DictionaryManagerDialog : Window, IComponentConnector
{
	private static DictionaryManagerDialog _currentDialog;

	private bool _isWrongWordTab;

	private List<string> _allCorrectWords = new List<string>();

	private List<string> _allWrongWords = new List<string>();

	private List<string> _filteredWords = new List<string>();

	public DictionaryManagerDialog(bool openWrongWordTab = false)
	{
		InitializeComponent();
		_isWrongWordTab = openWrongWordTab;
		base.Loaded += DictionaryManagerDialog_Loaded;
	}

	private void DictionaryManagerDialog_Loaded(object sender, RoutedEventArgs e)
	{
		try
		{
			ChinhtaAICustomDictionary.Load();
			ChinhtaAIWrongWordDictionary.Load();
			UpdateTabVisuals();
			ReloadData();
			txtSearch.Focus();
		}
		catch (Exception ex)
		{
			Trace.WriteLine("[DictionaryManagerDialog] Loaded error: " + ex);
			ModernMessageDialog.ShowError("Lỗi nạp danh sách từ điển: " + ex.Message, "Lỗi", new WindowInteropHelper(this).Handle);
		}
	}

	private void UpdateTabVisuals()
	{
		if (_isWrongWordTab)
		{
			btnTabWrong.Background = Brushes.White;
			txtTabWrongTitle.FontWeight = FontWeights.Bold;
			txtTabWrongTitle.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#DC2626"));
			badgeWrongCount.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FEF2F2"));
			lblBadgeWrong.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#DC2626"));
			btnTabCorrect.Background = Brushes.Transparent;
			txtTabCorrectTitle.FontWeight = FontWeights.SemiBold;
			txtTabCorrectTitle.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#64748B"));
			badgeCorrectCount.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F1F5F9"));
			lblBadgeCorrect.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#64748B"));
		}
		else
		{
			btnTabCorrect.Background = Brushes.White;
			txtTabCorrectTitle.FontWeight = FontWeights.Bold;
			txtTabCorrectTitle.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#AE1C3F"));
			badgeCorrectCount.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FBECEF"));
			lblBadgeCorrect.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#AE1C3F"));
			btnTabWrong.Background = Brushes.Transparent;
			txtTabWrongTitle.FontWeight = FontWeights.SemiBold;
			txtTabWrongTitle.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#64748B"));
			badgeWrongCount.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F1F5F9"));
			lblBadgeWrong.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#64748B"));
		}
	}

	private void ReloadData()
	{
		_allCorrectWords = ChinhtaAICustomDictionary.GetAllWords() ?? new List<string>();
		_allWrongWords = ChinhtaAIWrongWordDictionary.GetAllWords() ?? new List<string>();
		lblBadgeCorrect.Text = $"{_allCorrectWords.Count:N0} từ";
		lblBadgeWrong.Text = $"{_allWrongWords.Count:N0} từ";
		ApplyFilter();
	}

	private void ApplyFilter()
	{
		List<string> list = (_isWrongWordTab ? _allWrongWords : _allCorrectWords);
		string query = txtSearch.Text?.Trim();
		if (string.IsNullOrEmpty(query))
		{
			_filteredWords = new List<string>(list);
		}
		else
		{
			_filteredWords = list.Where((string w) => w.IndexOf(query, StringComparison.CurrentCultureIgnoreCase) >= 0).ToList();
		}
		lstWords.ItemsSource = null;
		lstWords.ItemsSource = _filteredWords;
		if (_filteredWords.Count == 0)
		{
			panelEmptyState.Visibility = Visibility.Visible;
		}
		else
		{
			panelEmptyState.Visibility = Visibility.Collapsed;
		}
		lblStats.Text = $"Hiển thị {_filteredWords.Count:N0} / {list.Count:N0} từ";
		btnDelete.IsEnabled = lstWords.SelectedItem != null;
	}

	private void BtnTabCorrect_Click(object sender, RoutedEventArgs e)
	{
		if (_isWrongWordTab)
		{
			_isWrongWordTab = false;
			UpdateTabVisuals();
			ApplyFilter();
		}
	}

	private void BtnTabWrong_Click(object sender, RoutedEventArgs e)
	{
		if (!_isWrongWordTab)
		{
			_isWrongWordTab = true;
			UpdateTabVisuals();
			ApplyFilter();
		}
	}

	private void TxtSearch_TextChanged(object sender, TextChangedEventArgs e)
	{
		string text = txtSearch.Text;
		lblSearchPlaceholder.Visibility = ((!string.IsNullOrEmpty(text)) ? Visibility.Collapsed : Visibility.Visible);
		btnClearSearch.Visibility = (string.IsNullOrEmpty(text) ? Visibility.Collapsed : Visibility.Visible);
		ApplyFilter();
	}

	private void BtnClearSearch_Click(object sender, RoutedEventArgs e)
	{
		txtSearch.Text = string.Empty;
		txtSearch.Focus();
	}

	private void LstWords_SelectionChanged(object sender, SelectionChangedEventArgs e)
	{
		btnDelete.IsEnabled = lstWords.SelectedItem != null;
	}

	private void LstWords_MouseDoubleClick(object sender, MouseButtonEventArgs e)
	{
		if (lstWords.SelectedItem is string text && !string.IsNullOrWhiteSpace(text))
		{
			try
			{
				Clipboard.SetText(text);
				lblStats.Text = "Đã sao chép vào bộ nhớ tạm: \"" + text + "\"";
			}
			catch
			{
			}
		}
	}

	private void BtnAddWord_Click(object sender, RoutedEventArgs e)
	{
		IntPtr handle = new WindowInteropHelper(this).Handle;
		if (AddWordDialog.Show(null, _isWrongWordTab, handle) == true)
		{
			ReloadData();
		}
	}

	private void BtnDelete_Click(object sender, RoutedEventArgs e)
	{
		if (!(lstWords.SelectedItem is string text) || string.IsNullOrWhiteSpace(text))
		{
			ModernMessageDialog.ShowWarning("Vui lòng chọn từ cần xóa trong danh sách.", "Thông báo", new WindowInteropHelper(this).Handle);
			return;
		}
		string text2 = (_isWrongWordTab ? "từ điển lỗi (tusai.txt)" : "từ điển riêng (tudung.txt)");
		if (!ModernMessageDialog.ShowConfirm("Bạn có chắc chắn muốn xóa từ \"" + text + "\" khỏi " + text2 + " không?", "Xác nhận xóa từ", "Xóa từ", "Hủy bỏ", new WindowInteropHelper(this).Handle))
		{
			return;
		}
		try
		{
			if (_isWrongWordTab)
			{
				ChinhtaAIWrongWordDictionary.Remove(text);
			}
			else
			{
				ChinhtaAICustomDictionary.Remove(text);
			}
			ChinhtaWorkerClient.Instance.ReloadDictionaries();
			ReloadData();
		}
		catch (Exception ex)
		{
			ModernMessageDialog.ShowError("Lỗi khi xóa từ: " + ex.Message, "Lỗi", new WindowInteropHelper(this).Handle);
		}
	}

	private void BtnRefresh_Click(object sender, RoutedEventArgs e)
	{
		try
		{
			ChinhtaAICustomDictionary.Load();
			ChinhtaAIWrongWordDictionary.Load();
			ReloadData();
		}
		catch (Exception ex)
		{
			ModernMessageDialog.ShowError("Lỗi làm mới từ điển: " + ex.Message, "Lỗi", new WindowInteropHelper(this).Handle);
		}
	}

	private void Header_MouseDown(object sender, MouseButtonEventArgs e)
	{
		if (e.ChangedButton == MouseButton.Left && e.LeftButton == MouseButtonState.Pressed)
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
		Close();
	}

	protected override void OnKeyDown(KeyEventArgs e)
	{
		base.OnKeyDown(e);
		if (e.Key == Key.Escape)
		{
			Close();
		}
	}

	public static bool? Show(IntPtr ownerHwnd = default(IntPtr), bool openWrongWordTab = false)
	{
		ChinhtaAIService.EnsureWpfApplication();
		if (_currentDialog != null && _currentDialog.IsLoaded)
		{
			try
			{
				if (_currentDialog.WindowState == WindowState.Minimized)
				{
					_currentDialog.WindowState = WindowState.Normal;
				}
				_currentDialog.Activate();
				_currentDialog.Focus();
			}
			catch
			{
			}
			return null;
		}
		IntPtr intPtr = ChinhtaAIService.ResolveOwnerHwnd(ownerHwnd);
		DictionaryManagerDialog dlg = new DictionaryManagerDialog(openWrongWordTab);
		_currentDialog = dlg;
		dlg.Closed += delegate
		{
			if (_currentDialog == dlg)
			{
				_currentDialog = null;
			}
		};
		if (intPtr != IntPtr.Zero)
		{
			try
			{
				new WindowInteropHelper(dlg).Owner = intPtr;
				dlg.WindowStartupLocation = WindowStartupLocation.CenterOwner;
			}
			catch
			{
				dlg.WindowStartupLocation = WindowStartupLocation.CenterScreen;
			}
		}
		else
		{
			dlg.WindowStartupLocation = WindowStartupLocation.CenterScreen;
		}
		return dlg.ShowDialog();
	}
}
