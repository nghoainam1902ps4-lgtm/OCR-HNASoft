using System;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;
using System.Windows.Media;
using HnaVB.UI.Common;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public partial class AddWordDialog : Window, IComponentConnector
{
	private static AddWordDialog _currentDialog;

	private bool _isWrongWord;

	public bool IsWrongWord
	{
		get
		{
			return _isWrongWord;
		}
		set
		{
			_isWrongWord = value;
			UpdateUiMode();
		}
	}

	public string AddedWord { get; private set; }

	public AddWordDialog(string initialWord = null, bool isWrongWord = false)
	{
		InitializeComponent();
		_isWrongWord = isWrongWord;
		UpdateUiMode();
		if (!string.IsNullOrWhiteSpace(initialWord))
		{
			txtWord.Text = initialWord.Trim();
			txtWord.SelectAll();
		}
		base.Loaded += delegate
		{
			txtWord.Focus();
		};
	}

	private void UpdateUiMode()
	{
		if (_isWrongWord)
		{
			badgeIcon.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#EF4444"));
			pathIcon.Data = (Geometry)FindResource("IconWarning");
			lblHeaderTitle.Text = "THÊM TỪ SAI VÀO TỪ ĐIỂN";
			lblHeaderSubtitle.Text = "Các từ được thêm sẽ luôn bị AI đánh dấu khi soát lỗi";
			btnTabCorrect.Background = Brushes.Transparent;
			txtTabCorrect.FontWeight = FontWeights.SemiBold;
			txtTabCorrect.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#64748B"));
			pathCorrectIcon.Fill = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#64748B"));
			btnTabWrong.Background = Brushes.White;
			txtTabWrong.FontWeight = FontWeights.Bold;
			txtTabWrong.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#DC2626"));
			pathWrongIcon.Fill = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#DC2626"));
			cardGuidance.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FEF2F2"));
			cardGuidance.BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FCA5A5"));
			pathGuidanceIcon.Fill = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#DC2626"));
			lblGuidanceText.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#991B1B"));
			lblGuidanceText.Text = "Từ này sẽ được lưu vào từ điển lỗi (tusai.txt). Khi kiểm tra văn bản, AI sẽ lập tức đánh dấu từ này là lỗi chính tả.";
			btnAdd.Content = "Thêm từ sai";
		}
		else
		{
			badgeIcon.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#AE1C3F"));
			pathIcon.Data = (Geometry)FindResource("IconCheckCircle");
			lblHeaderTitle.Text = "THÊM TỪ ĐÚNG VÀO TỪ ĐIỂN";
			lblHeaderSubtitle.Text = "Các từ được thêm sẽ luôn được AI ghi nhận là chuẩn xác";
			btnTabCorrect.Background = Brushes.White;
			txtTabCorrect.FontWeight = FontWeights.Bold;
			txtTabCorrect.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#AE1C3F"));
			pathCorrectIcon.Fill = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#AE1C3F"));
			btnTabWrong.Background = Brushes.Transparent;
			txtTabWrong.FontWeight = FontWeights.SemiBold;
			txtTabWrong.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#64748B"));
			pathWrongIcon.Fill = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#64748B"));
			cardGuidance.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FBECEF"));
			cardGuidance.BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F3CFD8"));
			pathGuidanceIcon.Fill = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#AE1C3F"));
			lblGuidanceText.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#0369A1"));
			lblGuidanceText.Text = "Từ này sẽ được lưu vào từ điển riêng (tudung.txt). Khi kiểm tra văn bản, AI sẽ luôn xem từ này là chuẩn xác và không báo lỗi.";
			btnAdd.Content = "Thêm từ đúng";
		}
	}

	private void BtnTabCorrect_Click(object sender, RoutedEventArgs e)
	{
		IsWrongWord = false;
		txtWord.Focus();
	}

	private void BtnTabWrong_Click(object sender, RoutedEventArgs e)
	{
		IsWrongWord = true;
		txtWord.Focus();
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

	private void BtnCancel_Click(object sender, RoutedEventArgs e)
	{
		base.DialogResult = false;
		Close();
	}

	private void BtnAdd_Click(object sender, RoutedEventArgs e)
	{
		IntPtr handle = new WindowInteropHelper(this).Handle;
		string text = txtWord.Text?.Trim();
		if (string.IsNullOrWhiteSpace(text))
		{
			ModernMessageDialog.ShowWarning("Vui lòng nhập từ hoặc cụm từ cần thêm.", "Thông báo", handle);
			txtWord.Focus();
			return;
		}
		try
		{
			if (_isWrongWord)
			{
				ChinhtaAIWrongWordDictionary.Add(text);
				AddedWord = text;
				ModernMessageDialog.ShowSuccess("Đã thêm từ \"" + text + "\" vào danh sách từ sai (tusai.txt).", "Thành công", handle);
			}
			else
			{
				ChinhtaAICustomDictionary.Add(text);
				AddedWord = text;
				ModernMessageDialog.ShowSuccess("Đã thêm từ \"" + text + "\" vào danh sách từ đúng (tudung.txt).", "Thành công", handle);
			}
			ChinhtaWorkerClient.Instance.ReloadDictionaries();
			base.DialogResult = true;
			Close();
		}
		catch (Exception ex)
		{
			ModernMessageDialog.ShowError("Lỗi khi thêm từ vào từ điển: " + ex.Message, "Lỗi", handle);
		}
	}

	protected override void OnKeyDown(KeyEventArgs e)
	{
		base.OnKeyDown(e);
		if (e.Key == Key.Escape)
		{
			base.DialogResult = false;
			Close();
		}
	}

	public static bool? Show(string initialWord = null, bool isWrongWord = false, IntPtr ownerHwnd = default(IntPtr))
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
		AddWordDialog dialog = new AddWordDialog(initialWord, isWrongWord);
		_currentDialog = dialog;
		dialog.Closed += delegate
		{
			if (_currentDialog == dialog)
			{
				_currentDialog = null;
			}
		};
		if (intPtr != IntPtr.Zero)
		{
			try
			{
				new WindowInteropHelper(dialog).Owner = intPtr;
				dialog.WindowStartupLocation = WindowStartupLocation.CenterOwner;
			}
			catch
			{
				dialog.WindowStartupLocation = WindowStartupLocation.CenterScreen;
			}
		}
		else
		{
			dialog.WindowStartupLocation = WindowStartupLocation.CenterScreen;
		}
		return dialog.ShowDialog();
	}
}
