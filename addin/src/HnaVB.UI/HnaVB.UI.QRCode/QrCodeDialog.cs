using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Microsoft.Win32;

namespace HnaVB.UI.QRCode;

public partial class QrCodeDialog : Window, IComponentConnector
{
	private static readonly System.Windows.Media.Brush ActiveSwatchBrush = new SolidColorBrush(System.Windows.Media.Color.FromRgb(37, 99, 235));

	private readonly Action<Bitmap, float> _onInsertToWord;

	private readonly DispatcherTimer _toastTimer;

	private Bitmap _currentBitmap;

	private System.Drawing.Image _logoImage;

	private bool _isInitializing = true;

	[DllImport("gdi32.dll")]
	private static extern bool DeleteObject(IntPtr hObject);

	public QrCodeDialog(string initialText = "", Action<Bitmap, float> onInsertToWord = null)
	{
		InitializeComponent();
		_onInsertToWord = onInsertToWord;
		_toastTimer = new DispatcherTimer
		{
			Interval = TimeSpan.FromSeconds(2.8)
		};
		_toastTimer.Tick += delegate
		{
			_toastTimer.Stop();
			borderFooterToast.Visibility = Visibility.Collapsed;
			panelFooterTip.Visibility = Visibility.Visible;
		};
		if (!string.IsNullOrWhiteSpace(initialText))
		{
			txtQrContent.Text = initialText.Trim();
		}
		else
		{
			txtQrContent.Text = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc";
		}
		txtCharCount.Text = $"{txtQrContent.Text.Length} ký tự";
		UpdateSwatchHighlights(panelFgSwatches, txtFgHex.Text);
		UpdateSwatchHighlights(panelBgSwatches, txtBgHex.Text);
		ApplyTransparentVisualState();
		_isInitializing = false;
		UpdateQrCode();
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
		Close();
	}

	private void TxtQrContent_TextChanged(object sender, TextChangedEventArgs e)
	{
		if (txtCharCount != null && txtQrContent != null)
		{
			txtCharCount.Text = $"{txtQrContent.Text.Length} ký tự";
		}
		if (!_isInitializing)
		{
			UpdateQrCode();
		}
	}

	private void TxtFgHex_TextChanged(object sender, TextChangedEventArgs e)
	{
		if (!_isInitializing)
		{
			string text = txtFgHex.Text.Trim();
			if (TryParseHexColor(text, out var color))
			{
				borderFgColor.Background = new SolidColorBrush(System.Windows.Media.Color.FromRgb(color.R, color.G, color.B));
				UpdateSwatchHighlights(panelFgSwatches, "#" + text.TrimStart('#'));
				UpdateQrCode();
			}
			else
			{
				UpdateSwatchHighlights(panelFgSwatches, null);
			}
		}
	}

	private void TxtBgHex_TextChanged(object sender, TextChangedEventArgs e)
	{
		if (!_isInitializing)
		{
			string text = txtBgHex.Text.Trim();
			if (TryParseHexColor(text, out var color))
			{
				borderBgColor.Background = new SolidColorBrush(System.Windows.Media.Color.FromRgb(color.R, color.G, color.B));
				UpdateSwatchHighlights(panelBgSwatches, "#" + text.TrimStart('#'));
				UpdateQrCode();
			}
			else
			{
				UpdateSwatchHighlights(panelBgSwatches, null);
			}
		}
	}

	private void BtnQuickFgColor_Click(object sender, RoutedEventArgs e)
	{
		if (sender is Button { Tag: string tag })
		{
			txtFgHex.Text = tag;
		}
	}

	private void BtnQuickBgColor_Click(object sender, RoutedEventArgs e)
	{
		if (chkTransparent.IsChecked == true)
		{
			chkTransparent.IsChecked = false;
		}
		if (sender is Button { Tag: string tag })
		{
			txtBgHex.Text = tag;
		}
	}

	private void ChkTransparent_Changed(object sender, RoutedEventArgs e)
	{
		ApplyTransparentVisualState();
		if (!_isInitializing)
		{
			UpdateQrCode();
		}
	}

	private void ShapeOption_Checked(object sender, RoutedEventArgs e)
	{
		if (!_isInitializing)
		{
			UpdateQrCode();
		}
	}

	private void CboEcc_SelectionChanged(object sender, SelectionChangedEventArgs e)
	{
		if (!_isInitializing)
		{
			UpdateQrCode();
		}
	}

	private void BtnPasteClipboard_Click(object sender, RoutedEventArgs e)
	{
		try
		{
			if (Clipboard.ContainsText())
			{
				txtQrContent.Text = Clipboard.GetText();
			}
		}
		catch (Exception)
		{
			ShowFooterToast("Chưa dán được: bộ nhớ tạm đang bận, bấm lại sau vài giây");
		}
	}

	private void BtnClearText_Click(object sender, RoutedEventArgs e)
	{
		txtQrContent.Text = "";
		txtQrContent.Focus();
	}

	private void BtnBrowseLogo_Click(object sender, RoutedEventArgs e)
	{
		OpenFileDialog openFileDialog = new OpenFileDialog
		{
			Title = "Chọn ảnh biểu trưng (Logo) cho mã QR",
			Filter = "Tệp hình ảnh (*.png;*.jpg;*.jpeg;*.ico;*.bmp)|*.png;*.jpg;*.jpeg;*.ico;*.bmp|Tất cả tệp (*.*)|*.*"
		};
		if (openFileDialog.ShowDialog() != true)
		{
			return;
		}
		try
		{
			using (MemoryStream stream = new MemoryStream(File.ReadAllBytes(openFileDialog.FileName)))
			{
				_logoImage?.Dispose();
				using System.Drawing.Image original = System.Drawing.Image.FromStream(stream);
				_logoImage = new Bitmap(original);
			}
			BitmapImage bitmapImage = new BitmapImage();
			bitmapImage.BeginInit();
			bitmapImage.UriSource = new Uri(openFileDialog.FileName);
			bitmapImage.CacheOption = BitmapCacheOption.OnLoad;
			bitmapImage.EndInit();
			imgLogoPreview.Source = bitmapImage;
			imgLogoPreview.Visibility = Visibility.Visible;
			imgLogoPlaceholder.Visibility = Visibility.Collapsed;
			btnRemoveLogo.Visibility = Visibility.Visible;
			btnRemoveLogo.IsEnabled = true;
			lblLogoInfo.Text = Path.GetFileName(openFileDialog.FileName);
			if (cboEccLevel.SelectedIndex < 2)
			{
				cboEccLevel.SelectedIndex = 3;
			}
			else
			{
				UpdateQrCode();
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Không thể tải ảnh logo: " + ex.Message, "Lỗi nạp ảnh", MessageBoxButton.OK, MessageBoxImage.Exclamation);
		}
	}

	private void BtnRemoveLogo_Click(object sender, RoutedEventArgs e)
	{
		_logoImage?.Dispose();
		_logoImage = null;
		imgLogoPreview.Source = null;
		imgLogoPreview.Visibility = Visibility.Collapsed;
		imgLogoPlaceholder.Visibility = Visibility.Visible;
		btnRemoveLogo.IsEnabled = false;
		btnRemoveLogo.Visibility = Visibility.Collapsed;
		lblLogoInfo.Text = "Chưa gắn biểu trưng • Khuyên dùng PNG nền trong suốt";
		UpdateQrCode();
	}

	private QrModuleShape GetSelectedModuleShape()
	{
		if (rbModCircle != null && rbModCircle.IsChecked == true)
		{
			return QrModuleShape.Circle;
		}
		if (rbModRounded != null && rbModRounded.IsChecked == true)
		{
			return QrModuleShape.Rounded;
		}
		return QrModuleShape.Square;
	}

	private QrEyeShape GetSelectedEyeShape()
	{
		if (rbEyeCircle != null && rbEyeCircle.IsChecked == true)
		{
			return QrEyeShape.Circle;
		}
		if (rbEyeRounded != null && rbEyeRounded.IsChecked == true)
		{
			return QrEyeShape.Rounded;
		}
		return QrEyeShape.Square;
	}

	private QrEccLevel GetSelectedEccLevel()
	{
		if (cboEccLevel?.SelectedItem is ComboBoxItem comboBoxItem)
		{
			switch (comboBoxItem.Tag as string)
			{
			case "Low":
				return QrEccLevel.Low;
			case "Quartile":
				return QrEccLevel.Quartile;
			case "High":
				return QrEccLevel.High;
			}
		}
		return QrEccLevel.Medium;
	}

	private void ApplyTransparentVisualState()
	{
		if (chkTransparent != null)
		{
			bool valueOrDefault = chkTransparent.IsChecked == true;
			if (txtBgHex != null)
			{
				txtBgHex.IsEnabled = !valueOrDefault;
				txtBgHex.Opacity = (valueOrDefault ? 0.45 : 1.0);
			}
			if (borderBgColor != null)
			{
				borderBgColor.Opacity = (valueOrDefault ? 0.35 : 1.0);
			}
			if (borderBgCheckerOverlay != null)
			{
				borderBgCheckerOverlay.Visibility = ((!valueOrDefault) ? Visibility.Collapsed : Visibility.Visible);
			}
			if (panelBgSwatches != null)
			{
				panelBgSwatches.Opacity = (valueOrDefault ? 0.45 : 1.0);
			}
			if (borderQrCanvas != null)
			{
				borderQrCanvas.Background = (valueOrDefault ? ((System.Windows.Media.Brush)FindResource("CheckerboardBrush")) : System.Windows.Media.Brushes.White);
			}
		}
	}

	private static void UpdateSwatchHighlights(Panel container, string activeHex)
	{
		if (container == null)
		{
			return;
		}
		foreach (object child in container.Children)
		{
			if (child is Button { Tag: string tag } button)
			{
				bool flag = !string.IsNullOrEmpty(activeHex) && string.Equals(tag, activeHex, StringComparison.OrdinalIgnoreCase);
				button.BorderBrush = (flag ? ActiveSwatchBrush : System.Windows.Media.Brushes.Transparent);
			}
		}
	}

	private void UpdateQrCode()
	{
		if (_isInitializing)
		{
			return;
		}
		try
		{
			string text = txtQrContent.Text;
			if (string.IsNullOrWhiteSpace(text))
			{
				text = " ";
			}
			System.Drawing.Color foregroundColor = System.Drawing.Color.FromArgb(0, 51, 102);
			if (TryParseHexColor(txtFgHex.Text, out var color))
			{
				foregroundColor = color;
			}
			System.Drawing.Color backgroundColor = System.Drawing.Color.White;
			if (TryParseHexColor(txtBgHex.Text, out var color2))
			{
				backgroundColor = color2;
			}
			QrModuleShape selectedModuleShape = GetSelectedModuleShape();
			QrEyeShape selectedEyeShape = GetSelectedEyeShape();
			QrEccLevel selectedEccLevel = GetSelectedEccLevel();
			bool valueOrDefault = chkTransparent.IsChecked == true;
			QrCodeOptions options = new QrCodeOptions
			{
				Text = text,
				ForegroundColor = foregroundColor,
				BackgroundColor = backgroundColor,
				TransparentBackground = valueOrDefault,
				ModuleShape = selectedModuleShape,
				EyeShape = selectedEyeShape,
				EccLevel = selectedEccLevel,
				PixelsPerModule = 12,
				MarginModules = 3,
				CenterLogo = _logoImage,
				LogoSizePercent = 20
			};
			_currentBitmap?.Dispose();
			_currentBitmap = QRCodeEngine.GenerateBitmap(options);
			imgQrPreview.Source = ConvertBitmapToSource(_currentBitmap);
			QrEccLevel num = ((_logoImage != null && selectedEccLevel < QrEccLevel.Quartile) ? QrEccLevel.High : selectedEccLevel);
			lblEccPill.Text = "ECC " + num switch
			{
				QrEccLevel.High => "H", 
				QrEccLevel.Quartile => "Q", 
				QrEccLevel.Low => "L", 
				_ => "M", 
			};
			lblQrDimensions.Text = (valueOrDefault ? $"{_currentBitmap.Width} × {_currentBitmap.Height} px • Nền trong suốt" : $"{_currentBitmap.Width} × {_currentBitmap.Height} px • PNG");
		}
		catch (Exception ex)
		{
			lblQrDimensions.Text = "Không thể tạo mã: " + ex.Message;
		}
	}

	private void ShowFooterToast(string message)
	{
		_toastTimer.Stop();
		txtFooterToast.Text = message;
		panelFooterTip.Visibility = Visibility.Collapsed;
		borderFooterToast.Visibility = Visibility.Visible;
		_toastTimer.Start();
	}

	private static bool TryParseHexColor(string hex, out System.Drawing.Color color)
	{
		color = System.Drawing.Color.Black;
		if (string.IsNullOrWhiteSpace(hex))
		{
			return false;
		}
		hex = hex.Trim().TrimStart('#');
		if (hex.Length == 6)
		{
			try
			{
				int red = Convert.ToInt32(hex.Substring(0, 2), 16);
				int green = Convert.ToInt32(hex.Substring(2, 2), 16);
				int blue = Convert.ToInt32(hex.Substring(4, 2), 16);
				color = System.Drawing.Color.FromArgb(red, green, blue);
				return true;
			}
			catch
			{
				return false;
			}
		}
		return false;
	}

	private static BitmapSource ConvertBitmapToSource(Bitmap bitmap)
	{
		if (bitmap == null)
		{
			return null;
		}
		IntPtr hbitmap = bitmap.GetHbitmap();
		try
		{
			return Imaging.CreateBitmapSourceFromHBitmap(hbitmap, IntPtr.Zero, Int32Rect.Empty, BitmapSizeOptions.FromEmptyOptions());
		}
		finally
		{
			DeleteObject(hbitmap);
		}
	}

	private void BtnInsertToWord_Click(object sender, RoutedEventArgs e)
	{
		if (_currentBitmap == null)
		{
			MessageBox.Show("Chưa có mã QR để chèn vào văn bản.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Asterisk);
			return;
		}
		float result = 2.5f;
		if (cboWordSize.SelectedItem is ComboBoxItem { Tag: string tag })
		{
			float.TryParse(tag, NumberStyles.Any, CultureInfo.InvariantCulture, out result);
		}
		if (result <= 0.5f)
		{
			result = 2.5f;
		}
		try
		{
			_onInsertToWord?.Invoke(_currentBitmap, result);
			Close();
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi chèn vào Word: " + ex.Message, "Lỗi", MessageBoxButton.OK, MessageBoxImage.Hand);
		}
	}

	private void BtnCopyClipboard_Click(object sender, RoutedEventArgs e)
	{
		if (_currentBitmap == null)
		{
			return;
		}
		try
		{
			// không «chốt» vào bộ nhớ tạm (copy: false): bước đó hay báo lỗi dù ảnh đã chép được; ảnh còn dán được khi Word đang mở
			Clipboard.SetDataObject(new DataObject(DataFormats.Bitmap, ConvertBitmapToSource(_currentBitmap)), copy: false);
			ShowFooterToast("Đã sao chép ảnh mã QR vào Clipboard (Ctrl+V để dán)");
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi sao chép ảnh: " + ex.Message, "Lỗi", MessageBoxButton.OK, MessageBoxImage.Exclamation);
		}
	}

	private void BtnSaveAsPng_Click(object sender, RoutedEventArgs e)
	{
		if (_currentBitmap == null)
		{
			return;
		}
		SaveFileDialog saveFileDialog = new SaveFileDialog
		{
			Title = "Lưu ảnh mã QR Code",
			Filter = "Tệp hình ảnh PNG (*.png)|*.png|Tệp JPEG (*.jpg)|*.jpg|Tệp Bitmap (*.bmp)|*.bmp",
			FileName = "QRCode_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".png"
		};
		if (saveFileDialog.ShowDialog() != true)
		{
			return;
		}
		try
		{
			ImageFormat format = ImageFormat.Png;
			switch (Path.GetExtension(saveFileDialog.FileName).ToLowerInvariant())
			{
			case ".jpg":
			case ".jpeg":
				format = ImageFormat.Jpeg;
				break;
			case ".bmp":
				format = ImageFormat.Bmp;
				break;
			}
			_currentBitmap.Save(saveFileDialog.FileName, format);
			ShowFooterToast("Đã lưu ảnh: " + Path.GetFileName(saveFileDialog.FileName));
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi lưu tệp ảnh: " + ex.Message, "Lỗi", MessageBoxButton.OK, MessageBoxImage.Hand);
		}
	}

	protected override void OnClosed(EventArgs e)
	{
		base.OnClosed(e);
		_toastTimer.Stop();
		_currentBitmap?.Dispose();
		_logoImage?.Dispose();
	}
}
