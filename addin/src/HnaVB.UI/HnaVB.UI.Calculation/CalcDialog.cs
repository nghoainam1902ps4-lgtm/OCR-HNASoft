using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using HnaVB.Core.Calculation;
using HnaVB.Core.Common;
using OcrTiengViet.KieuUI;

namespace HnaVB.UI.Calculation;

/// <summary>Các mức làm tròn trong hai cửa sổ Tính Toán.</summary>
internal static class RoundChoices
{
	private static readonly KeyValuePair<string, int?>[] All =
	{
		new("Đến hàng đơn vị", 0), new("2 số lẻ", 2), new("4 số lẻ", 4), new("Đến hàng nghìn", -3), new("Không làm tròn", null)
	};

	public static string[] Names => All.Select(x => x.Key).ToArray();

	public static int? Places(int index) => All[Math.Max(index, 0)].Value;

	public static int IndexOf(int? places) => Math.Max(Array.FindIndex(All, x => x.Value == places), 0);
}

/// <summary>Tính một phép tính: lấy từ chỗ đang bôi đen, hoặc gõ vào.</summary>
public partial class CalcDialog : Window
{
	private static readonly List<string> History = new();

	private readonly CalcSettings settings;

	private readonly VndReadingOptions options;

	private readonly string original;

	private bool ready, roundChosen, percentChosen;

	public ExpressionResult Result { get; private set; }

	/// <summary>Chữ sẽ chèn: kết quả, kèm «đồng», «Bằng chữ» nếu chọn.</summary>
	public string Output { get; private set; } = "";

	public InsertMode Mode { get; private set; }

	/// <summary>Phép tính trong cửa sổ; khác chữ đang bôi đen nếu người dùng đã sửa.</summary>
	public string ExpressionText => txtExpression.Text.Trim();

	public bool IsEdited => original != null && ExpressionText != original.Trim();

	/// <summary>selected: phép tính đang bôi đen; null = máy tính nhanh, chèn vào chỗ con trỏ.</summary>
	public CalcDialog(string selected, CalcSettings settings, VndReadingOptions options)
	{
		InitializeComponent();
		this.settings = settings;
		this.options = options;
		original = selected;
		cboRound.ItemsSource = RoundChoices.Names;
		cboRound.SelectedIndex = 0;
		rdoAppend.Content = selected != null ? "Chèn “= kết quả” ngay sau phép tính" : "Chèn cả phép tính và kết quả";
		rdoReplace.Content = selected != null ? "Thay phép tính bằng kết quả" : "Chỉ chèn kết quả";
		if (selected != null)
		{
			txtSubtitle.Text = "Phép tính lấy từ chỗ đang bôi đen, sửa được";
		}
		else
		{
			chkQuick.Visibility = Visibility.Collapsed;
			lstHistory.ItemsSource = History.ToList();
			pnlHistory.Visibility = History.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
		}
		InsertMode mode = selected == null && settings.Mode == InsertMode.Append ? InsertMode.Replace : settings.Mode;
		(mode == InsertMode.Append ? rdoAppend : mode == InsertMode.Replace ? rdoReplace : rdoCopy).IsChecked = true;
		chkDong.IsChecked = settings.Dong;
		chkWords.IsChecked = settings.Words;
		chkQuick.IsChecked = settings.Quick;
		chkNoSign.IsChecked = settings.NoSign;
		txtExpression.Text = selected ?? "";
		ready = true;
		Recalculate();
		Loaded += delegate
		{
			txtExpression.Focus();
			txtExpression.CaretIndex = txtExpression.Text.Length;
		};
	}

	/// <summary>Chèn ngay theo lựa chọn đã nhớ; trả về false khi cần hỏi: tính không được, số mập mờ, hay văn bản đang ghi kết quả khác.</summary>
	public static bool TryQuick(string selected, CalcSettings settings, VndReadingOptions options, out ExpressionResult result, out string output)
	{
		output = "";
		result = Core.Calculation.Expression.Evaluate(selected);
		if (!settings.Quick || result.Error != null || result.IsUnclear || result.Written.Length > 0)
		{
			return false;
		}
		if (result.LooksLikeRatio && !result.IsPercent && settings.Percent == null)
		{
			return false;                                                // «190 : 200»: chưa biết muốn 0,95 hay 95%
		}
		output = settings.PercentFor(result) ? CalcText.Percent(result.PercentValue, 2, !settings.NoSign) : CalcText.Compose(VnNumber.Round(result.Value, result.AutoPlaces), settings.Dong, settings.Words, options);
		return true;
	}

	private void Recalculate()
	{
		if (!ready)
		{
			return;
		}
		Result = Core.Calculation.Expression.Evaluate(txtExpression.Text, rdoThousand.IsChecked == true);
		bool ok = Result.Error == null;
		pnlUnclear.Visibility = ok && Result.IsUnclear ? Visibility.Visible : Visibility.Collapsed;
		if (Result.IsUnclear)
		{
			txtUnclear.Text = "“" + Result.UnclearText + "” có thể hiểu hai cách. Bạn muốn:";
			rdoDecimal.Content = VnNumber.Format(Result.UnclearFirst) + " (dấu phẩy ngăn phần lẻ)";
			rdoThousand.Content = VnNumber.Format(Result.UnclearSecond) + " (dấu phẩy ngăn hàng nghìn)";
		}
		btnOk.IsEnabled = ok;
		string note = "";
		bool percent = UpdatePercent();
		chkNoSign.Visibility = percent ? Visibility.Visible : Visibility.Collapsed;
		chkNoSign.Content = "Chỉ ghi số, không ghi dấu % phía sau" + (percent ? " (" + CalcText.Percent(Result.PercentValue, 2, false) + ")" : "");
		chkDong.IsEnabled = chkWords.IsEnabled = !percent;
		if (!ok)
		{
			bool empty = txtExpression.Text.Trim().Length == 0;
			txtReading.Text = empty ? "Ví dụ: 17.350.000 x 8,5%" : Result.Error;
			txtResult.Text = "…";
			txtWords.Text = "";
			Output = "";
		}
		else
		{
			if (!roundChosen)
			{
				ready = false;
				cboRound.SelectedIndex = RoundChoices.IndexOf(percent ? 2 : Result.AutoPlaces);
				ready = true;
			}
			int? places = RoundChoices.Places(cboRound.SelectedIndex);
			decimal full = percent ? Result.PercentValue : Result.Value;
			decimal value = percent ? CalcText.RoundPercent(full, places) : VnNumber.Round(full, places);
			string sign = percent && chkNoSign.IsChecked != true ? "%" : "", words = percent ? null : CalcText.InWords(value, options);
			txtReading.Text = "Hiểu là: " + Result.Reading;
			txtResult.Text = VnNumber.Format(value) + sign;
			txtWords.Text = words ?? (!percent && chkWords.IsChecked == true ? "Kết quả có phần lẻ nên không ghi bằng chữ." : "");
			decimal exact = VnNumber.Round(full, null);
			if (exact != value)
			{
				note = "Đã làm tròn. Trước khi làm tròn: " + VnNumber.Format(exact) + sign + ".";
			}
			if (Result.Written.Length > 0)
			{
				ExpressionResult written = Core.Calculation.Expression.Evaluate(Result.Written);
				decimal wrote = written.Error != null ? 0m : percent && written.IsPercent ? written.PercentValue : written.Value;
				bool same = written.Error == null && (wrote == value || wrote == exact);
				note = (same ? "Kết quả đang ghi trong văn bản là đúng." : "Văn bản đang ghi “" + Result.Written + "”, khác kết quả. Chèn sẽ thay số đó.") + (note.Length > 0 ? "\n" + note : "");
			}
			Output = percent ? txtResult.Text : CalcText.Compose(value, chkDong.IsChecked == true, chkWords.IsChecked == true, options);
		}
		txtNote.Text = note;
		pnlNote.Visibility = note.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
		btnOk.Content = rdoCopy.IsChecked == true ? "Sao chép" : "Chèn vào văn bản";
	}

	/// <summary>Ô «Ghi kết quả dạng %» chỉ hiện khi phép tính có chia; trả về đang chọn dạng phần trăm hay không.</summary>
	private bool UpdatePercent()
	{
		chkPercent.Visibility = Result.CanPercent ? Visibility.Visible : Visibility.Collapsed;
		if (!Result.CanPercent)
		{
			percentChosen = false;
			return false;
		}
		ready = false;
		if (!percentChosen)
		{
			chkPercent.IsChecked = settings.PercentFor(Result);
		}
		chkPercent.Content = "Ghi kết quả dạng % (" + CalcText.Percent(Result.PercentValue, 2) + ")";
		ready = true;
		return chkPercent.IsChecked == true;
	}

	private void Percent_Changed(object sender, RoutedEventArgs e)
	{
		if (ready)
		{
			percentChosen = true;
			Recalculate();
		}
	}

	private void Expression_TextChanged(object sender, TextChangedEventArgs e) => Recalculate();

	private void Unclear_Changed(object sender, RoutedEventArgs e) => Recalculate();

	private void Option_Changed(object sender, RoutedEventArgs e)
	{
		if (ready && sender == cboRound)
		{
			roundChosen = true;
		}
		Recalculate();
	}

	private void History_Click(object sender, MouseButtonEventArgs e)
	{
		string line = (string)((TextBlock)sender).DataContext;
		txtExpression.Text = line.Substring(0, line.LastIndexOf('=')).Trim();
		txtExpression.CaretIndex = txtExpression.Text.Length;
		txtExpression.Focus();
	}

	private void Ok_Click(object sender, RoutedEventArgs e)
	{
		if (Result?.Error != null || Output.Length == 0)
		{
			return;
		}
		Mode = rdoCopy.IsChecked == true ? InsertMode.Copy : rdoReplace.IsChecked == true ? InsertMode.Replace : InsertMode.Append;
		if (Mode == InsertMode.Copy)
		{
			string error = BoNhoTam.Chep(Output);
			if (error != null)
			{
				txtNote.Text = error;
				pnlNote.Visibility = Visibility.Visible;
				return;
			}
		}
		if (original != null)
		{
			settings.Mode = Mode;
			settings.Quick = chkQuick.IsChecked == true && Mode != InsertMode.Copy;
		}
		if (Result.LooksLikeRatio && !Result.IsPercent)
		{
			settings.Percent = chkPercent.IsChecked == true;
		}
		if (chkNoSign.Visibility == Visibility.Visible)
		{
			settings.NoSign = chkNoSign.IsChecked == true;
		}
		settings.Dong = chkDong.IsChecked == true;
		settings.Words = chkWords.IsChecked == true;
		settings.Save();
		string line = ExpressionText.Split('=')[0].Trim().TrimEnd('.', ',', ';') + " = " + txtResult.Text;
		History.Remove(line);
		History.Insert(0, line);
		if (History.Count > 5)
		{
			History.RemoveAt(5);
		}
		DialogResult = true;
	}

	private void Close_Click(object sender, RoutedEventArgs e) => Close();

	private void Window_PreviewKeyDown(object sender, KeyEventArgs e)
	{
		if (e.Key == Key.Escape)
		{
			Close();
		}
	}

	private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
	{
		if (e.LeftButton == MouseButtonState.Pressed)
		{
			DragMove();
		}
	}

	public bool ShowFor(IntPtr owner)
	{
		if (owner != IntPtr.Zero)
		{
			new WindowInteropHelper(this).Owner = owner;
		}
		return ShowDialog() == true;
	}
}
