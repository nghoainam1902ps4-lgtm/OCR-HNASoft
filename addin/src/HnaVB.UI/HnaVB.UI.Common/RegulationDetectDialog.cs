using System;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;

namespace HnaVB.UI.Common;

public partial class RegulationDetectDialog : Window, IComponentConnector
{
	public bool Applied { get; private set; }

	public RegulationDetectDialog()
	{
		InitializeComponent();
	}

	public RegulationDetectDialog(RulePackType rulePack, string agency = null, string docNumber = null, RulePackConfig config = null)
	{
		InitializeComponent();
		Applied = false;
		txtAgency.Text = (string.IsNullOrEmpty(agency) ? "(Được nhận diện tự động từ tài liệu)" : agency);
		txtDocNumber.Text = (string.IsNullOrEmpty(docNumber) ? "(Được nhận diện tự động từ tài liệu)" : docNumber);
		if (config != null)
		{
			txtRegulationName.Text = config.Name;
			txtTypography.Text = $"{config.FontName} {config.FontSize:0.#}pt, dãn dòng {config.LineSpacing}, cách đoạn {config.SpacingAfterPt:0.#}pt, thụt dòng {config.FirstLineIndentCm * 10f:0.#} mm";
			txtMargins.Text = $"Trên {config.MarginTopMm:0.#}, Dưới {config.MarginBottomMm:0.#}, Trái {config.MarginLeftMm:0.#}, Phải {config.MarginRightMm:0.#} mm";
		}
		else if (rulePack == RulePackType.HD05_VPTW)
		{
			txtRegulationName.Text = "2. Văn bản Đảng (Hướng dẫn 05-HD/VPTW)";
			txtTypography.Text = "Font Times New Roman 14pt, Dãn dòng Exactly 20pt, Cách đoạn 0pt, Trích yếu 5 gạch";
			txtMargins.Text = "Trên 20, Dưới 20, Trái 30, Phải 15 mm (Chuẩn HĐ 05)";
		}
		else
		{
			txtRegulationName.Text = "1. Văn bản Hành chính (Nghị định 30/2020/NĐ-CP)";
			txtTypography.Text = "Font Times New Roman 14pt, Dãn dòng 1.15 lines, Cách đoạn 6pt, Thụt dòng 10mm";
			txtMargins.Text = "Trên 20, Dưới 20, Trái 30, Phải 15-20 mm (Chuẩn NĐ 30)";
		}
	}

	private void BtnApply_Click(object sender, RoutedEventArgs e)
	{
		Applied = true;
		base.DialogResult = true;
		Close();
	}

	private void BtnClose_Click(object sender, RoutedEventArgs e)
	{
		Applied = false;
		base.DialogResult = false;
		Close();
	}

	private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
	{
		if (e.LeftButton == MouseButtonState.Pressed)
		{
			DragMove();
		}
	}

	public static bool ShowDetectResult(RulePackType rulePack, string agency = null, string docNumber = null, IntPtr? ownerHwnd = null, RulePackConfig config = null)
	{
		RegulationDetectDialog regulationDetectDialog = new RegulationDetectDialog(rulePack, agency, docNumber, config);
		if (ownerHwnd.HasValue && ownerHwnd.Value != IntPtr.Zero)
		{
			try
			{
				new WindowInteropHelper(regulationDetectDialog).Owner = ownerHwnd.Value;
			}
			catch
			{
			}
		}
		regulationDetectDialog.ShowDialog();
		return regulationDetectDialog.Applied;
	}
}
