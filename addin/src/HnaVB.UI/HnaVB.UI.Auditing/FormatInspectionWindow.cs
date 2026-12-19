using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Auditing;
using HnaVB.Core.Enums;
using HnaVB.Core.Personalization;
using HnaVB.Core.Serialization;
using HnaVB.UI.Common;
using HnaVB.WordEngine.Auditing;

namespace HnaVB.UI.Auditing;

public partial class FormatInspectionWindow : System.Windows.Window, IComponentConnector
{
	private readonly FormatInspectionViewModel _viewModel;

	private readonly Document _doc;

	private readonly RulePackType _rulePack;

	private readonly PrintLayoutMode _layoutMode;

	private readonly UserPersonalization _personalization;

	public bool IsApplied { get; private set; }

	public int AppliedCount { get; private set; }

	public FormatInspectionWindow()
	{
		InitializeComponent();
	}

	public FormatInspectionWindow(FormatInspectionViewModel viewModel)
		: this()
	{
		_viewModel = viewModel;
		base.DataContext = _viewModel;
	}

	public FormatInspectionWindow(Document doc, RulePackType rulePack, PrintLayoutMode layoutMode, UserPersonalization personalization = null)
		: this()
	{
		_doc = doc;
		_rulePack = rulePack;
		_layoutMode = layoutMode;
		_personalization = personalization ?? new JsonProfileRepository().LoadPersonalization();
		if (_doc != null)
		{
			FormatInspectionReport report = FormatInspectionEngine.InspectDocument(_doc, _rulePack, _layoutMode, _personalization);
			_viewModel = new FormatInspectionViewModel(report);
			base.DataContext = _viewModel;
		}
	}

	private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
	{
		if (e.LeftButton == MouseButtonState.Pressed)
		{
			DragMove();
		}
	}

	private void BtnClose_Click(object sender, RoutedEventArgs e)
	{
		Close();
	}

	private void BtnApply_Click(object sender, RoutedEventArgs e)
	{
		HashSet<string> hashSet = new HashSet<string>(from i in _viewModel.Report.AllItems
			where i.IsSelected
			select i.Id, StringComparer.OrdinalIgnoreCase);
		if (hashSet.Count == 0)
		{
			ModernMessageDialog.ShowWarning("Vui lòng tích chọn ít nhất 1 mục để áp dụng chuẩn hóa!", "HNA Văn bản - Thông Báo");
			return;
		}
		try
		{
			AppliedCount = FormatInspectionEngine.ApplySelectedFixes(_doc, _rulePack, _layoutMode, hashSet, _personalization, (Action<int, string>)null);
			IsApplied = true;
			Close();
			ModernMessageDialog.ShowSuccess($"Đã hoàn tất chuẩn hóa thành công {AppliedCount} nhóm thể thức theo quy định!\n\n(Bạn luôn có thể nhấn Ctrl+Z hoặc dùng nút 'Khôi phục trạng thái' để hoàn tác khi cần).", "HNA Văn bản - Chuẩn Hóa Thể Thức Thành Công");
		}
		catch (Exception ex)
		{
			ModernMessageDialog.ShowError("Lỗi trong quá trình áp dụng thể thức: " + ex.Message, "HNA Văn bản - Lỗi Chuẩn Hóa");
		}
	}

	public static bool ShowInspection(Document doc, RulePackType rulePack, PrintLayoutMode layoutMode, IntPtr? ownerHwnd = null, UserPersonalization personalization = null)
	{
		FormatInspectionWindow formatInspectionWindow = new FormatInspectionWindow(doc, rulePack, layoutMode, personalization);
		if (ownerHwnd.HasValue && ownerHwnd.Value != IntPtr.Zero)
		{
			try
			{
				new WindowInteropHelper(formatInspectionWindow).Owner = ownerHwnd.Value;
			}
			catch
			{
			}
		}
		formatInspectionWindow.ShowDialog();
		return formatInspectionWindow.IsApplied;
	}
}
