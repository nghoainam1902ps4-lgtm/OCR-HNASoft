using System;
using System.Windows;
using System.Windows.Input;
using System.Windows.Markup;
using HnaVB.Core.Enums;

namespace HnaVB.UI.Common;

public partial class PageMarginDialog : Window, IComponentConnector
{
	public PageMarginViewModel ViewModel { get; private set; }

	public bool IsApplied { get; private set; }

	public Action<float, float, float, float, float, float, bool, bool, bool> OnApplyMargins { get; set; }

	public Action<float, float, float, float, float, float, bool, bool, bool, float, int, string, float, float, int> OnApplyMarginsFull { get; set; }

	public PageMarginDialog()
	{
		InitializeComponent();
		ViewModel = new PageMarginViewModel();
		base.DataContext = ViewModel;
		IsApplied = false;
	}

	public PageMarginDialog(RulePackType rulePack)
		: this()
	{
		ViewModel.SelectedRulePack = rulePack;
	}

	public PageMarginDialog(RulePackType rulePack, PrintLayoutMode printLayoutMode)
		: this()
	{
		ViewModel.SelectedRulePack = rulePack;
		ViewModel.MirrorMargins = printLayoutMode == PrintLayoutMode.TwoSidedMirror;
	}

	public PageMarginDialog(PageMarginViewModel vm)
	{
		InitializeComponent();
		ViewModel = vm ?? new PageMarginViewModel();
		base.DataContext = ViewModel;
		IsApplied = false;
	}

	private void BtnApply_Click(object sender, RoutedEventArgs e)
	{
		IsApplied = true;
		if (OnApplyMarginsFull != null)
		{
			OnApplyMarginsFull(ViewModel.TopMarginMm, ViewModel.BottomMarginMm, ViewModel.LeftMarginMm, ViewModel.RightMarginMm, ViewModel.HeaderDistanceMm, ViewModel.FooterDistanceMm, ViewModel.IsLandscape, ViewModel.CurrentSectionOnly, ViewModel.MirrorMargins, ViewModel.GutterMm, ViewModel.GutterPosition, ViewModel.SelectedPaperSizeName, ViewModel.PaperWidthMm, ViewModel.PaperHeightMm, ViewModel.ApplyToScope);
		}
		else if (OnApplyMargins != null)
		{
			OnApplyMargins(ViewModel.TopMarginMm, ViewModel.BottomMarginMm, ViewModel.LeftMarginMm, ViewModel.RightMarginMm, ViewModel.HeaderDistanceMm, ViewModel.FooterDistanceMm, ViewModel.IsLandscape, ViewModel.CurrentSectionOnly, ViewModel.MirrorMargins);
		}
		base.DialogResult = true;
		Close();
	}

	private void BtnResetQC_Click(object sender, RoutedEventArgs e)
	{
		ViewModel.ResetToStandard();
	}

	private void BtnPresetND30Min_Click(object sender, RoutedEventArgs e)
	{
		ViewModel.ApplyPresetND30Min();
	}

	private void BtnPresetND30Norm_Click(object sender, RoutedEventArgs e)
	{
		ViewModel.ApplyPresetND30Standard();
	}

	private void BtnPresetND30Wide_Click(object sender, RoutedEventArgs e)
	{
		ViewModel.ApplyPresetND30Wide();
	}

	private void BtnPresetHD05_Click(object sender, RoutedEventArgs e)
	{
		ViewModel.ApplyPresetHD05();
	}

	private void BtnClose_Click(object sender, RoutedEventArgs e)
	{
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
}
