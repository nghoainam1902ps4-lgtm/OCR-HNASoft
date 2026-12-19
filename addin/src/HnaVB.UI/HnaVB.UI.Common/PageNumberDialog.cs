using System;
using System.Windows;
using System.Windows.Input;
using System.Windows.Markup;

namespace HnaVB.UI.Common;

public partial class PageNumberDialog : Window, IComponentConnector
{
	public PageNumberViewModel ViewModel { get; private set; }

	public bool IsApplied { get; private set; }

	public bool IsRemoveAll { get; private set; }

	public Action<int, int, bool, bool> OnApplyPageNumbering { get; set; }

	public Action<int, int, bool, bool, bool> OnApplyPageNumberingFull { get; set; }

	public Action OnRemovePageNumbers { get; set; }

	public PageNumberDialog()
	{
		InitializeComponent();
		ViewModel = new PageNumberViewModel();
		base.DataContext = ViewModel;
		IsApplied = false;
		IsRemoveAll = false;
	}

	public PageNumberDialog(PageNumberViewModel vm)
	{
		InitializeComponent();
		ViewModel = vm ?? new PageNumberViewModel();
		base.DataContext = ViewModel;
		IsApplied = false;
		IsRemoveAll = false;
	}

	private void CustomInput_GotFocus(object sender, RoutedEventArgs e)
	{
		if (ViewModel != null && ViewModel.IsFromStart)
		{
			ViewModel.IsCustomStart = true;
		}
	}

	private void BtnApply_Click(object sender, RoutedEventArgs e)
	{
		IsApplied = true;
		IsRemoveAll = false;
		int arg = (ViewModel.FromStart ? 1 : Math.Max(1, ViewModel.StartPage));
		int arg2 = (ViewModel.FromStart ? 1 : Math.Max(1, ViewModel.StartNumber));
		bool arg3 = ViewModel.FromStart && ViewModel.HideFirstPage;
		bool isHeader = ViewModel.IsHeader;
		bool isBottomRight = ViewModel.IsBottomRight;
		if (OnApplyPageNumberingFull != null)
		{
			OnApplyPageNumberingFull(arg, arg2, arg3, isHeader, isBottomRight);
		}
		else if (OnApplyPageNumbering != null)
		{
			OnApplyPageNumbering(arg, arg2, arg3, isHeader);
		}
		base.DialogResult = true;
		Close();
	}

	private void BtnRemove_Click(object sender, RoutedEventArgs e)
	{
		IsApplied = false;
		IsRemoveAll = true;
		if (OnRemovePageNumbers != null)
		{
			OnRemovePageNumbers();
		}
		base.DialogResult = true;
		Close();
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
