using System;
using System.Linq;
using System.Windows;
using System.Windows.Input;
using System.Windows.Markup;
using HnaVB.Core.Templates;

namespace HnaVB.UI.Templates;

public partial class TemplateLibraryWindow : Window, IComponentConnector
{
	public TemplateLibraryViewModel ViewModel { get; private set; }

	public Action<TemplateItem> OpenTemplateCallback { get; set; }

	public TemplateLibraryWindow()
	{
		InitializeComponent();
		ViewModel = new TemplateLibraryViewModel();
		TemplateLibraryViewModel viewModel = ViewModel;
		Action<TemplateItem> openTemplateCallback = delegate(TemplateItem item)
		{
			if (OpenTemplateCallback != null)
			{
				OpenTemplateCallback(item);
			}
		};
		viewModel.OpenTemplateCallback = openTemplateCallback;
		ViewModel.RequestCloseCallback = delegate
		{
			Close();
		};
		libraryControl.ViewModel = ViewModel;
	}

	public TemplateLibraryWindow(string initialCategoryName)
		: this()
	{
		if (!string.IsNullOrEmpty(initialCategoryName))
		{
			TemplateCategoryItem templateCategoryItem = ViewModel.Categories.FirstOrDefault((TemplateCategoryItem c) => string.Equals(c.Name, initialCategoryName, StringComparison.OrdinalIgnoreCase));
			if (templateCategoryItem != null)
			{
				ViewModel.SelectCategory(templateCategoryItem);
			}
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
}
