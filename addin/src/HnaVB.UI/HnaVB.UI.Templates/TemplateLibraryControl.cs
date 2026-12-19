using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Markup;
using HnaVB.Core.Templates;

namespace HnaVB.UI.Templates;

public partial class TemplateLibraryControl : UserControl, IStyleConnector, IComponentConnector
{
	public TemplateLibraryViewModel ViewModel
	{
		get
		{
			return base.DataContext as TemplateLibraryViewModel;
		}
		set
		{
			base.DataContext = value;
		}
	}

	public TemplateLibraryControl()
	{
		InitializeComponent();
	}

	public TemplateLibraryControl(TemplateLibraryViewModel viewModel)
		: this()
	{
		ViewModel = viewModel;
	}

	private void CategoryCard_MouseLeftButtonUp(object sender, MouseButtonEventArgs e)
	{
		if (sender is FrameworkElement { DataContext: TemplateCategoryItem dataContext } && ViewModel != null)
		{
			ViewModel.SelectCategory(dataContext);
		}
	}
}
