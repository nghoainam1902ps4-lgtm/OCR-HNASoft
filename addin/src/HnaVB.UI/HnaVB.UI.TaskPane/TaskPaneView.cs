using System.Windows.Controls;
using System.Windows.Markup;

namespace HnaVB.UI.TaskPane;

public partial class TaskPaneView : UserControl, IComponentConnector
{
	public TaskPaneView()
	{
		InitializeComponent();
	}

	public TaskPaneView(TaskPaneViewModel viewModel)
		: this()
	{
		base.DataContext = viewModel;
	}
}
