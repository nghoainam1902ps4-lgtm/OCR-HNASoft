using System.Collections.Generic;
using System.Linq;
using HnaVB.Core.Models;
using HnaVB.Core.Serialization;
using OcrTiengViet;
using OcrTiengViet.KieuUI;
using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;

namespace HnaVB.UI.Personalization;

public partial class PersonalizationDialog : Window, IComponentConnector
{
	public PersonalizationViewModel ViewModel => base.DataContext as PersonalizationViewModel;

	public PersonalizationDialog()
		: this(null)
	{
	}

	public PersonalizationDialog(PersonalizationViewModel vm)
	{
		InitializeComponent();
		base.Loaded += PersonalizationDialog_Loaded;
		base.StateChanged += PersonalizationDialog_StateChanged;
		PersonalizationViewModel personalizationViewModel = vm ?? new PersonalizationViewModel();
		personalizationViewModel.CloseAction = delegate
		{
			try
			{
				Close();
			}
			catch
			{
			}
		};
		personalizationViewModel.BeforeSaveAction = CommitPendingBindings;
		base.DataContext = personalizationViewModel;
		AttachKieuEditor(personalizationViewModel);
		base.Closing += PersonalizationDialog_Closing;
	}

	private readonly KieuEditor _kieu = new KieuEditor();

	/// <summary>Phần «Cấu hình quy chuẩn» là màn hình dùng chung với app OCR, đọc / ghi cấu hình chung.</summary>
	private void AttachKieuEditor(PersonalizationViewModel vm)
	{
		KieuHost.Content = _kieu;
		_kieu.Load(KieuStore.Info(), KieuBridge.KindId(vm.SelectedRulePackConfig?.Id));
		_kieu.Status += vm.ShowStatus;
		_kieu.SelectedChanged += delegate
		{
			vm.SetRulePackCount(_kieu.Count);
		};
		vm.SetRulePackCount(_kieu.Count);
		vm.SaveRulePacksAction = delegate
		{
			_kieu.Save();
			KieuBridge.NoteOwnWrite();
		};
		vm.RulePacksFromEditor = () => new KeyValuePair<List<RulePackConfig>, string>(((List<object>)_kieu.Export()["kieu"]).Cast<Dictionary<string, object>>().Select(KieuBridge.ToConfig).ToList(), KieuBridge.ConfigId(_kieu.SelectedId));
		vm.RulePacksReloadedAction = delegate(bool defaults)
		{
			if (defaults)
			{
				_kieu.RestoreBuiltins();
			}
			else
			{
				_kieu.Load(KieuStore.Info(), _kieu.SelectedId);
			}
		};
	}

	private void PersonalizationDialog_Closing(object sender, System.ComponentModel.CancelEventArgs e)
	{
		if (_kieu.Changes() == null)
		{
			return;
		}
		MessageBoxResult answer = MessageBox.Show(this, "Quy chuẩn thể thức đã sửa nhưng chưa lưu. Lưu trước khi đóng?", "Cài đặt HNA Văn bản", MessageBoxButton.YesNoCancel, MessageBoxImage.Question);
		if (answer == MessageBoxResult.Yes)
		{
			ViewModel?.SaveCommand.Execute(null);
		}
		e.Cancel = answer == MessageBoxResult.Cancel || (answer == MessageBoxResult.Yes && _kieu.Changes() != null);
	}

	protected override void OnSourceInitialized(EventArgs e)
	{
		base.OnSourceInitialized(e);
		try
		{
			if (PresentationSource.FromVisual(this) is HwndSource { CompositionTarget: not null } hwndSource)
			{
				hwndSource.CompositionTarget.RenderMode = RenderMode.SoftwareOnly;
			}
		}
		catch
		{
		}
	}

	public void CommitPendingBindings()
	{
		try
		{
			if (Keyboard.FocusedElement is DependencyObject dependencyObject)
			{
				if (dependencyObject is TextBox textBox)
				{
					textBox.GetBindingExpression(TextBox.TextProperty)?.UpdateSource();
				}
				else if (dependencyObject is ComboBox comboBox)
				{
					comboBox.GetBindingExpression(ComboBox.TextProperty)?.UpdateSource();
					comboBox.GetBindingExpression(Selector.SelectedValueProperty)?.UpdateSource();
				}
			}
		}
		catch
		{
		}
	}

	private void PersonalizationDialog_Loaded(object sender, RoutedEventArgs e)
	{
		try
		{
			Rect workArea = SystemParameters.WorkArea;
			if (workArea.Width > 0.0 && workArea.Height > 0.0)
			{
				base.MaxWidth = workArea.Width + 14.0;
				base.MaxHeight = workArea.Height + 14.0;
				double num = Math.Min(1260.0, Math.Max(base.MinWidth, workArea.Width * 0.92));
				double num2 = Math.Min(840.0, Math.Max(base.MinHeight, workArea.Height * 0.92));
				base.Width = num;
				base.Height = num2;
				base.Left = workArea.Left + (workArea.Width - num) / 2.0;
				base.Top = workArea.Top + (workArea.Height - num2) / 2.0;
			}
		}
		catch
		{
		}
	}

	private void PersonalizationDialog_StateChanged(object sender, EventArgs e)
	{
		try
		{
			bool flag = base.WindowState == WindowState.Maximized;
			if (RootShadowGrid != null)
			{
				RootShadowGrid.Margin = (flag ? new Thickness(7.0) : new Thickness(0.0));
			}
			if (TxtMaximizeIcon != null)
			{
				TxtMaximizeIcon.Text = (flag ? "❐" : "□");
			}
		}
		catch
		{
		}
	}

	private void IndentTextBox_LostFocus(object sender, RoutedEventArgs e)
	{
		if (ViewModel != null)
		{
			ViewModel.NormalizeIndentText();
		}
	}

	private void SpacingAfterTextBox_LostFocus(object sender, RoutedEventArgs e)
	{
		if (ViewModel != null)
		{
			ViewModel.NormalizeSpacingAfterText();
		}
	}

	private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
	{
		if (e.ClickCount == 2)
		{
			ToggleMaximizeRestore();
		}
		else if (e.LeftButton == MouseButtonState.Pressed)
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

	private void BtnMaximizeRestore_Click(object sender, RoutedEventArgs e)
	{
		ToggleMaximizeRestore();
	}

	private void ToggleMaximizeRestore()
	{
		try
		{
			base.WindowState = ((base.WindowState != WindowState.Maximized) ? WindowState.Maximized : WindowState.Normal);
		}
		catch
		{
		}
	}

	private void BtnClose_Click(object sender, RoutedEventArgs e)
	{
		try
		{
			Close();
		}
		catch
		{
		}
	}
}
