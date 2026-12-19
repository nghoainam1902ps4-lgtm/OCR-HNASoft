using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using Microsoft.Win32;
using HnaVB.Core.Templates;

namespace HnaVB.UI.Templates;

public partial class MyTemplatesManagerWindow : Window, IComponentConnector
{
	private List<UserTemplateItem> _allTemplates = new List<UserTemplateItem>();

	public Action<UserTemplateItem> OpenTemplateCallback { get; set; }

	public Action TemplatesChangedCallback { get; set; }

	public MyTemplatesManagerWindow()
	{
		InitializeComponent();
		LoadTemplates();
	}

	public void LoadTemplates()
	{
		try
		{
			_allTemplates = UserTemplateService.Instance.GetAllTemplates();
			ApplyFilter();
		}
		catch (Exception ex)
		{
			MessageBox.Show(this, "Không thể tải danh sách biểu mẫu: " + ex.Message, "HNA Văn bản", MessageBoxButton.OK, MessageBoxImage.Hand);
		}
	}

	private void ApplyFilter()
	{
		string keyword = ((txtSearch != null) ? (txtSearch.Text ?? "").Trim().ToLowerInvariant() : "");
		List<UserTemplateItem> list = ((!string.IsNullOrEmpty(keyword)) ? _allTemplates.Where((UserTemplateItem x) => (x.Name != null && x.Name.ToLowerInvariant().Contains(keyword)) || (x.FileName != null && x.FileName.ToLowerInvariant().Contains(keyword)) || (x.Description != null && x.Description.ToLowerInvariant().Contains(keyword))).ToList() : _allTemplates);
		lvTemplates.ItemsSource = list;
		int count = list.Count;
		lblItemCount.Text = $"Tổng số: {count} biểu mẫu";
		if (_allTemplates.Count == 0)
		{
			pnlEmptyState.Visibility = Visibility.Visible;
			lvTemplates.Visibility = Visibility.Collapsed;
		}
		else
		{
			pnlEmptyState.Visibility = Visibility.Collapsed;
			lvTemplates.Visibility = Visibility.Visible;
		}
		UpdateButtonsState();
	}

	private void UpdateButtonsState()
	{
		bool isEnabled = lvTemplates.SelectedItem is UserTemplateItem;
		btnUseTemplate.IsEnabled = isEnabled;
		btnReplace.IsEnabled = isEnabled;
		btnRename.IsEnabled = isEnabled;
		btnDelete.IsEnabled = isEnabled;
	}

	private void LvTemplates_SelectionChanged(object sender, SelectionChangedEventArgs e)
	{
		UpdateButtonsState();
	}

	private void LvTemplates_MouseDoubleClick(object sender, MouseButtonEventArgs e)
	{
		ExecuteUseTemplate();
	}

	private void TxtSearch_TextChanged(object sender, TextChangedEventArgs e)
	{
		if (lblSearchWatermark != null)
		{
			lblSearchWatermark.Visibility = ((!string.IsNullOrEmpty(txtSearch.Text)) ? Visibility.Collapsed : Visibility.Visible);
		}
		ApplyFilter();
	}

	private void BtnOpenFolder_Click(object sender, RoutedEventArgs e)
	{
		try
		{
			string templateStorageDirectory = UserTemplateService.Instance.TemplateStorageDirectory;
			if (!Directory.Exists(templateStorageDirectory))
			{
				Directory.CreateDirectory(templateStorageDirectory);
			}
			Process.Start("explorer.exe", templateStorageDirectory);
		}
		catch (Exception ex)
		{
			MessageBox.Show(this, "Không thể mở thư mục lưu trữ: " + ex.Message, "HNA Văn bản", MessageBoxButton.OK, MessageBoxImage.Exclamation);
		}
	}

	private void BtnAdd_Click(object sender, RoutedEventArgs e)
	{
		try
		{
			AddUserTemplateDialog dlg = new AddUserTemplateDialog();
			dlg.Owner = this;
			if (dlg.ShowDialog() != true)
			{
				return;
			}
			LoadTemplates();
			if (dlg.CreatedTemplateItem != null)
			{
				lvTemplates.SelectedItem = _allTemplates.FirstOrDefault((UserTemplateItem x) => x.Id == dlg.CreatedTemplateItem.Id);
			}
			if (TemplatesChangedCallback != null)
			{
				TemplatesChangedCallback();
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show(this, "Lỗi khi mở hộp thoại thêm mẫu: " + ex.Message, "HNA Văn bản", MessageBoxButton.OK, MessageBoxImage.Hand);
		}
	}

	private void BtnReplace_Click(object sender, RoutedEventArgs e)
	{
		UserTemplateItem selected = lvTemplates.SelectedItem as UserTemplateItem;
		if (selected == null)
		{
			return;
		}
		OpenFileDialog openFileDialog = new OpenFileDialog
		{
			Title = "Chọn tệp mới để thay thế cho biểu mẫu '" + selected.Name + "'",
			Filter = "Tài liệu Word (*.docx;*.doc;*.dotx)|*.docx;*.doc;*.dotx|Tất cả các tệp (*.*)|*.*",
			CheckFileExists = true
		};
		if (openFileDialog.ShowDialog(this) != true)
		{
			return;
		}
		string fileName = openFileDialog.FileName;
		string messageBoxText = "Bạn có chắc chắn muốn thay thế nội dung của biểu mẫu '" + selected.Name + "' bằng tệp:\n'" + Path.GetFileName(fileName) + "'?";
		if (MessageBox.Show(this, messageBoxText, "Xác nhận thay thế biểu mẫu", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
		{
			return;
		}
		if (UserTemplateService.Instance.ReplaceTemplateFile(selected.Id, fileName, out var errorMessage))
		{
			LoadTemplates();
			lvTemplates.SelectedItem = _allTemplates.FirstOrDefault((UserTemplateItem x) => x.Id == selected.Id);
			if (TemplatesChangedCallback != null)
			{
				TemplatesChangedCallback();
			}
			MessageBox.Show(this, "Đã cập nhật nội dung mới cho biểu mẫu thành công!", "HNA Văn bản", MessageBoxButton.OK, MessageBoxImage.Asterisk);
		}
		else
		{
			MessageBox.Show(this, "Không thể thay thế biểu mẫu: " + errorMessage, "HNA Văn bản", MessageBoxButton.OK, MessageBoxImage.Hand);
		}
	}

	private void BtnRename_Click(object sender, RoutedEventArgs e)
	{
		UserTemplateItem selected = lvTemplates.SelectedItem as UserTemplateItem;
		if (selected == null)
		{
			return;
		}
		string text = PromptRename(selected.Name);
		if (string.IsNullOrEmpty(text) || string.Equals(text, selected.Name, StringComparison.Ordinal))
		{
			return;
		}
		if (UserTemplateService.Instance.RenameTemplate(selected.Id, text, out var errorMessage))
		{
			LoadTemplates();
			lvTemplates.SelectedItem = _allTemplates.FirstOrDefault((UserTemplateItem x) => x.Id == selected.Id);
			if (TemplatesChangedCallback != null)
			{
				TemplatesChangedCallback();
			}
		}
		else
		{
			MessageBox.Show(this, "Không thể đổi tên biểu mẫu: " + errorMessage, "HNA Văn bản", MessageBoxButton.OK, MessageBoxImage.Hand);
		}
	}

	private void BtnDelete_Click(object sender, RoutedEventArgs e)
	{
		if (!(lvTemplates.SelectedItem is UserTemplateItem userTemplateItem))
		{
			return;
		}
		string messageBoxText = "Bạn có chắc chắn muốn xóa biểu mẫu '" + userTemplateItem.Name + "' khỏi thư viện cá nhân?\n(Tệp mẫu tương ứng trên đĩa cũng sẽ được xóa bỏ).";
		if (MessageBox.Show(this, messageBoxText, "Xác nhận xóa biểu mẫu", MessageBoxButton.YesNo, MessageBoxImage.Exclamation) != MessageBoxResult.Yes)
		{
			return;
		}
		if (UserTemplateService.Instance.DeleteTemplate(userTemplateItem.Id, out var errorMessage))
		{
			LoadTemplates();
			if (TemplatesChangedCallback != null)
			{
				TemplatesChangedCallback();
			}
		}
		else
		{
			MessageBox.Show(this, "Không thể xóa biểu mẫu: " + errorMessage, "HNA Văn bản", MessageBoxButton.OK, MessageBoxImage.Hand);
		}
	}

	private void BtnUseTemplate_Click(object sender, RoutedEventArgs e)
	{
		ExecuteUseTemplate();
	}

	private void ExecuteUseTemplate()
	{
		if (lvTemplates.SelectedItem is UserTemplateItem obj && OpenTemplateCallback != null)
		{
			OpenTemplateCallback(obj);
			Close();
		}
	}

	private void BtnClose_Click(object sender, RoutedEventArgs e)
	{
		Close();
	}

	private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
	{
		if (e.LeftButton == MouseButtonState.Pressed)
		{
			DragMove();
		}
	}

	private string PromptRename(string currentName)
	{
		Window prompt = new Window
		{
			Title = "Đổi tên biểu mẫu",
			Width = 420.0,
			Height = 180.0,
			WindowStartupLocation = WindowStartupLocation.CenterOwner,
			Owner = this,
			ResizeMode = ResizeMode.NoResize,
			Background = Brushes.White,
			FontFamily = base.FontFamily
		};
		Grid grid = new Grid
		{
			Margin = new Thickness(16.0)
		};
		grid.RowDefinitions.Add(new RowDefinition
		{
			Height = GridLength.Auto
		});
		grid.RowDefinitions.Add(new RowDefinition
		{
			Height = GridLength.Auto
		});
		grid.RowDefinitions.Add(new RowDefinition
		{
			Height = new GridLength(1.0, GridUnitType.Star)
		});
		grid.RowDefinitions.Add(new RowDefinition
		{
			Height = GridLength.Auto
		});
		TextBlock element = new TextBlock
		{
			Text = "Nhập tên mới cho biểu mẫu:",
			FontWeight = FontWeights.SemiBold,
			Margin = new Thickness(0.0, 0.0, 0.0, 8.0)
		};
		Grid.SetRow(element, 0);
		TextBox txt = new TextBox
		{
			Text = currentName,
			Height = 30.0,
			VerticalContentAlignment = VerticalAlignment.Center,
			Padding = new Thickness(6.0, 0.0, 6.0, 0.0)
		};
		Grid.SetRow(txt, 1);
		StackPanel stackPanel = new StackPanel
		{
			Orientation = Orientation.Horizontal,
			HorizontalAlignment = HorizontalAlignment.Right,
			Margin = new Thickness(0.0, 12.0, 0.0, 0.0)
		};
		Grid.SetRow(stackPanel, 3);
		Button button = new Button
		{
			Content = "Hủy",
			Width = 75.0,
			Height = 28.0,
			Margin = new Thickness(0.0, 0.0, 8.0, 0.0),
			IsCancel = true
		};
		Button button2 = new Button
		{
			Content = "Đồng ý",
			Width = 80.0,
			Height = 28.0,
			IsDefault = true
		};
		button.Click += delegate
		{
			prompt.DialogResult = false;
			prompt.Close();
		};
		button2.Click += delegate
		{
			prompt.DialogResult = true;
			prompt.Close();
		};
		stackPanel.Children.Add(button);
		stackPanel.Children.Add(button2);
		grid.Children.Add(element);
		grid.Children.Add(txt);
		grid.Children.Add(stackPanel);
		prompt.Content = grid;
		prompt.Loaded += delegate
		{
			txt.Focus();
			txt.SelectAll();
		};
		if (prompt.ShowDialog() == true)
		{
			return txt.Text.Trim();
		}
		return null;
	}
}
