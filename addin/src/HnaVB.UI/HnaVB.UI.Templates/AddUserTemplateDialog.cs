using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Markup;
using Microsoft.Win32;
using HnaVB.Core.Templates;

namespace HnaVB.UI.Templates;

public partial class AddUserTemplateDialog : Window, IComponentConnector
{
	public UserTemplateItem CreatedTemplateItem { get; private set; }

	public AddUserTemplateDialog()
		: this(null)
	{
	}

	public AddUserTemplateDialog(string initialFilePath = null)
	{
		InitializeComponent();
		if (!string.IsNullOrEmpty(initialFilePath) && File.Exists(initialFilePath))
		{
			SetFilePathAndSuggestName(initialFilePath);
			return;
		}
		base.Loaded += delegate
		{
			PromptBrowseFile();
		};
	}

	private void PromptBrowseFile()
	{
		OpenFileDialog openFileDialog = new OpenFileDialog
		{
			Title = "Chọn tệp văn bản mẫu Word",
			Filter = "Tài liệu Word (*.docx;*.doc;*.dotx)|*.docx;*.doc;*.dotx|Tất cả các tệp (*.*)|*.*",
			CheckFileExists = true
		};
		if (openFileDialog.ShowDialog(this) == true)
		{
			SetFilePathAndSuggestName(openFileDialog.FileName);
		}
	}

	private void SetFilePathAndSuggestName(string filePath)
	{
		txtFilePath.Text = filePath;
		string text = UserTemplateService.Instance.SuggestTemplateName(filePath);
		txtTemplateName.Text = text;
		txtTemplateName.Focus();
		txtTemplateName.SelectAll();
	}

	private void BtnBrowse_Click(object sender, RoutedEventArgs e)
	{
		PromptBrowseFile();
	}

	private void BtnSave_Click(object sender, RoutedEventArgs e)
	{
		string text = txtFilePath.Text.Trim();
		if (string.IsNullOrEmpty(text) || !File.Exists(text))
		{
			MessageBox.Show(this, "Vui lòng chọn một tệp Word mẫu hợp lệ trên máy tính.", "HNA Văn bản", MessageBoxButton.OK, MessageBoxImage.Exclamation);
			return;
		}
		string text2 = txtTemplateName.Text.Trim();
		if (string.IsNullOrEmpty(text2))
		{
			MessageBox.Show(this, "Vui lòng nhập tên hiển thị cho biểu mẫu.", "HNA Văn bản", MessageBoxButton.OK, MessageBoxImage.Exclamation);
			txtTemplateName.Focus();
			return;
		}
		string description = txtDescription.Text.Trim();
		string errorMessage;
		UserTemplateItem userTemplateItem = UserTemplateService.Instance.ImportTemplate(text, text2, description, out errorMessage);
		if (userTemplateItem == null)
		{
			MessageBox.Show(this, "Không thể thêm biểu mẫu: " + errorMessage, "HNA Văn bản", MessageBoxButton.OK, MessageBoxImage.Hand);
			return;
		}
		CreatedTemplateItem = userTemplateItem;
		base.DialogResult = true;
		Close();
	}

	private void BtnCancel_Click(object sender, RoutedEventArgs e)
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
