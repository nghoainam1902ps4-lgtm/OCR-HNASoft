using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using Microsoft.Office.Interop.Word;
using HnaVB.UI.TaskPane;

namespace HnaVB.Addin
{
	[ProgId("HnaVB.Addin.TaskPaneControl")]
	[ComVisible(true)]
	[ClassInterface(ClassInterfaceType.AutoDispatch)]
	[Guid("1B9A6C97-EFCB-4AED-8324-BD4D650831FE")]
	public class TaskPaneControl : UserControl
	{
		private ElementHost _elementHost;

		private TaskPaneView _taskPaneView;

		private TaskPaneViewModel _viewModel;

		private Microsoft.Office.Interop.Word.Application _wordApp;

		public static TaskPaneControl Instance { get; private set; }

		public TaskPaneViewModel ViewModel => _viewModel;

		public TaskPaneView View => _taskPaneView;

		public Microsoft.Office.Interop.Word.Window AttachedWindow { get; set; }

		static TaskPaneControl()
		{
			AppDomain.CurrentDomain.AssemblyResolve += ResolveAddinAssembly;
		}

		private static Assembly ResolveAddinAssembly(object sender, ResolveEventArgs args)
		{
			try
			{
				string name = new AssemblyName(args.Name).Name;
				if (string.IsNullOrEmpty(name) || name.EndsWith(".resources", StringComparison.OrdinalIgnoreCase))
				{
					return null;
				}
				string path = name + ".dll";
				List<string> list = new List<string>();
				try
				{
					string location = typeof(TaskPaneControl).Assembly.Location;
					if (!string.IsNullOrEmpty(location))
					{
						list.Add(Path.GetDirectoryName(location));
					}
				}
				catch
				{
				}
				try
				{
					string codeBase = typeof(TaskPaneControl).Assembly.CodeBase;
					if (!string.IsNullOrEmpty(codeBase))
					{
						list.Add(Path.GetDirectoryName(new Uri(codeBase).LocalPath));
					}
				}
				catch
				{
				}
				try
				{
					list.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs\\HnaVB\\Thu_vien"));
					list.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "HnaVB"));
					list.Add(AppDomain.CurrentDomain.BaseDirectory);
				}
				catch
				{
				}
				foreach (string item in list.Distinct(StringComparer.OrdinalIgnoreCase))
				{
					if (!string.IsNullOrEmpty(item) && Directory.Exists(item))
					{
						string text = Path.Combine(item, path);
						if (File.Exists(text))
						{
							return Assembly.LoadFrom(text);
						}
					}
				}
			}
			catch
			{
			}
			return null;
		}

		public TaskPaneControl()
		{
			InitializeComponent();
			Instance = this;
			InitializeHost();
		}

		private void InitializeComponent()
		{
			base.SuspendLayout();
			base.Name = "TaskPaneControl";
			base.Size = new System.Drawing.Size(360, 800);
			this.BackColor = System.Drawing.SystemColors.Window;
			base.ResumeLayout(false);
		}

		private void InitializeHost()
		{
			if (_elementHost != null)
			{
				return;
			}
			try
			{
				if (System.Windows.Application.Current == null)
				{
					try
					{
						new System.Windows.Application().ShutdownMode = ShutdownMode.OnExplicitShutdown;
					}
					catch
					{
					}
				}
				_viewModel = new TaskPaneViewModel
				{
					GetActiveDocument = GetCurrentDocument,
					GetActiveSelection = GetCurrentSelection,
					OpenPersonalizationDialogAction = delegate
					{
						Connect.Instance?.ShowPersonalizationDialog();
					},
					OpenPersonalizationSectionAction = delegate(int sec)
					{
						Connect.Instance?.ShowFormatBlockManagerDialog(sec);
					},
					OpenTemplateLibraryAction = delegate
					{
						Connect.Instance?.ShowTemplateLibraryDialog();
					},
					OpenMyTemplatesAction = delegate
					{
						Connect.Instance?.ShowMyTemplatesManagerDialog();
					},
					OpenLicenseDialogAction = delegate
					{
						Connect.Instance?.ShowLicenseDialog();
					},
					OpenFeedbackDialogAction = delegate
					{
						Connect.Instance?.ShowFeedbackDialog();
					},
					OpenPageMarginDialogAction = delegate
					{
						Connect.Instance?.Ribbon_OpenPageMarginDialog(null);
					},
					OpenFormatInspectionAction = delegate
					{
						Connect.Instance?.Ribbon_CheckFormat(null);
					},
					GetWordHwnd = () => Connect.Instance?.GetWordHwnd() ?? IntPtr.Zero
				};
				_taskPaneView = new TaskPaneView
				{
					DataContext = _viewModel
				};
				_elementHost = new ElementHost
				{
					Dock = DockStyle.Fill,
					Child = _taskPaneView
				};
				base.Controls.Clear();
				base.Controls.Add(_elementHost);
			}
			catch (Exception ex)
			{
				LogDebug("TaskPaneControl.InitializeHost Error: " + ex);
				base.Controls.Clear();
				Label value = new Label
				{
					Text = "Không thể nạp giao diện HNA Văn bản:\n" + ex.Message,
					Dock = DockStyle.Fill,
					ForeColor = Color.Red,
					Font = new System.Drawing.Font("Segoe UI", 9.5f)
				};
				base.Controls.Add(value);
			}
		}

		private object GetCurrentDocument()
		{
			try
			{
				if (AttachedWindow != null)
				{
					try
					{
						Document document = AttachedWindow.Document;
						if (document != null)
						{
							return document;
						}
					}
					catch
					{
					}
				}
				Microsoft.Office.Interop.Word.Application application = _wordApp ?? Connect.WordAppInstance;
				if (application != null && application.Documents.Count > 0)
				{
					return application.ActiveDocument;
				}
			}
			catch
			{
			}
			return null;
		}

		private object GetCurrentSelection()
		{
			try
			{
				if (AttachedWindow != null)
				{
					try
					{
						Selection selection = AttachedWindow.Selection;
						if (selection != null)
						{
							return selection;
						}
					}
					catch
					{
					}
				}
				return (_wordApp ?? Connect.WordAppInstance)?.Selection;
			}
			catch
			{
			}
			return null;
		}

		public void Initialize(Microsoft.Office.Interop.Word.Application wordApp, Action onOpenPersonalization, Action onOpenLicense)
		{
			_wordApp = wordApp;
			if (_elementHost == null)
			{
				InitializeHost();
			}
			if (_viewModel != null)
			{
				if (onOpenPersonalization != null)
				{
					_viewModel.OpenPersonalizationDialogAction = onOpenPersonalization;
				}
				if (onOpenLicense != null)
				{
					_viewModel.OpenLicenseDialogAction = onOpenLicense;
				}
			}
		}

		private static void LogDebug(string msg)
		{
			try
			{
				string text = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "HnaVB");
				if (!Directory.Exists(text))
				{
					Directory.CreateDirectory(text);
				}
				File.AppendAllText(Path.Combine(text, "hnavb_debug.log"), $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {msg}\r\n");
			}
			catch
			{
			}
		}

		public void OnPanelClosed()
		{
			try
			{
				_viewModel?.OnPanelClosed();
			}
			catch (Exception ex)
			{
				LogDebug("TaskPaneControl.OnPanelClosed error: " + ex);
			}
		}

		protected override void OnVisibleChanged(EventArgs e)
		{
			base.OnVisibleChanged(e);
			base.TabStop = base.Visible;
			if (_elementHost != null)
			{
				_elementHost.Enabled = base.Visible;
				_elementHost.TabStop = base.Visible;
			}
			if (!base.Visible)
			{
				OnPanelClosed();
			}
			else if (_viewModel != null)
			{
				_viewModel.IsPanelVisible = true;
				_viewModel.CheckFirstRunGuide();
			}
		}

		protected override void Dispose(bool disposing)
		{
			if (disposing)
			{
				OnPanelClosed();
				try
				{
					_viewModel?.Dispose();
				}
				catch
				{
				}
				try
				{
					if (_taskPaneView != null)
					{
						_taskPaneView.DataContext = null;
						_taskPaneView = null;
					}
				}
				catch
				{
				}
				_viewModel = null;
			}
			if (disposing && _elementHost != null)
			{
				try
				{
					_elementHost.Child = null;
				}
				catch
				{
				}
				try
				{
					_elementHost.Dispose();
				}
				catch
				{
				}
				_elementHost = null;
			}
			AttachedWindow = null;
			_wordApp = null;
			if (Instance == this)
			{
				Instance = null;
			}
			base.Dispose(disposing);
		}
	}
}
