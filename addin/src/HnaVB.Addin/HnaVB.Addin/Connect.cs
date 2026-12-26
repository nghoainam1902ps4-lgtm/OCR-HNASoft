#define TRACE
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Security;
using System.Windows;
using System.Windows.Forms;
using System.Windows.Interop;
using System.Windows.Threading;
using Extensibility;
using Microsoft.Office.Core;
using Microsoft.Office.Interop.Word;
using Microsoft.Win32;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using HnaVB.Core.Serialization;
using HnaVB.Core.Templates;
using HnaVB.UI.Auditing;
using HnaVB.UI.Common;
using HnaVB.UI.Personalization;
using HnaVB.UI.QRCode;
using HnaVB.UI.Services;
using HnaVB.UI.SpellCheck.ChinhtaAI;
using HnaVB.UI.Templates;
using HnaVB.WordEngine;
using HnaVB.WordEngine.Interop;

namespace HnaVB.Addin
{
	[ClassInterface(ClassInterfaceType.AutoDual)]
	[ComVisible(true)]
	[ProgId("HnaVB.AddIn")]
	[Guid("2767BC02-F68C-4A6B-AD04-AB4E36B94231")]
	public class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
	{
		private enum LongOperationOutcome
		{
			Completed,
			Cancelled,
			Failed,
			Busy
		}

		private UserPersonalization _cachedPersonalization;

		private int _cachedPersonalizationTick;

		private Microsoft.Office.Interop.Word.Application _wordApp;

		private Document _tempDoc;

		private ICTPFactory _ctpFactory;

		private readonly Dictionary<int, CustomTaskPane> _windowTaskPanes = new Dictionary<int, CustomTaskPane>();

		private CustomTaskPane _fallbackTaskPane;

		private CustomTaskPane _taskPane;

		private IRibbonUI _ribbon;

		private TaskPaneControl _taskPaneControl;

		private ApplicationEvents4_DocumentChangeEventHandler _docChangeHandler;

		private ApplicationEvents4_WindowActivateEventHandler _windowActivateHandler;

		private ApplicationEvents4_WindowDeactivateEventHandler _windowDeactivateHandler;

		private WordFormatEngine _engine;

		private JsonProfileRepository _profileRepo;

		private RulePackType _selectedRulePack = RulePackType.ND30_2020;

		private int _selectedRegulationIndex;

		private int _selectedOrgLevelIndex;

		private int _selectedDocTypeIndex;

		private PrintLayoutMode _selectedPrintLayout;

		private int _selectedPrintLayoutIndex;

		private readonly HashSet<string> _autoDetectedDocs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

		private readonly Dictionary<string, RulePackType> _docSelectedRules = new Dictionary<string, RulePackType>(StringComparer.OrdinalIgnoreCase);

		private static bool _suppressDialogs;

		private static bool _wpfExceptionHandlerAttached;

		private bool _longOperationRunning;

		private bool _isPersonalizationDialogOpen;

		private Timer _deferredPersonalizationTimer;

		public static Connect Instance { get; private set; }

		public static Microsoft.Office.Interop.Word.Application WordAppInstance { get; set; }

		public static bool SuppressDialogs
		{
			get
			{
				return _suppressDialogs;
			}
			set
			{
				_suppressDialogs = value;
			}
		}

		public void InvalidateRibbon()
		{
			try
			{
				_cachedPersonalization = null;
				_cachedPersonalizationTick = 0;
				_ribbon?.Invalidate();
			}
			catch
			{
			}
		}

		public void RefreshPersonalizationState()
		{
			try
			{
				_cachedPersonalization = null;
				_cachedPersonalizationTick = 0;
				UserPersonalization personalization = _profileRepo?.LoadPersonalization() ?? UserPersonalization.CreateDefault();
				try
				{
					_engine?.UpdatePersonalization(personalization);
				}
				catch
				{
				}
				try
				{
					if (_taskPaneControl?.ViewModel != null)
					{
						_taskPaneControl.ViewModel.ReloadAllPersonalization();
					}
				}
				catch
				{
				}
				try
				{
					foreach (CustomTaskPane value in _windowTaskPanes.Values)
					{
						if (value?.ContentControl is TaskPaneControl taskPaneControl && taskPaneControl != _taskPaneControl && taskPaneControl.ViewModel != null)
						{
							taskPaneControl.ViewModel.ReloadAllPersonalization();
						}
					}
				}
				catch
				{
				}
				_ribbon?.Invalidate();
			}
			catch
			{
			}
		}

		private UserPersonalization GetCachedPersonalization()
		{
			try
			{
				int tickCount = Environment.TickCount;
				if (_cachedPersonalization != null && tickCount - _cachedPersonalizationTick < 2000)
				{
					return _cachedPersonalization;
				}
				_cachedPersonalization = _profileRepo?.LoadPersonalization() ?? UserPersonalization.CreateDefault();
				_cachedPersonalizationTick = tickCount;
				return _cachedPersonalization;
			}
			catch
			{
				return UserPersonalization.CreateDefault();
			}
		}

		static Connect()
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
					string location = Assembly.GetExecutingAssembly().Location;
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
					string codeBase = Assembly.GetExecutingAssembly().CodeBase;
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
					string location2 = typeof(Connect).Assembly.Location;
					if (!string.IsNullOrEmpty(location2))
					{
						list.Add(Path.GetDirectoryName(location2));
					}
				}
				catch
				{
				}
				try
				{
					string codeBase2 = typeof(Connect).Assembly.CodeBase;
					if (!string.IsNullOrEmpty(codeBase2))
					{
						list.Add(Path.GetDirectoryName(new Uri(codeBase2).LocalPath));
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
					try
					{
						using (RegistryKey registryKey = Registry.CurrentUser.OpenSubKey("Software\\Classes\\CLSID\\{2767BC02-F68C-4A6B-AD04-AB4E36B94231}\\InprocServer32"))
						{
							string text = registryKey?.GetValue("CodeBase") as string;
							if (!string.IsNullOrEmpty(text))
							{
								list.Add(Path.GetDirectoryName(new Uri(text).LocalPath));
							}
						}
					}
					catch
					{
					}
				}
				catch
				{
				}
				foreach (string item in list.Distinct(StringComparer.OrdinalIgnoreCase))
				{
					if (string.IsNullOrEmpty(item) || !Directory.Exists(item))
					{
						continue;
					}
					string text2 = Path.Combine(item, path);
					if (!File.Exists(text2))
					{
						continue;
					}
					try
					{
						return Assembly.LoadFrom(text2);
					}
					catch
					{
						try
						{
							byte[] rawAssembly = File.ReadAllBytes(text2);
							string path2 = Path.ChangeExtension(text2, ".pdb");
							if (File.Exists(path2))
							{
								try
								{
									byte[] rawSymbolStore = File.ReadAllBytes(path2);
									return Assembly.Load(rawAssembly, rawSymbolStore);
								}
								catch
								{
								}
							}
							return Assembly.Load(rawAssembly);
						}
						catch
						{
						}
					}
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("ResolveAddinAssembly Error: " + ex.Message);
			}
			return null;
		}

		private string GetDocumentKey(Document doc)
		{
			if (doc == null)
			{
				return null;
			}
			try
			{
				string fullName = doc.FullName;
				if (!string.IsNullOrEmpty(fullName))
				{
					return fullName;
				}
			}
			catch
			{
			}
			try
			{
				string name = doc.Name;
				if (!string.IsNullOrEmpty(name))
				{
					return name;
				}
			}
			catch
			{
			}
			return null;
		}

		private int GetRegulationIndexFromRulePack(RulePackType rulePack)
		{
			if (rulePack == RulePackType.HD05_VPTW)
			{
				return 1;
			}
			return 0;
		}

		private bool AutoDetectCurrentDocumentSilently(Document doc)
		{
			if (doc == null)
			{
				return false;
			}
			string documentKey = GetDocumentKey(doc);
			if (string.IsNullOrEmpty(documentKey))
			{
				return false;
			}
			TaskPaneControl taskPaneControl = (GetTaskPaneForActiveWindow()?.ContentControl as TaskPaneControl) ?? _taskPaneControl;
			if (_docSelectedRules.TryGetValue(documentKey, out var value))
			{
				_selectedRulePack = value;
				_selectedRegulationIndex = GetRegulationIndexFromRulePack(value);
				if (taskPaneControl != null && taskPaneControl.ViewModel != null)
				{
					taskPaneControl.ViewModel.SelectedRulePack = value;
				}
				if (_ribbon != null)
				{
					try
					{
						_ribbon.InvalidateControl("ddRegulation");
					}
					catch
					{
					}
				}
				return true;
			}
			try
			{
				DocumentDetectionResult documentDetectionResult = DocumentRulePackDetector.Detect(doc);
				RulePackType rulePackType = (_selectedRulePack = documentDetectionResult.RulePack);
				_selectedRegulationIndex = GetRegulationIndexFromRulePack(rulePackType);
				_autoDetectedDocs.Add(documentKey);
				_docSelectedRules[documentKey] = rulePackType;
				if (taskPaneControl != null && taskPaneControl.ViewModel != null)
				{
					taskPaneControl.ViewModel.AutoDetectRulePackForActiveDocument(false, doc);
				}
				if (_ribbon != null)
				{
					try
					{
						_ribbon.InvalidateControl("ddRegulation");
					}
					catch
					{
					}
				}
				return true;
			}
			catch (Exception ex)
			{
				Trace.WriteLine("AutoDetectCurrentDocumentSilently Error: " + ex.Message);
				return false;
			}
		}

		private void OnWordDocumentChange()
		{
			try
			{
				if (WordModalDialogGuard.IsWordModalDialogOrMenuOpen((IntPtr)0, (IntPtr)0))
				{
					StatusBarFocusButtonManager.HideOverlay();
					return;
				}
				Document document = null;
				try
				{
					if (_wordApp != null && _wordApp.Documents.Count > 0)
					{
						document = _wordApp.ActiveDocument;
					}
				}
				catch
				{
				}
				if (document == null)
				{
					return;
				}
				try
				{
					TaskPaneControl taskPaneControl = (GetTaskPaneForActiveWindow()?.ContentControl as TaskPaneControl) ?? _taskPaneControl;
					if (taskPaneControl != null && taskPaneControl.ViewModel != null)
					{
						taskPaneControl.ViewModel.OnActiveDocumentChanged(document);
					}
				}
				catch
				{
				}
				try
				{
					StatusBarFocusButtonManager.UpdateActiveWindow();
				}
				catch
				{
				}
				string documentKey = GetDocumentKey(document);
				if (string.IsNullOrEmpty(documentKey))
				{
					return;
				}
				if (_docSelectedRules.TryGetValue(documentKey, out var value))
				{
					_selectedRulePack = value;
					_selectedRegulationIndex = GetRegulationIndexFromRulePack(value);
					if (_taskPaneControl != null && _taskPaneControl.ViewModel != null)
					{
						_taskPaneControl.ViewModel.SelectedRulePack = value;
					}
					if (_ribbon != null)
					{
						try
						{
							_ribbon.InvalidateControl("ddRegulation");
							return;
						}
						catch
						{
							return;
						}
					}
				}
				else
				{
					AutoDetectCurrentDocumentSilently(document);
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("OnWordDocumentChange Error: " + ex.Message);
			}
		}

		private void OnWordWindowActivate(Document doc, Microsoft.Office.Interop.Word.Window wn)
		{
			try
			{
				if (WordModalDialogGuard.IsWordModalDialogOrMenuOpen((IntPtr)0, (IntPtr)0))
				{
					StatusBarFocusButtonManager.HideOverlay();
					return;
				}
				OnWordDocumentChange();
				if (_ribbon == null)
				{
					return;
				}
				try
				{
					_ribbon.InvalidateControl("btnOpenTaskPane");
				}
				catch
				{
				}
				try
				{
					_ribbon.InvalidateControl("btnToggleTaskPane");
				}
				catch
				{
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("OnWordWindowActivate Error: " + ex.Message);
			}
		}

		private void OnWordWindowDeactivate(Document doc, Microsoft.Office.Interop.Word.Window wn)
		{
			try
			{
				StatusBarFocusButtonManager.HideOverlay();
			}
			catch (Exception ex)
			{
				Trace.WriteLine("OnWordWindowDeactivate Error: " + ex.Message);
			}
		}

		public void SetSuppressDialogs(bool suppress)
		{
			_suppressDialogs = suppress;
		}

		internal static void EnsureWpfApplication()
		{
			System.Windows.Application application = System.Windows.Application.Current;
			if (application == null)
			{
				application = new System.Windows.Application();
				application.ShutdownMode = ShutdownMode.OnExplicitShutdown;
			}
			if (_wpfExceptionHandlerAttached || application == null)
			{
				return;
			}
			_wpfExceptionHandlerAttached = true;
			application.DispatcherUnhandledException += delegate(object sender, DispatcherUnhandledExceptionEventArgs e)
			{
				try
				{
					string text = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "HnaVB");
					if (!Directory.Exists(text))
					{
						Directory.CreateDirectory(text);
					}
					File.AppendAllText(Path.Combine(text, "hnavb_debug.log"), $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] [WPF DispatcherUnhandledException] {e.Exception}\r\n");
				}
				catch
				{
				}
				e.Handled = true;
			};
		}

		public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
		{
			// DLL phụ thuộc bị thiếu hay bị cách ly thì .NET ném lỗi ngay lúc biên dịch (JIT) hàm dùng tới nó, trước khi vào được try của
			// chính hàm đó: thân hàm nằm ở OnConnectionCore để ở đây ghi được nhật ký. Ném lại, Word vẫn nhận lỗi như trước.
			try
			{
				OnConnectionCore(Application, AddInInst);
			}
			catch (Exception ex)
			{
				LogOnConnectionError(ex);
				throw;
			}
		}

		[System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
		private void OnConnectionCore(object Application, object AddInInst)
		{
			try
			{
				Instance = this;
				_wordApp = (Microsoft.Office.Interop.Word.Application)Application;
				WordAppInstance = _wordApp;
				_engine = new WordFormatEngine();
				_profileRepo = new JsonProfileRepository();
				try
				{
					_docChangeHandler = OnWordDocumentChange;
					_windowActivateHandler = OnWordWindowActivate;
					_windowDeactivateHandler = OnWordWindowDeactivate;
					((ApplicationEvents4_Event)_wordApp).DocumentChange += _docChangeHandler;
					((ApplicationEvents4_Event)_wordApp).WindowActivate += _windowActivateHandler;
					((ApplicationEvents4_Event)_wordApp).WindowDeactivate += _windowDeactivateHandler;
				}
				catch
				{
				}
				if (AddInInst is COMAddIn cOMAddIn)
				{
					cOMAddIn.Object = this;
					try
					{
						cOMAddIn.Description = "Chuẩn hóa thể thức văn bản và kiểm tra chính tả tiếng Việt - HNA Soft";
					}
					catch
					{
					}
				}
				EnsureAddinRegistryMetadataClean();
			}
			catch (Exception ex)
			{
				Trace.WriteLine("OnConnection Error: " + ex.Message);
				LogOnConnectionError(ex);
			}
		}

		private static void LogOnConnectionError(Exception ex)
		{
			try
			{
				string text = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "HnaVB");
				if (!Directory.Exists(text))
				{
					Directory.CreateDirectory(text);
				}
				File.AppendAllText(Path.Combine(text, "hnavb_debug.log"), $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] [OnConnection] {ex}\r\n");
			}
			catch
			{
			}
		}

		public void OnStartupComplete(ref Array custom)
		{
			try
			{
				Document document = null;
				try
				{
					if (_wordApp != null && _wordApp.Documents.Count > 0)
					{
						document = _wordApp.ActiveDocument;
					}
				}
				catch
				{
				}
				if (document != null)
				{
					AutoDetectCurrentDocumentSilently(document);
				}
				try
				{
					ChinhtaAIService.Initialize();
				}
				catch
				{
				}
				StartSharedTimer();
				try
				{
					StatusBarFocusButtonManager.Initialize(_wordApp);
				}
				catch (Exception ex)
				{
					Trace.WriteLine("StatusBarFocusButtonManager initialize error: " + ex.Message);
				}
				try
				{
					UserPersonalization p = new JsonProfileRepository().LoadPersonalization();
					HealthReminderService.Instance.ConfigureFromPersonalization(p);
					HealthReminderService.Instance.Start();
				}
				catch (Exception ex2)
				{
					Trace.WriteLine("HealthReminderService start error: " + ex2.Message);
				}
			}
			catch (Exception ex4)
			{
				Trace.WriteLine("OnStartupComplete Error: " + ex4.Message);
			}
		}

		private void CleanupAllAddinResources()
		{
			StopSharedTimer();
			try
			{
				if (_deferredPersonalizationTimer != null)
				{
					_deferredPersonalizationTimer.Stop();
					_deferredPersonalizationTimer.Dispose();
					_deferredPersonalizationTimer = null;
				}
			}
			catch
			{
			}
			try
			{
				HealthReminderService.Instance.Stop();
			}
			catch
			{
			}
			try
			{
				ChinhtaWorkerClient.Instance.Shutdown();
			}
			catch
			{
			}
			try
			{
				StatusBarFocusButtonManager.Shutdown();
			}
			catch
			{
			}
			try
			{
				if (_wordApp != null)
				{
					if (_docChangeHandler != null)
					{
						try
						{
							((ApplicationEvents4_Event)_wordApp).DocumentChange -= _docChangeHandler;
						}
						catch
						{
						}
						_docChangeHandler = null;
					}
					if (_windowActivateHandler != null)
					{
						try
						{
							((ApplicationEvents4_Event)_wordApp).WindowActivate -= _windowActivateHandler;
						}
						catch
						{
						}
						_windowActivateHandler = null;
					}
					if (_windowDeactivateHandler != null)
					{
						try
						{
							((ApplicationEvents4_Event)_wordApp).WindowDeactivate -= _windowDeactivateHandler;
						}
						catch
						{
						}
						_windowDeactivateHandler = null;
					}
				}
			}
			catch
			{
			}
			try
			{
				List<CustomTaskPane> list = new List<CustomTaskPane>();
				if (_taskPane != null)
				{
					list.Add(_taskPane);
				}
				if (_fallbackTaskPane != null && !list.Contains(_fallbackTaskPane))
				{
					list.Add(_fallbackTaskPane);
				}
				foreach (CustomTaskPane value in _windowTaskPanes.Values)
				{
					if (value != null && !list.Contains(value))
					{
						list.Add(value);
					}
				}
				_windowTaskPanes.Clear();
				foreach (CustomTaskPane item in list)
				{
					try
					{
						((_CustomTaskPaneEvents_Event)item).VisibleStateChange -= new _CustomTaskPaneEvents_VisibleStateChangeEventHandler(TaskPane_VisibleStateChange);
					}
					catch
					{
					}
					try
					{
						HandleTaskPaneClosed(item);
					}
					catch
					{
					}
					try
					{
						(item.ContentControl as TaskPaneControl)?.Dispose();
					}
					catch
					{
					}
					try
					{
						item.Visible = false;
					}
					catch
					{
					}
					try
					{
						item.Delete();
					}
					catch
					{
					}
					try
					{
						if (Marshal.IsComObject(item))
						{
							Marshal.ReleaseComObject(item);
						}
					}
					catch
					{
					}
				}
			}
			catch
			{
			}
			try
			{
				if (_taskPaneControl != null && !_taskPaneControl.IsDisposed)
				{
					_taskPaneControl.Dispose();
				}
			}
			catch
			{
			}
			_taskPane = null;
			_fallbackTaskPane = null;
			_taskPaneControl = null;
			_tempDoc = null;
			_ribbon = null;
			_ctpFactory = null;
			_engine = null;
			_cachedPersonalization = null;
			_cachedPersonalizationTick = 0;
			_autoDetectedDocs.Clear();
			_docSelectedRules.Clear();
			_isPersonalizationDialogOpen = false;
			try
			{
				System.Windows.Application wpfApp = System.Windows.Application.Current;
				if (wpfApp != null)
				{
					Action action = delegate
					{
						try
						{
							foreach (System.Windows.Window item2 in wpfApp.Windows.Cast<System.Windows.Window>().ToList())
							{
								try
								{
									item2.Close();
								}
								catch
								{
								}
							}
						}
						catch
						{
						}
					};
					if (wpfApp.Dispatcher != null && !wpfApp.Dispatcher.HasShutdownStarted)
					{
						if (wpfApp.Dispatcher.CheckAccess())
						{
							action();
						}
						else
						{
							wpfApp.Dispatcher.Invoke(action);
						}
					}
				}
			}
			catch
			{
			}
			if (WordAppInstance == _wordApp || _wordApp == null)
			{
				WordAppInstance = null;
			}
			_wordApp = null;
			if (Instance == this)
			{
				Instance = null;
			}
		}

		public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
		{
			try
			{
				CleanupAllAddinResources();
				GC.Collect();
				GC.WaitForPendingFinalizers();
				GC.Collect();
				GC.WaitForPendingFinalizers();
			}
			catch (Exception ex)
			{
				Trace.WriteLine("OnDisconnection Error: " + ex.Message);
			}
		}

		public void OnBeginShutdown(ref Array custom)
		{
			HnaVB.UI.Merge.TronWindow.DongLai();
			try
			{
				HealthReminderService.Instance.Stop();
			}
			catch
			{
			}
			try
			{
				ChinhtaWorkerClient.Instance.Shutdown();
			}
			catch
			{
			}
			try
			{
				StatusBarFocusButtonManager.Shutdown();
			}
			catch
			{
			}
		}

		public void OnAddInsUpdate(ref Array custom)
		{
		}

		public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
		{
			_ctpFactory = CTPFactoryInst;
		}

		public CustomTaskPane GetTaskPaneForWindow(Microsoft.Office.Interop.Word.Window win)
		{
			if (win == null)
			{
				return null;
			}
			try
			{
				int num = 0;
				try
				{
					num = HnaVB.WordEngine.Interop.WordWindow.Hwnd(win);
				}
				catch
				{
				}
				if (num != 0 && _windowTaskPanes.TryGetValue(num, out var value))
				{
					try
					{
						_ = value.Window;
						return value;
					}
					catch
					{
						_windowTaskPanes.Remove(num);
					}
				}
			}
			catch
			{
			}
			return null;
		}

		public CustomTaskPane GetTaskPaneForActiveWindow()
		{
			try
			{
				if (_wordApp != null && _wordApp.Windows.Count > 0)
				{
					Microsoft.Office.Interop.Word.Window activeWindow = _wordApp.ActiveWindow;
					if (activeWindow != null)
					{
						int num = 0;
						try
						{
							num = HnaVB.WordEngine.Interop.WordWindow.Hwnd(activeWindow);
						}
						catch
						{
						}
						if (num != 0 && _windowTaskPanes.TryGetValue(num, out var value))
						{
							try
							{
								_ = value.Window;
								return value;
							}
							catch
							{
								_windowTaskPanes.Remove(num);
							}
						}
					}
				}
			}
			catch
			{
			}
			return null;
		}

		private void WireUpTaskPaneControl(TaskPaneControl control)
		{
			if (control == null || control.ViewModel == null)
			{
				return;
			}
			control.ViewModel.SelectedRulePack = _selectedRulePack;
			try
			{
				Document document = null;
				try
				{
					if (_wordApp != null && _wordApp.Documents.Count > 0)
					{
						document = _wordApp.ActiveDocument;
					}
				}
				catch
				{
				}
				control.ViewModel.AutoDetectRulePackForActiveDocument(false, document);
			}
			catch
			{
			}
			control.ViewModel.OnRulePackChangedAction = delegate(RulePackType rule)
			{
				_selectedRulePack = rule;
				_selectedRegulationIndex = GetRegulationIndexFromRulePack(rule);
				Document doc = null;
				try
				{
					if (_wordApp != null && _wordApp.Documents.Count > 0)
					{
						doc = _wordApp.ActiveDocument;
					}
				}
				catch
				{
				}
				string documentKey = GetDocumentKey(doc);
				if (!string.IsNullOrEmpty(documentKey))
				{
					_docSelectedRules[documentKey] = rule;
					_autoDetectedDocs.Add(documentKey);
				}
				if (_ribbon != null)
				{
					try
					{
						_ribbon.InvalidateControl("ddRegulation");
					}
					catch
					{
					}
				}
			};
			control.ViewModel.SelectedPrintLayout = _selectedPrintLayout;
			control.ViewModel.OnPrintLayoutChangedAction = delegate(PrintLayoutMode mode)
			{
				_selectedPrintLayout = mode;
				_selectedPrintLayoutIndex = ((mode == PrintLayoutMode.TwoSidedMirror) ? 1 : 0);
			};
		}

		private CustomTaskPane EnsureTaskPane(bool makeVisible)
		{
			Microsoft.Office.Interop.Word.Window activeWindow = null;
			try
			{
				activeWindow = _wordApp?.ActiveWindow;
			}
			catch
			{
			}
			return EnsureTaskPaneForWindow(activeWindow, makeVisible);
		}

		public CustomTaskPane EnsureTaskPaneForWindow(Microsoft.Office.Interop.Word.Window activeWindow, bool makeVisible)
		{
			if (_ctpFactory == null)
			{
				return null;
			}
			if (activeWindow == null)
			{
				try
				{
					if (_wordApp != null && _wordApp.Windows.Count > 0)
					{
						activeWindow = _wordApp.ActiveWindow;
					}
				}
				catch
				{
				}
			}
			CustomTaskPane value = null;
			if (activeWindow != null)
			{
				int num = 0;
				try
				{
					num = HnaVB.WordEngine.Interop.WordWindow.Hwnd(activeWindow);
				}
				catch
				{
				}
				if (num != 0 && _windowTaskPanes.TryGetValue(num, out value))
				{
					try
					{
						_ = value.Window;
						if (makeVisible)
						{
							value.Visible = true;
						}
						_taskPane = value;
						_taskPaneControl = value.ContentControl as TaskPaneControl;
						return value;
					}
					catch
					{
						_windowTaskPanes.Remove(num);
						value = null;
					}
				}
				try
				{
					value = _ctpFactory.CreateCTP("HnaVB.Addin.TaskPaneControl", " ", activeWindow);
					value.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
					value.Width = 360;
					((_CustomTaskPaneEvents_Event)value).VisibleStateChange += new _CustomTaskPaneEvents_VisibleStateChangeEventHandler(TaskPane_VisibleStateChange);
					TaskPaneControl taskPaneControl = value.ContentControl as TaskPaneControl;
					if (taskPaneControl != null)
					{
						taskPaneControl.AttachedWindow = activeWindow;
						taskPaneControl.Initialize(_wordApp, ShowPersonalizationDialog, ShowLicenseDialog);
						WireUpTaskPaneControl(taskPaneControl);
					}
					if (num != 0)
					{
						_windowTaskPanes[num] = value;
					}
					_taskPane = value;
					_taskPaneControl = taskPaneControl;
					if (makeVisible)
					{
						value.Visible = true;
					}
					return value;
				}
				catch (Exception ex)
				{
					Trace.WriteLine("EnsureTaskPane for window failed: " + ex.Message);
				}
			}
			if (activeWindow == null)
			{
				return _taskPane ?? _fallbackTaskPane;
			}
			if (_fallbackTaskPane == null)
			{
				try
				{
					_fallbackTaskPane = _ctpFactory.CreateCTP("HnaVB.Addin.TaskPaneControl", " ", activeWindow);
					_fallbackTaskPane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
					_fallbackTaskPane.Width = 360;
					((_CustomTaskPaneEvents_Event)_fallbackTaskPane).VisibleStateChange += new _CustomTaskPaneEvents_VisibleStateChangeEventHandler(TaskPane_VisibleStateChange);
					if (_fallbackTaskPane.ContentControl is TaskPaneControl taskPaneControl2)
					{
						taskPaneControl2.AttachedWindow = activeWindow;
						taskPaneControl2.Initialize(_wordApp, ShowPersonalizationDialog, ShowLicenseDialog);
						WireUpTaskPaneControl(taskPaneControl2);
					}
				}
				catch (Exception ex2)
				{
					Trace.WriteLine("EnsureTaskPane Fallback Error: " + ex2.Message);
					try
					{
						_fallbackTaskPane?.Delete();
					}
					catch
					{
					}
					_fallbackTaskPane = null;
					_taskPane = null;
					_taskPaneControl = null;
					return null;
				}
			}
			_taskPane = _fallbackTaskPane;
			_taskPaneControl = _fallbackTaskPane?.ContentControl as TaskPaneControl;
			if (makeVisible && _fallbackTaskPane != null)
			{
				_fallbackTaskPane.Visible = true;
			}
			return _fallbackTaskPane;
		}

		private void TaskPane_VisibleStateChange(CustomTaskPane CustomTaskPaneInst)
		{
			try
			{
				if (CustomTaskPaneInst != null)
				{
					TaskPaneControl taskPaneControl = CustomTaskPaneInst.ContentControl as TaskPaneControl;
					if (taskPaneControl?.ViewModel != null)
					{
						taskPaneControl.ViewModel.IsPanelVisible = CustomTaskPaneInst.Visible;
					}
					if (!CustomTaskPaneInst.Visible)
					{
						HandleTaskPaneClosed(CustomTaskPaneInst);
					}
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("TaskPane_VisibleStateChange error: " + ex.Message);
			}
			finally
			{
				if (_ribbon != null)
				{
					try
					{
						_ribbon.InvalidateControl("btnOpenTaskPane");
					}
					catch
					{
					}
					try
					{
						_ribbon.InvalidateControl("btnToggleTaskPane");
					}
					catch
					{
					}
				}
			}
		}

		private void HandleTaskPaneClosed(CustomTaskPane pane)
		{
			try
			{
				if (pane?.ContentControl is TaskPaneControl taskPaneControl)
				{
					taskPaneControl.OnPanelClosed();
				}
				else if (_wordApp != null && _wordApp.Documents.Count > 0)
				{
					try
					{
						ChinhtaDocumentSession.ClearSessionHighlights(_wordApp.ActiveDocument);
						return;
					}
					catch
					{
						return;
					}
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("HandleTaskPaneClosed error: " + ex.Message);
			}
		}

		public string GetCustomUI(string RibbonID)
		{
			try
			{
				return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" onLoad=\"Ribbon_OnLoad\">\r\n  <ribbon>\r\n    <tabs>\r\n      <tab id=\"tabHnaVB\" label=\"HNA V&#259;n b&#7843;n\">\r\n\r\n        <!-- VI TRI 1: BANG DIEU KHIEN -->\r\n        <group id=\"grpHnaVB_Panel\" label=\"&#272;i&#7873;u Khi&#7875;n\">\r\n          <button id=\"btnOpenTaskPane\"\r\n                  getLabel=\"Ribbon_GetTaskPaneLabel\"\r\n                  size=\"large\"\r\n                  getImage=\"Ribbon_GetCustomIcon\"\r\n                  onAction=\"Ribbon_ToggleTaskPane\"\r\n                  screentip=\"B&#7843;ng &#272;i&#7873;u Khi&#7875;n\"\r\n                  supertip=\"Hi&#7875;n th&#7883; ho&#7863;c thu g&#7885;n B&#7843;ng &#273;i&#7873;u khi&#7875;n (TaskPane) Chu&#7849;n h&#243;a v&#259;n b&#7843;n &amp;&amp; Ch&#237;nh t&#7843; AI b&#234;n ph&#7843;i m&#224;n h&#236;nh.\" />\r\n        </group>\r\n\r\n        <!-- OCR: app OCR kem trong add-in -->\r\n        <group id=\"grpHnaVB_Ocr\" label=\"OCR\">\r\n          <button id=\"btnHnaOcr\"\r\n                  label=\"OCR PDF / &#7842;nh\"\r\n                  size=\"large\"\r\n                  getImage=\"Ribbon_GetCustomIcon\"\r\n                  onAction=\"Ribbon_OpenOcr\"\r\n                  screentip=\"OCR PDF / &#7842;nh th&#224;nh Word\"\r\n                  supertip=\"Nh&#7853;n d&#7841;ng ch&#7919; ti&#7871;ng Vi&#7879;t trong file PDF, &#7843;nh qu&#233;t, s&#7917;a ch&#237;nh t&#7843; r&#7891;i &#273;&#432;a v&#224;o Word, c&#259;n ch&#7881;nh theo quy chu&#7849;n &#273;ang c&#7845;u h&#236;nh.\" />\r\n        </group>\r\n\r\n        <!-- VI TRI 2 & 3: CHEN THE THUC & CHUAN HOA VAN BAN -->\r\n        <group id=\"grpHnaVB_FormatAndAI\" label=\"Th&#7875; Th&#7913;c &amp;&amp; Chu&#7849;n H&#243;a\">\r\n          <!-- VI TRI 2: CHEN THE THUC -->\r\n          <menu id=\"mnuQuickInsert\" label=\"Ch&#232;n&#10;Th&#7875; Th&#7913;c\"\r\n                size=\"large\"\r\n                getImage=\"Ribbon_GetCustomIcon\"\r\n                screentip=\"Ch&#232;n c&#225;c th&#224;nh ph&#7847;n th&#7875; th&#7913;c quy chu&#7849;n v&#224; thao t&#225;c trang\"\r\n                supertip=\"Ch&#232;n nhanh kh&#7889;i Qu&#7889;c hi&#7879;u, Ti&#234;u &#273;&#7873; c&#417; quan, T&#234;n lo&#7841;i v&#259;n b&#7843;n, Khung ch&#7919; k&#253;, N&#417;i nh&#7853;n, K&#253; hi&#7879;u m&#7853;t/kh&#7849;n v&#224; Th&#234;m trang ngang, Th&#234;m trang d&#7885;c, Thu g&#7885;n trang tr&#7889;ng.\">\r\n\r\n            <menu id=\"mnuSubAdminAgencies\" label=\"1. C&#417; quan ban h&#224;nh &#273;&#227; l&#432;u\" getImage=\"Ribbon_GetCustomIcon\">\r\n              <button id=\"btnInsQuocHieuAuto\" label=\"Ch&#232;n C&#417; quan m&#7863;c &#273;&#7883;nh (T&#7921; &#273;&#7897;ng)\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertQuocHieuAuto\" />\r\n              <button id=\"btnInsAdmin1\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertAdminAgency1\" />\r\n              <button id=\"btnInsAdmin2\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertAdminAgency2\" />\r\n              <button id=\"btnInsAdmin3\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertAdminAgency3\" />\r\n              <button id=\"btnInsAdmin4\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertAdminAgency4\" />\r\n              <button id=\"btnInsAdmin5\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertAdminAgency5\" />\r\n              <button id=\"btnInsAdmin6\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertAdminAgency6\" />\r\n              <button id=\"btnInsAdmin7\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertAdminAgency7\" />\r\n              <button id=\"btnInsAdmin8\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertAdminAgency8\" />\r\n              <button id=\"btnInsAdmin9\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertAdminAgency9\" />\r\n              <button id=\"btnInsAdmin10\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertAdminAgency10\" />\r\n            </menu>\r\n\r\n            <menu id=\"mnuSubSpecialMarks\" label=\"2. K&#253; hi&#7879;u m&#7853;t &amp;&amp; Kh&#7849;n c&#7845;p &#273;&#227; l&#432;u\" getImage=\"Ribbon_GetCustomIcon\">\r\n              <button id=\"btnInsMarkSaved1\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertMarkSaved1\" />\r\n              <button id=\"btnInsMarkSaved2\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertMarkSaved2\" />\r\n              <button id=\"btnInsMarkSaved3\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertMarkSaved3\" />\r\n              <button id=\"btnInsMarkSaved4\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertMarkSaved4\" />\r\n              <button id=\"btnInsMarkSaved5\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertMarkSaved5\" />\r\n              <button id=\"btnInsMarkSaved6\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertMarkSaved6\" />\r\n              <button id=\"btnInsMarkSaved7\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertMarkSaved7\" />\r\n              <button id=\"btnInsMarkSaved8\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertMarkSaved8\" />\r\n            </menu>\r\n\r\n            <menu id=\"mnuSubTitles\" label=\"3. T&#234;n lo&#7841;i v&#259;n b&#7843;n &amp;&amp; Tr&#237;ch y&#7871;u &#273;&#227; l&#432;u\" getImage=\"Ribbon_GetCustomIcon\">\r\n              <button id=\"btnInsDocTitleSaved1\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved1\" />\r\n              <button id=\"btnInsDocTitleSaved2\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved2\" />\r\n              <button id=\"btnInsDocTitleSaved3\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved3\" />\r\n              <button id=\"btnInsDocTitleSaved4\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved4\" />\r\n              <button id=\"btnInsDocTitleSaved5\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved5\" />\r\n              <button id=\"btnInsDocTitleSaved6\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved6\" />\r\n              <button id=\"btnInsDocTitleSaved7\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved7\" />\r\n              <button id=\"btnInsDocTitleSaved8\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved8\" />\r\n              <button id=\"btnInsDocTitleSaved9\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved9\" />\r\n              <button id=\"btnInsDocTitleSaved10\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved10\" />\r\n              <button id=\"btnInsDocTitleSaved11\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved11\" />\r\n              <button id=\"btnInsDocTitleSaved12\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertDocTitleSaved12\" />\r\n            </menu>\r\n\r\n            <menu id=\"mnuSubSavedSigners\" label=\"4. M&#7851;u Ch&#7919; k&#253; &amp;&amp; N&#417;i nh&#7853;n &#273;&#227; l&#432;u\" getImage=\"Ribbon_GetCustomIcon\">\r\n              <button id=\"btnInsSigAuto\" label=\"Ch&#232;n Ch&#7919; k&#253; &amp;&amp; N&#417;i nh&#7853;n (T&#7921; &#273;&#7897;ng)\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigAuto\" />\r\n              <button id=\"btnInsSigSaved1\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved1\" />\r\n              <button id=\"btnInsSigSaved2\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved2\" />\r\n              <button id=\"btnInsSigSaved3\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved3\" />\r\n              <button id=\"btnInsSigSaved4\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved4\" />\r\n              <button id=\"btnInsSigSaved5\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved5\" />\r\n              <button id=\"btnInsSigSaved6\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved6\" />\r\n              <button id=\"btnInsSigSaved7\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved7\" />\r\n              <button id=\"btnInsSigSaved8\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved8\" />\r\n              <button id=\"btnInsSigSaved9\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved9\" />\r\n              <button id=\"btnInsSigSaved10\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved10\" />\r\n              <button id=\"btnInsSigSaved11\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved11\" />\r\n              <button id=\"btnInsSigSaved12\" getLabel=\"Ribbon_GetFormatBlockLabel\" getVisible=\"Ribbon_GetFormatBlockVisible\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_InsertSigSaved12\" />\r\n            </menu>\r\n\r\n            <menuSeparator id=\"sepQuickInsert_PageOps\" />\r\n\r\n            <button id=\"btnLandscapePage\" label=\"5. Th&#234;m trang ngang\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_InsertLandscapePage\"\r\n                    screentip=\"Th&#234;m trang ngang (Section m&#7899;i)\" />\r\n            <button id=\"btnPortraitPage\" label=\"6. Th&#234;m trang d&#7885;c\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_InsertPortraitPage\"\r\n                    screentip=\"Th&#234;m trang d&#7885;c (Section m&#7899;i)\" />\r\n            <button id=\"btnDeleteBlankPages\" label=\"7. Thu g&#7885;n trang tr&#7889;ng\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_DeleteBlankPages\"\r\n                    screentip=\"Thu g&#7885;n trang tr&#7889;ng d&#432; th&#7915;a\" />\r\n\r\n            <menuSeparator id=\"sepQuickInsert_Settings\" />\r\n            <button id=\"btnFormatBlockManagerInInsert\"\r\n                    label=\"C&#224;i &#273;&#7863;t m&#7851;u th&#7875; th&#7913;c...\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_OpenFormatBlockManager\"\r\n                    screentip=\"C&#224;i &#273;&#7863;t v&#224; qu&#7843;n l&#253; c&#225;c m&#7851;u th&#7875; th&#7913;c &#273;&#417;n v&#7883;\" />\r\n          </menu>\r\n\r\n          <separator id=\"sepHnaVB_2_3\" />\r\n\r\n          <!-- VI TRI 3: CHUAN HOA VAN BAN (CHUA CAC DANG CHUAN HOA) -->\r\n          <menu id=\"mnuStandardizeText\" label=\"Chu&#7849;n H&#243;a&#10;V&#259;n B&#7843;n\"\r\n                size=\"large\"\r\n                getImage=\"Ribbon_GetCustomIcon\"\r\n                screentip=\"Chu&#7849;n h&#243;a v&#259;n b&#7843;n (C&#225;c d&#7841;ng chu&#7849;n h&#243;a)\"\r\n                supertip=\"T&#7853;p h&#7907;p c&#225;c d&#7841;ng chu&#7849;n h&#243;a: Chu&#7849;n h&#243;a d&#7845;u c&#226;u, Chu&#7849;n h&#243;a v&#259;n b&#7843;n AI, Chuy&#7875;n &#273;&#7893;i ph&#244;ng c&#361;, Chu&#7849;n h&#243;a c&#244;ng th&#7913;c, Chu&#7849;n h&#243;a l&#7873; A4 v&#224; R&#224; so&#225;t th&#7875; th&#7913;c.\">\r\n\r\n            <button id=\"btnStandardizeFontAndPunctuation\"\r\n                    label=\"Chu&#7849;n h&#243;a d&#7845;u c&#226;u &amp;&amp; ph&#244;ng ch&#7919;\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_StandardizeFontAndPunctuation\"\r\n                    screentip=\"Chu&#7849;n h&#243;a ph&#244;ng ch&#7919;, kho&#7843;ng c&#225;ch v&#224; d&#7845;u c&#226;u t&#7915;\" />\r\n\r\n            <button id=\"btnStandardizeAIText\"\r\n                    label=\"Chu&#7849;n h&#243;a v&#259;n b&#7843;n (AI / To&#224;n v&#259;n)\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_StandardizeAIText\"\r\n                    screentip=\"Chu&#7849;n h&#243;a v&#259;n b&#7843;n do AI t&#7841;o (ChatGPT, Gemini, Claude...)\" />\r\n\r\n            <button id=\"btnConvertOldFontsMenu\"\r\n                    label=\"Chuy&#7875;n &#273;&#7893;i font c&#361; (VNI / TCVN3 -&gt; Unicode)\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_ConvertOldFontsToUnicode\"\r\n                    screentip=\"Chuy&#7875;n &#273;&#7893;i to&#224;n b&#7897; ph&#244;ng ch&#7919; c&#361; sang Unicode Times New Roman\" />\r\n\r\n            <button id=\"btnStandardizeFormula\"\r\n                    label=\"Chu&#7849;n h&#243;a c&#244;ng th&#7913;c (* / LaTeX)\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_StandardizeFormulas\"\r\n                    screentip=\"Chu&#7849;n h&#243;a c&#244;ng th&#7913;c to&#225;n h&#7885;c / LaTeX sang Equation Word\" />\r\n\r\n            <splitButton id=\"splitPageSetupA4\">\r\n              <button id=\"btnPageSetupA4\"\r\n                      label=\"Chu&#7849;n h&#243;a l&#7873; A4\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_PageSetup\"\r\n                      screentip=\"Thi&#7871;t l&#7853;p kh&#7893; gi&#7845;y A4 v&#224; c&#259;n l&#7873; chu&#7849;n (20-20-30-15)\" />\r\n              <menu id=\"mnuPageSetupA4\">\r\n                <button id=\"btnPageSetupA4_Quick\"\r\n                        label=\"&#193;p d&#7909;ng nhanh l&#7873; chu&#7849;n A4 (20-20-30-15 mm)\"\r\n                        getImage=\"Ribbon_GetCustomIcon\"\r\n                        onAction=\"Ribbon_PageSetup\" />\r\n                <button id=\"btnOpenPageMarginDlg\"\r\n                        label=\"T&#249;y bi&#7871;n l&#7873; chi ti&#7871;t...\"\r\n                        getImage=\"Ribbon_GetCustomIcon\"\r\n                        onAction=\"Ribbon_OpenPageMarginDialog\"\r\n                        screentip=\"C&#224;i &#273;&#7863;t th&#244;ng s&#7889; c&#259;n l&#7873; chi ti&#7871;t\" />\r\n              </menu>\r\n            </splitButton>\r\n\r\n            <menuSeparator id=\"sepStd_FormatCheck\" />\r\n\r\n            <button id=\"btnCheckFormatMenu\"\r\n                    label=\"R&#224; so&#225;t &amp;&amp; Chu&#7849;n h&#243;a th&#7875; th&#7913;c...\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_CheckFormat\"\r\n                    screentip=\"M&#7903; b&#7843;ng r&#224; so&#225;t th&#7875; th&#7913;c chi ti&#7871;t v&#224; ch&#7885;n m&#7909;c c&#7847;n chu&#7849;n h&#243;a\" />\r\n          </menu>\r\n        </group>\r\n\r\n        <!-- VI TRI 4: CHINH TA AI (1 MUC LON DOC LAP) -->\r\n        <group id=\"grpHnaVB_SpellCheck\" label=\"Ch&#237;nh T&#7843; AI\">\r\n          <splitButton id=\"splitSpellCheck\" size=\"large\">\r\n            <button id=\"btnSpellCheck\"\r\n                    label=\"Ch&#237;nh T&#7843;&#10;AI\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_OpenSpellCheck\"\r\n                    screentip=\"Ki&#7875;m tra ch&#237;nh t&#7843; AI\"\r\n                    supertip=\"Kh&#7903;i ch&#7841;y ki&#7875;m tra ch&#237;nh t&#7843; ti&#7871;ng Vi&#7879;t ngo&#7841;i tuy&#7871;n b&#7857;ng AI v&#224; qu&#7843;n l&#253; t&#7915; &#273;i&#7875;n c&#225; nh&#226;n.\" />\r\n            <menu id=\"mnuSpellCheckOptions\" label=\"T&#249;y ch&#7885;n Ch&#237;nh t&#7843; AI\">\r\n              <button id=\"btnSpellCheckRun\"\r\n                      label=\"Ki&#7875;m tra ch&#237;nh t&#7843; AI (C&#226;n b&#7857;ng)\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_OpenSpellCheck\"\r\n                      screentip=\"Ch&#7881; b&#225;o nh&#7919;ng ch&#7895; ch&#7855;c ch&#7855;n sai\" />\r\n              <button id=\"btnSpellCheckRunUltra\"\r\n                      label=\"Ki&#7875;m tra ch&#237;nh t&#7843; AI (To&#224;n di&#7879;n)\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_OpenSpellCheckUltra\"\r\n                      screentip=\"B&#225;o c&#7843; nh&#7919;ng ch&#7895; nghi ng&#7901;\"\r\n                      supertip=\"B&#225;o c&#7843; ch&#7895; ch&#7855;c ch&#7855;n sai l&#7851;n ch&#7895; nghi ng&#7901; (t&#7915; l&#7841;, t&#7915; &#273;&#250;ng ch&#237;nh t&#7843; nh&#432;ng c&#243; th&#7875; sai ng&#7919; c&#7843;nh) &#273;&#7875; b&#7841;n t&#7921; xem l&#7841;i.\" />\r\n              <menuSeparator id=\"sepSpell_1\" />\r\n              <button id=\"btnSpellAddWord\"\r\n                      label=\"Th&#234;m t&#7915; &#273;&#250;ng v&#224;o t&#7915; &#273;i&#7875;n...\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_SpellAddWord\"\r\n                      screentip=\"Th&#234;m t&#7915; &#273;&#250;ng v&#224;o t&#7915; &#273;i&#7875;n AI (tudung.txt)\" />\r\n              <button id=\"btnSpellAddWrongWord\"\r\n                      label=\"&#272;&#225;nh d&#7845;u t&#7915; sai (t&#7915; sai c&#7889; &#273;&#7883;nh)...\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_SpellAddWrongWord\"\r\n                      screentip=\"Th&#234;m t&#7915; sai v&#224;o t&#7915; &#273;i&#7875;n AI (tusai.txt)\" />\r\n              <button id=\"btnSpellViewDict\"\r\n                      label=\"Qu&#7843;n l&#253; t&#7915; &#273;i&#7875;n ch&#237;nh t&#7843;...\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_SpellViewDict\"\r\n                      screentip=\"Xem, t&#236;m ki&#7875;m v&#224; qu&#7843;n l&#253; danh s&#225;ch t&#7915; &#273;&#250;ng/sai\" />\r\n            </menu>\r\n          </splitButton>\r\n        </group>\r\n\r\n        <!-- VI TRI 5: CONG CU (TAO MA QR, DOC TIEN SANG CHU, DANH SO TRANG, XOA NHAN XET) -->\r\n        <group id=\"grpHnaVB_Tools\" label=\"C&#244;ng C&#7909;\">\r\n          <button id=\"btnGenerateQrCode\"\r\n                  label=\"T&#7841;o M&#227;&#10;QR Code\"\r\n                  size=\"large\"\r\n                  getImage=\"Ribbon_GetCustomIcon\"\r\n                  onAction=\"Ribbon_GenerateQrCode\"\r\n                  screentip=\"T&#7841;o m&#227; QR t&#249;y bi&#7871;n t&#7915; n&#7897;i dung b&#244;i &#273;en\"\r\n                  supertip=\"T&#7841;o m&#227; QR Code s&#7855;c n&#233;t v&#7899;i t&#249;y ch&#7885;n m&#224;u s&#7855;c, ki&#7875;u &#273;i&#7875;m &#7843;nh, ki&#7875;u m&#7855;t &#273;&#7883;nh v&#7883;, n&#7873;n trong su&#7889;t v&#224; logo trung t&#226;m; ch&#232;n tr&#7921;c ti&#7871;p v&#224;o Word ho&#7863;c l&#432;u &#7843;nh PNG.\" />\r\n\r\n          <button id=\"btnNumberToVnd\"\r\n                  label=\"&#272;&#7885;c Ti&#7873;n&#10;Sang Ch&#7919;\"\r\n                  size=\"large\"\r\n                  getImage=\"Ribbon_GetCustomIcon\"\r\n                  onAction=\"Ribbon_NumberToVndWords\"\r\n                  screentip=\"&#272;&#7885;c s&#7889; ti&#7873;n sang ch&#7919; (VND)\"\r\n                  supertip=\"Gi&#7919; nguy&#234;n s&#7889; ti&#7873;n &#273;ang b&#244;i &#273;en v&#224; t&#7921; &#273;&#7897;ng ch&#232;n th&#234;m d&#242;ng ch&#7919; b&#234;n c&#7841;nh trong ngo&#7863;c (B&#7857;ng ch&#7919;: ... &#273;&#7891;ng).\" />\r\n\r\n          <splitButton id=\"splitCalc\" size=\"large\">\r\n            <button id=\"btnCalcMain\"\r\n                    label=\"T&#237;nh&#10;To&#225;n\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_CalcAuto\"\r\n                    screentip=\"C&#7897;ng tr&#7915; nh&#226;n chia trong v&#259;n b&#7843;n v&#224; trong b&#7843;ng\"\r\n                    supertip=\"B&#244;i &#273;en ph&#233;p t&#237;nh (v&#237; d&#7909; 17.350.000 x 8,5%) &#273;&#7875; ch&#232;n k&#7871;t qu&#7843; ngay sau; &#273;&#7863;t con tr&#7887; trong b&#7843;ng &#273;&#7875; c&#7897;ng c&#7897;t, c&#7897;ng h&#224;ng, nh&#226;n c&#7897;t; kh&#244;ng ch&#7885;n g&#236; th&#236; m&#7903; m&#225;y t&#237;nh nhanh. S&#7889; &#273;&#7885;c ki&#7875;u Vi&#7879;t Nam: d&#7845;u ch&#7845;m ng&#259;n h&#224;ng ngh&#236;n, d&#7845;u ph&#7849;y ng&#259;n ph&#7847;n l&#7867;.\" />\r\n            <menu id=\"mnuCalcOptions\" label=\"T&#249;y ch&#7885;n T&#237;nh to&#225;n\">\r\n              <button id=\"btnCalcExpression\"\r\n                      label=\"T&#237;nh ph&#233;p t&#237;nh &#273;ang b&#244;i &#273;en...\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_CalcExpression\"\r\n                      screentip=\"M&#7903; c&#7917;a s&#7893; t&#237;nh, xem tr&#432;&#7899;c r&#7891;i m&#7899;i ch&#232;n\" />\r\n              <menuSeparator id=\"sepCalc_1\" />\r\n              <button id=\"btnCalcCell\"\r\n                      label=\"T&#237;nh cho &#244; &#273;ang &#273;&#7913;ng...\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_CalcCell\"\r\n                      screentip=\"Ch&#7885;n ph&#233;p t&#237;nh cho &#244; &#273;ang &#273;&#7863;t con tr&#7887;, xem tr&#432;&#7899;c k&#7871;t qu&#7843;\" />\r\n              <button id=\"btnCalcSumColumn\"\r\n                      label=\"C&#7897;ng c&#7897;t...\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_CalcSumColumn\"\r\n                      screentip=\"C&#7897;ng m&#7897;t c&#7897;t c&#7911;a b&#7843;ng &#273;ang &#273;&#7863;t con tr&#7887;, ghi v&#224;o d&#242;ng t&#7893;ng\" />\r\n              <button id=\"btnCalcSumRow\"\r\n                      label=\"C&#7897;ng h&#224;ng...\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_CalcSumRow\"\r\n                      screentip=\"C&#7897;ng c&#225;c c&#7897;t tr&#234;n t&#7915;ng d&#242;ng c&#7911;a b&#7843;ng\" />\r\n              <button id=\"btnCalcProduct\"\r\n                      label=\"Nh&#226;n c&#7897;t cho m&#7885;i d&#242;ng...\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_CalcProduct\"\r\n                      screentip=\"V&#237; d&#7909; Th&#224;nh ti&#7873;n = S&#7889; l&#432;&#7907;ng x &#272;&#417;n gi&#225;\" />\r\n              <button id=\"btnCalcCheck\"\r\n                      label=\"So&#225;t l&#7841;i s&#7889; trong b&#7843;ng...\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_CalcCheck\"\r\n                      screentip=\"T&#237;nh l&#7841;i v&#224; ch&#7881; ra &#244; &#273;ang ghi kh&#225;c k&#7871;t qu&#7843;\" />\r\n              <menuSeparator id=\"sepCalc_2\" />\r\n              <button id=\"btnCalcQuick\"\r\n                      label=\"M&#225;y t&#237;nh nhanh...\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_CalcQuick\"\r\n                      screentip=\"G&#245; ph&#233;p t&#237;nh, ch&#232;n k&#7871;t qu&#7843; v&#224;o ch&#7895; con tr&#7887;\" />\r\n            </menu>\r\n          </splitButton>\r\n\r\n          <button id=\"btnPageNum\"\r\n                  label=\"&#272;&#225;nh S&#7889;&#10;Trang\"\r\n                  size=\"large\"\r\n                  getImage=\"Ribbon_GetCustomIcon\"\r\n                  onAction=\"Ribbon_InsertPageNumbers\"\r\n                  screentip=\"Thi&#7871;t l&#7853;p &#273;&#225;nh s&#7889; trang\"\r\n                  supertip=\"Cho ph&#233;p &#273;&#225;nh s&#7889; trang t&#7915; &#273;&#7847;u v&#259;n b&#7843;n ho&#7863;c b&#7855;t &#273;&#7847;u t&#7915; trang b&#7845;t k&#7923;, v&#7899;i s&#7889; b&#7855;t &#273;&#7847;u b&#7845;t k&#7923;.\" />\r\n\r\n          <splitButton id=\"splitAuditComments\" size=\"large\">\r\n            <button id=\"btnDeleteAuditCommentsMain\"\r\n                    label=\"X&#243;a&#10;Nh&#7853;n X&#233;t\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_DeleteAuditComments\"\r\n                    screentip=\"X&#243;a nh&#7853;n x&#233;t r&#224; so&#225;t HnaVB\"\r\n                    supertip=\"X&#243;a nhanh c&#225;c nh&#7853;n x&#233;t (Comment) r&#224; so&#225;t do HNA V&#259;n b&#7843;n t&#7841;o ra, ho&#7863;c ch&#7885;n m&#361;i t&#234;n &#273;&#7875; x&#243;a to&#224;n b&#7897; nh&#7853;n x&#233;t trong t&#224;i li&#7879;u.\" />\r\n            <menu id=\"mnuAuditCommentsOptions\" label=\"T&#249;y ch&#7885;n X&#243;a nh&#7853;n x&#233;t\">\r\n              <button id=\"btnDeleteAuditComments\"\r\n                      label=\"X&#243;a nh&#7853;n x&#233;t r&#224; so&#225;t HnaVB\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_DeleteAuditComments\" />\r\n              <button id=\"btnDeleteAllComments\"\r\n                      label=\"X&#243;a t&#7845;t c&#7843; nh&#7853;n x&#233;t trong v&#259;n b&#7843;n\"\r\n                      getImage=\"Ribbon_GetCustomIcon\"\r\n                      onAction=\"Ribbon_DeleteAllComments\" />\r\n            </menu>\r\n          </splitButton>\r\n        </group>\r\n\r\n        <!-- TRON VAN BAN -->\r\n        <group id=\"grpHnaVB_Merge\" label=\"Tr&#7897;n V&#259;n B&#7843;n\">\r\n          <button id=\"btnTronMain\"\r\n                  size=\"large\"\r\n                  label=\"Tr&#7897;n&#10;V&#259;n B&#7843;n\"\r\n                  getImage=\"Ribbon_GetCustomIcon\"\r\n                  onAction=\"Ribbon_TronOpen\"\r\n                  screentip=\"Tr&#7897;n v&#259;n b&#7843;n &#273;ang m&#7903; v&#7899;i danh s&#225;ch Excel\"\r\n                  supertip=\"C&#225;c d&#242;ng c&#249;ng h&#7907;p &#273;&#7891;ng, c&#249;ng kh&#225;ch h&#224;ng v&#224;o chung m&#7897;t v&#259;n b&#7843;n, m&#7895;i d&#242;ng th&#224;nh m&#7897;t h&#224;ng trong b&#7843;ng. Ra m&#7895;i b&#7897; m&#7897;t t&#7879;p Word, ho&#7863;c g&#7897;p t&#7845;t c&#7843; v&#224;o m&#7897;t t&#7879;p &#273;&#7875; in m&#7897;t l&#432;&#7907;t.\" />\r\n          <dynamicMenu id=\"mnuTronFields\"\r\n                       label=\"Ch&#232;n tr&#432;&#7901;ng\"\r\n                       getImage=\"Ribbon_GetCustomIcon\"\r\n                       getContent=\"Ribbon_TronMenu\"\r\n                       invalidateContentOnDrop=\"true\"\r\n                       screentip=\"Ch&#232;n t&#234;n c&#7897;t c&#7911;a danh s&#225;ch Excel v&#224;o ch&#7895; con tr&#7887;\" />\r\n          <button id=\"btnTronRow\"\r\n                  label=\"Th&#234;m h&#224;ng m&#7851;u v&#224;o b&#7843;ng\"\r\n                  getImage=\"Ribbon_GetCustomIcon\"\r\n                  onAction=\"Ribbon_TronAddRow\"\r\n                  screentip=\"&#272;&#7863;t con tr&#7887; &#7903; h&#224;ng ti&#234;u &#273;&#7873; c&#7911;a b&#7843;ng, b&#7845;m n&#250;t r&#7891;i ch&#7885;n c&#7897;t Excel cho t&#7915;ng &#244;. Khi tr&#7897;n, h&#224;ng m&#7851;u nh&#226;n l&#234;n theo s&#7889; d&#242;ng d&#7919; li&#7879;u\" />\r\n        </group>\r\n\r\n        <!-- VI TRI 6 & 7: TIEN ICH HE THONG & THONG TIN / GOP Y -->\r\n        <group id=\"grpHnaVB_SystemAndInfo\" label=\"H&#7879; Th&#7889;ng &amp;&amp; Th&#244;ng Tin\">\r\n          <!-- VI TRI 6: TIEN ICH HE THONG -->\r\n          <menu id=\"mnuSystemOps\" label=\"Ti&#7879;n &#205;ch&#10;H&#7879; Th&#7889;ng\"\r\n                size=\"large\"\r\n                getImage=\"Ribbon_GetCustomIcon\"\r\n                screentip=\"Ti&#7879;n &#237;ch h&#7879; th&#7889;ng &amp;&amp; Tr&#7907; gi&#250;p\">\r\n            <button id=\"btnFormatBlockManager\"\r\n                    label=\"C&#224;i &#273;&#7863;t h&#7879; th&#7889;ng &amp;&amp; M&#7851;u th&#7875; th&#7913;c...\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_OpenFormatBlockManager\"\r\n                    screentip=\"C&#224;i &#273;&#7863;t h&#7879; th&#7889;ng &amp;&amp; M&#7851;u th&#7875; th&#7913;c\" />\r\n            <button id=\"btnHealthReminderMenu\"\r\n                    label=\"Nh&#7855;c nh&#7903; ngh&#7881; ng&#417;i...\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_OpenHealthReminderSettings\"\r\n                    screentip=\"C&#224;i &#273;&#7863;t nh&#7855;c nh&#7903; ngh&#7881; ng&#417;i\" />\r\n            <button id=\"btnWordShortcutsMenu\"\r\n                    label=\"H&#432;&#7899;ng d&#7851;n ph&#237;m t&#7855;t Word...\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_OpenWordShortcuts\"\r\n                    screentip=\"H&#432;&#7899;ng d&#7851;n ph&#237;m t&#7855;t Word ti&#7879;n l&#7907;i &amp;&amp; tinh g&#7885;n\" />\r\n            <menuSeparator id=\"sepSys_1\" />\r\n            <button id=\"btnOfficeResiliency\"\r\n                    label=\"Kh&#244;i ph&#7909;c Add-in tr&#234;n Word\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_OfficeResiliency\"\r\n                    screentip=\"Kh&#244;i ph&#7909;c tr&#7841;ng th&#225;i Add-in tr&#234;n Word\" />\r\n            <button id=\"btnDisableAddin\"\r\n                    label=\"T&#7841;m t&#7855;t Add-in (H&#7895; tr&#7907; m&#7903; Macro)\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_DisableAddin\"\r\n                    screentip=\"T&#7841;m t&#7855;t (Disable) Add-in HNA V&#259;n b&#7843;n m&#224; kh&#244;ng x&#243;a kh&#7887;i Word\"\r\n                    supertip=\"T&#7841;m t&#7855;t Add-in HNA V&#259;n b&#7843;n (&#273;&#7863;t LoadBehavior = 0 v&#224; ng&#7855;t k&#7871;t n&#7889;i trong phi&#234;n Word) &#273;&#7875; m&#7903; Macro VBA. B&#7841;n c&#243; th&#7875; b&#7853;t l&#7841;i b&#7845;t k&#7923; l&#250;c n&#224;o trong File -&gt; Options -&gt; Add-ins -&gt; COM Add-ins (Go...).\" />\r\n          </menu>\r\n\r\n          <separator id=\"sepHnaVB_6_7\" />\r\n\r\n          <!-- VI TRI 7: THONG TIN / GOP Y -->\r\n          <menu id=\"mnuInfoFeedback\" label=\"Gi&#7899;i&#10;Thi&#7879;u\"\r\n                size=\"large\"\r\n                getImage=\"Ribbon_GetCustomIcon\"\r\n                screentip=\"Th&#244;ng tin ph&#7847;n m&#7873;m v&#224; h&#432;&#7899;ng d&#7851;n\">\r\n            <button id=\"btnUserGuidePdfDirect\"\r\n                    label=\"H&#432;&#7899;ng d&#7851;n s&#7917; d&#7909;ng...\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_OpenUserGuidePdf\"\r\n                    screentip=\"H&#432;&#7899;ng d&#7851;n s&#7917; d&#7909;ng HNA V&#259;n b&#7843;n\"\r\n                    supertip=\"M&#7903; trang h&#432;&#7899;ng d&#7851;n c&#225;c ch&#7913;c n&#259;ng c&#7911;a add-in trong tr&#236;nh duy&#7879;t.\" />\r\n            <menuSeparator id=\"sepInfoGuide\" />\r\n            <button id=\"btnAboutAppDirect\"\r\n                    label=\"Th&#244;ng tin ph&#7847;n m&#7873;m &amp;&amp; T&#225;c gi&#7843;...\"\r\n                    getImage=\"Ribbon_GetCustomIcon\"\r\n                    onAction=\"Ribbon_ShowHnaVBInfo\"\r\n                    screentip=\"Th&#244;ng tin ph&#7847;n m&#7873;m &amp;&amp; T&#225;c gi&#7843;\" />\r\n            </menu>\r\n        </group>\r\n\r\n      </tab>\r\n    </tabs>\r\n  </ribbon>\r\n  <contextMenus>\r\n    <contextMenu idMso=\"ContextMenuTextTable\">\r\n      <menu id=\"mnuCtxTCalc\" label=\"T&#237;nh To&#225;n (HNA)\" getImage=\"Ribbon_GetCustomIcon\">\r\n        <button id=\"btnCtxTCell\" label=\"Ch&#7885;n ph&#233;p t&#237;nh cho &#244; n&#224;y...\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_CalcCell\" />\r\n        <button id=\"btnCtxTSumAbove\" label=\"C&#7897;ng c&#225;c s&#7889; ph&#237;a tr&#234;n...\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_CalcSumAbove\" />\r\n        <button id=\"btnCtxTSumLeft\" label=\"C&#7897;ng c&#225;c s&#7889; b&#234;n tr&#225;i...\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_CalcSumLeft\" />\r\n        <menuSeparator id=\"sepCtxT\" />\r\n        <button id=\"btnCtxTProduct\" label=\"Nh&#226;n c&#7897;t cho m&#7885;i d&#242;ng...\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_CalcProduct\" />\r\n        <button id=\"btnCtxTCheck\" label=\"So&#225;t l&#7841;i s&#7889; trong b&#7843;ng...\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_CalcCheck\" />\r\n      </menu>\r\n    </contextMenu>\r\n    <contextMenu idMso=\"ContextMenuTableCell\">\r\n      <menu id=\"mnuCtxCCalc\" label=\"T&#237;nh To&#225;n (HNA)\" getImage=\"Ribbon_GetCustomIcon\">\r\n        <button id=\"btnCtxCCell\" label=\"Ch&#7885;n ph&#233;p t&#237;nh cho &#244; n&#224;y...\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_CalcCell\" />\r\n        <button id=\"btnCtxCSumAbove\" label=\"C&#7897;ng c&#225;c s&#7889; ph&#237;a tr&#234;n...\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_CalcSumAbove\" />\r\n        <button id=\"btnCtxCSumLeft\" label=\"C&#7897;ng c&#225;c s&#7889; b&#234;n tr&#225;i...\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_CalcSumLeft\" />\r\n        <menuSeparator id=\"sepCtxC\" />\r\n        <button id=\"btnCtxCProduct\" label=\"Nh&#226;n c&#7897;t cho m&#7885;i d&#242;ng...\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_CalcProduct\" />\r\n        <button id=\"btnCtxCCheck\" label=\"So&#225;t l&#7841;i s&#7889; trong b&#7843;ng...\" getImage=\"Ribbon_GetCustomIcon\" onAction=\"Ribbon_CalcCheck\" />\r\n      </menu>\r\n    </contextMenu>\r\n  </contextMenus>\r\n</customUI>";
			}
			catch (Exception ex)
			{
				Trace.WriteLine("GetCustomUI Error: " + ex.Message);
			}
			return null;
		}

		public void Ribbon_OnLoad(IRibbonUI ribbon)
		{
			_ribbon = ribbon;
			try
			{
				Document document = null;
				try
				{
					if (_wordApp != null && _wordApp.Documents.Count > 0)
					{
						document = _wordApp.ActiveDocument;
					}
				}
				catch
				{
				}
				if (document != null)
				{
					AutoDetectCurrentDocumentSilently(document);
				}
			}
			catch
			{
			}
		}

		[DllImport("user32.dll")]
		private static extern bool EnableWindow(IntPtr hWnd, bool bEnable);

		[DllImport("user32.dll")]
		private static extern bool IsWindowEnabled(IntPtr hWnd);

		[DllImport("user32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		private static extern bool IsWindow(IntPtr hWnd);

		[DllImport("user32.dll")]
		[return: MarshalAs(UnmanagedType.Bool)]
		private static extern bool IsWindowVisible(IntPtr hWnd);

		[DllImport("user32.dll")]
		private static extern bool SetForegroundWindow(IntPtr hWnd);

		[DllImport("user32.dll")]
		private static extern void DisableProcessWindowsGhosting();

		public IntPtr GetWordHwnd()
		{
			try
			{
				if (_wordApp != null && _wordApp.Windows != null && _wordApp.Windows.Count > 0)
				{
					int hwnd = HnaVB.WordEngine.Interop.WordWindow.Hwnd(_wordApp.ActiveWindow);
					if (hwnd != 0)
					{
						IntPtr intPtr = new IntPtr(hwnd);
						if (IsWindow(intPtr))
						{
							return intPtr;
						}
					}
				}
			}
			catch
			{
			}
			try
			{
				IntPtr mainWindowHandle = Process.GetCurrentProcess().MainWindowHandle;
				if (mainWindowHandle != IntPtr.Zero && IsWindow(mainWindowHandle))
				{
					return mainWindowHandle;
				}
			}
			catch
			{
			}
			return IntPtr.Zero;
		}

		private LongOperationOutcome RunLongOperation(string title, string initialStatus, Action work, out Exception error, int expectedSteps = 0)
		{
			error = null;
			if (_longOperationRunning)
			{
				return LongOperationOutcome.Busy;
			}
			_longOperationRunning = true;
			IntPtr wordHwnd = GetWordHwnd();
			bool flag = false;
			ProgressDialogHost progressDialogHost = null;
			try
			{
				if (!SuppressDialogs)
				{
					try
					{
						progressDialogHost = ProgressDialogHost.Start(title, initialStatus, wordHwnd, allowCancel: true);
					}
					catch
					{
						progressDialogHost = null;
					}
				}
				ProgressDialogHost progressHost = progressDialogHost;
				using (OperationProgress.Begin(delegate(int pct, string msg)
				{
					if (progressHost != null)
					{
						progressHost.Update(pct, msg);
					}
				}, () => progressHost != null && progressHost.IsCancelRequested))
				{
					using (new SafeUndoScope(_wordApp, title))
					{
						if (expectedSteps > 0)
						{
							OperationProgress.Expect(expectedSteps);
						}
						try
						{
							work();
						}
						catch (OperationCanceledException)
						{
							return LongOperationOutcome.Cancelled;
						}
						catch (Exception ex2)
						{
							if (OperationProgress.WasCancelled)
							{
								return LongOperationOutcome.Cancelled;
							}
							error = ex2;
							return LongOperationOutcome.Failed;
						}
						return OperationProgress.WasCancelled ? LongOperationOutcome.Cancelled : LongOperationOutcome.Completed;
					}
				}
			}
			finally
			{
				if (progressDialogHost != null)
				{
					try
					{
						progressDialogHost.Dispose();
					}
					catch
					{
					}
				}
				if (flag)
				{
					try
					{
						SetForegroundWindow(wordHwnd);
					}
					catch
					{
					}
				}
				_longOperationRunning = false;
			}
		}

		private bool RunLongOperationWithNotices(string title, string initialStatus, Action work, int expectedSteps = 0)
		{
			Exception error;
			switch (RunLongOperation(title, initialStatus, work, out error, expectedSteps))
			{
			case LongOperationOutcome.Completed:
				return true;
			case LongOperationOutcome.Cancelled:
				ShowModernInfo("Đã dừng theo yêu cầu.\r\n\r\nPhần văn bản đã thay đổi trước khi dừng có thể khôi phục bằng Ctrl+Z (Hoàn tác) một lần.", title);
				return false;
			case LongOperationOutcome.Busy:
				ShowModernInfo("HNA Văn bản đang xử lý một tác vụ khác. Vui lòng chờ tác vụ đó hoàn tất.");
				return false;
			default:
				ShowModernError(title + ": " + ((error != null) ? error.Message : "Lỗi không xác định."));
				return false;
			}
		}

		private void ShowModernInfo(string message, string title = "HNA Văn bản")
		{
			if (!SuppressDialogs)
			{
				EnsureWpfApplication();
				ModernMessageDialog.ShowInfo(message, title, GetWordHwnd());
			}
		}

		private void ShowModernSuccess(string message, string title = "HNA Văn bản")
		{
			if (!SuppressDialogs)
			{
				EnsureWpfApplication();
				ModernMessageDialog.ShowSuccess(message, title, GetWordHwnd());
			}
		}

		private void ShowModernWarning(string message, string title = "HNA Văn bản")
		{
			if (!SuppressDialogs)
			{
				EnsureWpfApplication();
				ModernMessageDialog.ShowWarning(message, title, GetWordHwnd());
			}
		}

		private void ShowModernError(string message, string title = "HNA Văn bản")
		{
			if (!SuppressDialogs)
			{
				EnsureWpfApplication();
				ModernMessageDialog.ShowError(message, title, GetWordHwnd());
			}
		}

		private bool ShowModernConfirm(string message, string title = "HNA Văn bản", string okText = "Đồng ý", string cancelText = "Hủy Bỏ")
		{
			if (SuppressDialogs)
			{
				return true;
			}
			EnsureWpfApplication();
			return ModernMessageDialog.ShowConfirm(message, title, okText, cancelText, GetWordHwnd());
		}

		private bool EnsureLicenseActive()
		{
			return true;
		}

		private bool EnsureActiveDocument(out Document doc)
		{
			doc = null;
			if (_wordApp == null)
			{
				try
				{
					_wordApp = (Microsoft.Office.Interop.Word.Application)Marshal.GetActiveObject("Word.Application");
				}
				catch
				{
				}
			}
			if (_wordApp == null || _wordApp.Documents.Count == 0)
			{
				ShowModernInfo("Vui lòng mở một tài liệu Word trước khi thực hiện thao tác.");
				return false;
			}
			try
			{
				doc = _wordApp.ActiveDocument;
			}
			catch
			{
				doc = null;
			}
			return doc != null;
		}

		public void OnToggleTaskPaneClicked(IRibbonControl control, bool isPressed)
		{
			try
			{
				CustomTaskPane customTaskPane = EnsureTaskPane(isPressed);
				if (customTaskPane != null)
				{
					customTaskPane.Visible = isPressed;
				}
				if (!isPressed && customTaskPane != null)
				{
					HandleTaskPaneClosed(customTaskPane);
				}
				if (_ribbon != null)
				{
					try
					{
						_ribbon.InvalidateControl("btnOpenTaskPane");
					}
					catch
					{
					}
					try
					{
						_ribbon.InvalidateControl("btnToggleTaskPane");
						return;
					}
					catch
					{
						return;
					}
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("OnToggleTaskPaneClicked Error: " + ex.Message);
			}
		}

		public void ToggleTaskPaneForWindow(Microsoft.Office.Interop.Word.Window targetWindow)
		{
			try
			{
				if (targetWindow == null)
				{
					try
					{
						targetWindow = _wordApp?.ActiveWindow;
					}
					catch
					{
					}
				}
				if (targetWindow == null)
				{
					ShowModernError("Không thể mở Bảng điều khiển (TaskPane). Vui lòng đảm bảo tài liệu Word đang được mở.");
					return;
				}
				try
				{
					targetWindow.Activate();
				}
				catch
				{
				}
				CustomTaskPane taskPaneForWindow = GetTaskPaneForWindow(targetWindow);
				bool flag = taskPaneForWindow == null || !taskPaneForWindow.Visible;
				CustomTaskPane customTaskPane = EnsureTaskPaneForWindow(targetWindow, flag);
				if (customTaskPane != null)
				{
					customTaskPane.Visible = flag;
					if (flag)
					{
						TaskPaneControl taskPaneControl = (customTaskPane.ContentControl as TaskPaneControl) ?? _taskPaneControl;
						if (taskPaneControl?.ViewModel != null)
						{
							taskPaneControl.ViewModel.SelectedTabIndex = 0;
						}
					}
					else
					{
						HandleTaskPaneClosed(customTaskPane);
					}
				}
				else if (flag)
				{
					ShowModernError("Không thể mở Bảng điều khiển (TaskPane). Vui lòng đảm bảo tài liệu Word đang được mở.");
				}
				if (_ribbon == null)
				{
					return;
				}
				try
				{
					_ribbon.InvalidateControl("btnOpenTaskPane");
				}
				catch
				{
				}
				try
				{
					_ribbon.InvalidateControl("btnToggleTaskPane");
				}
				catch
				{
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("ToggleTaskPaneForWindow Error: " + ex.Message);
				ShowModernError("Lỗi khi mở Panel: " + ex.Message);
			}
		}

		public void ToggleTaskPaneForHwnd(IntPtr hwnd)
		{
			ToggleTaskPaneForHwnd((int)hwnd.ToInt64());
		}

		public void ToggleTaskPaneForHwnd(int hwnd)
		{
			Microsoft.Office.Interop.Word.Window window = null;
			try
			{
				if (_wordApp != null && _wordApp.Windows != null)
				{
					foreach (Microsoft.Office.Interop.Word.Window window2 in _wordApp.Windows)
					{
						try
						{
							if (HnaVB.WordEngine.Interop.WordWindow.Hwnd(window2) == hwnd)
							{
								window = window2;
								break;
							}
						}
						catch
						{
						}
					}
				}
			}
			catch
			{
			}
			if (window == null)
			{
				try
				{
					window = _wordApp?.ActiveWindow;
				}
				catch
				{
				}
			}
			ToggleTaskPaneForWindow(window);
		}

		private OcrBridge _ocr;

		private System.Windows.Forms.Timer _sharedTimer;

		private string _sharedStamp;

		/// <summary>Nhịp nửa giây: nhận tệp app OCR giao, và nạp lại quy chuẩn khi app OCR (hay bản khác) vừa sửa cấu hình chung.</summary>
		private void StartSharedTimer()
		{
			if (_sharedTimer != null)
			{
				return;
			}
			KieuBridge.ChangedOutside(ref _sharedStamp);
			_sharedTimer = new System.Windows.Forms.Timer { Interval = 500 };
			_sharedTimer.Tick += delegate
			{
				try
				{
					_ocr?.Pump();
					if (!_isPersonalizationDialogOpen && KieuBridge.ChangedOutside(ref _sharedStamp))
					{
						RefreshPersonalizationState();
					}
				}
				catch (Exception ex)
				{
					Trace.WriteLine("SharedTimer: " + ex.Message);
				}
			};
			_sharedTimer.Start();
		}

		private void StopSharedTimer()
		{
			_sharedTimer?.Stop();
			_sharedTimer?.Dispose();
			_sharedTimer = null;
			_ocr?.Close();
			_ocr = null;
		}

		public void Ribbon_OpenOcr(IRibbonControl control)
		{
			try
			{
				StartSharedTimer();
				_ocr = _ocr ?? new OcrBridge(_wordApp);
				_ocr.Open();
			}
			catch (Exception ex)
			{
				ShowModernError("Không mở được OCR: " + ex.Message);
			}
		}

		public void Ribbon_ToggleTaskPane(IRibbonControl control)
		{
			Microsoft.Office.Interop.Word.Window targetWindow = (control?.Context as Microsoft.Office.Interop.Word.Window) ?? _wordApp?.ActiveWindow;
			ToggleTaskPaneForWindow(targetWindow);
		}

		public void OnToggleTaskPaneClicked(IRibbonControl control)
		{
			Ribbon_ToggleTaskPane(control);
		}

		public bool GetTaskPanePressed(IRibbonControl control)
		{
			try
			{
				Microsoft.Office.Interop.Word.Window window = (control?.Context as Microsoft.Office.Interop.Word.Window) ?? _wordApp?.ActiveWindow;
				if (window != null)
				{
					CustomTaskPane taskPaneForWindow = GetTaskPaneForWindow(window);
					if (taskPaneForWindow != null)
					{
						return taskPaneForWindow.Visible;
					}
				}
			}
			catch
			{
			}
			return false;
		}

		public string Ribbon_GetTaskPaneLabel(IRibbonControl control)
		{
			return "Bảng\nĐiều Khiển";
		}

		public void Ribbon_AutoStandardize(IRibbonControl control)
		{
			Ribbon_CheckFormat(control);
		}

		public unsafe void Ribbon_CheckFormat(IRibbonControl control)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
			{
				return;
			}
			string documentKey = GetDocumentKey(doc);
			if (!string.IsNullOrEmpty(documentKey) && !_autoDetectedDocs.Contains(documentKey))
			{
				AutoDetectCurrentDocumentSilently(doc);
			}
			try
			{
				EnsureWpfApplication();
				FormatInspectionWindow.ShowInspection(doc, _selectedRulePack, _selectedPrintLayout, (IntPtr?)(void*)(long)GetWordHwnd(), _profileRepo.LoadPersonalization());
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi khởi chạy Kiểm tra thể thức: " + ex.Message);
			}
		}

		public void Ribbon_DetectDocument(IRibbonControl control)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
			{
				return;
			}
			try
			{
				string text = "";
				try
				{
					Document document = doc;
					object Start = 0;
					object End = Math.Min(doc.Content.End, 2500);
					text = document.Range(ref Start, ref End).Text ?? "";
				}
				catch
				{
				}
				RulePackType rulePackType = (_selectedRulePack = _engine.RuleEngine.DetectRulePack(text));
				_selectedRegulationIndex = GetRegulationIndexFromRulePack(rulePackType);
				string documentKey = GetDocumentKey(doc);
				if (!string.IsNullOrEmpty(documentKey))
				{
					_autoDetectedDocs.Add(documentKey);
					_docSelectedRules[documentKey] = rulePackType;
				}
				if (_taskPaneControl != null && _taskPaneControl.ViewModel != null)
				{
					_taskPaneControl.ViewModel.SelectedRulePack = rulePackType;
				}
				if (_ribbon != null)
				{
					try
					{
						_ribbon.InvalidateControl("ddRegulation");
					}
					catch
					{
					}
				}
				string text2 = null;
				string text3 = null;
				if (!string.IsNullOrEmpty(text))
				{
					string[] array = text.Split(new char[2] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
					for (int i = 0; i < array.Length; i++)
					{
						string text4 = array[i].Trim();
						if (text3 == null && (RegexPatterns.MilitaryNumber.IsMatch(text4) || RegexPatterns.AdminNumber.IsMatch(text4) || RegexPatterns.PartyNumber.IsMatch(text4) || RegexPatterns.DocumentNumberGeneral.IsMatch(text4)))
						{
							text3 = text4;
						}
						else if (text2 == null && (RegexPatterns.MilitaryAgency.IsMatch(text4) || RegexPatterns.AdminAgency.IsMatch(text4) || RegexPatterns.PartyAgency.IsMatch(text4)))
						{
							text2 = text4;
						}
					}
				}
				if (!SuppressDialogs)
				{
					EnsureWpfApplication();
					RegulationDetectDialog.ShowDetectResult(rulePackType, text2, text3, GetWordHwnd(), _profileRepo.LoadPersonalization()?.GetTemplateConfig(rulePackType, _taskPaneControl?.ViewModel?.SelectedRulePackId));
				}
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi nhận diện văn bản: " + ex.Message);
			}
		}

		public int Ribbon_GetDefaultRegulation(IRibbonControl control)
		{
			try
			{
				Document document = null;
				try
				{
					if (_wordApp != null && _wordApp.Documents.Count > 0)
					{
						document = _wordApp.ActiveDocument;
					}
				}
				catch
				{
				}
				if (document != null)
				{
					string documentKey = GetDocumentKey(document);
					if (!string.IsNullOrEmpty(documentKey))
					{
						RulePackType value;
						if (!_autoDetectedDocs.Contains(documentKey))
						{
							AutoDetectCurrentDocumentSilently(document);
						}
						else if (_docSelectedRules.TryGetValue(documentKey, out value))
						{
							_selectedRulePack = value;
							_selectedRegulationIndex = GetRegulationIndexFromRulePack(value);
						}
					}
				}
			}
			catch
			{
			}
			return _selectedRegulationIndex;
		}

		public void Ribbon_SelectRegulation(IRibbonControl control, string selectedId, int selectedIndex)
		{
			_selectedRegulationIndex = selectedIndex;
			if (selectedIndex == 1)
			{
				_selectedRulePack = RulePackType.HD05_VPTW;
			}
			else
			{
				_selectedRulePack = RulePackType.ND30_2020;
			}
			try
			{
				Document doc = null;
				try
				{
					if (_wordApp != null && _wordApp.Documents.Count > 0)
					{
						doc = _wordApp.ActiveDocument;
					}
				}
				catch
				{
				}
				string documentKey = GetDocumentKey(doc);
				if (!string.IsNullOrEmpty(documentKey))
				{
					_docSelectedRules[documentKey] = _selectedRulePack;
					_autoDetectedDocs.Add(documentKey);
				}
			}
			catch
			{
			}
			if (_taskPaneControl != null && _taskPaneControl.ViewModel != null)
			{
				_taskPaneControl.ViewModel.SelectedRulePack = _selectedRulePack;
			}
		}

		public int Ribbon_GetDefaultOrgLevel(IRibbonControl control)
		{
			return _selectedOrgLevelIndex;
		}

		public void Ribbon_SelectOrgLevel(IRibbonControl control, string selectedId, int selectedIndex)
		{
			_selectedOrgLevelIndex = selectedIndex;
		}

		public int Ribbon_GetDefaultDocType(IRibbonControl control)
		{
			return _selectedDocTypeIndex;
		}

		public void Ribbon_SelectDocType(IRibbonControl control, string selectedId, int selectedIndex)
		{
			_selectedDocTypeIndex = selectedIndex;
		}

		public int Ribbon_GetDefaultPrintLayout(IRibbonControl control)
		{
			return _selectedPrintLayoutIndex;
		}

		public void Ribbon_SelectPrintLayout(IRibbonControl control, string selectedId, int selectedIndex)
		{
			_selectedPrintLayoutIndex = selectedIndex;
			_selectedPrintLayout = ((selectedIndex == 1) ? PrintLayoutMode.TwoSidedMirror : PrintLayoutMode.SingleSided);
			if (_taskPaneControl != null && _taskPaneControl.ViewModel != null)
			{
				_taskPaneControl.ViewModel.SelectedPrintLayout = _selectedPrintLayout;
			}
		}

		public string Ribbon_GetFormatBlockLabel(IRibbonControl control)
		{
			try
			{
				if (control == null || string.IsNullOrEmpty(control.Id))
				{
					return "Khối chuẩn";
				}
				UserPersonalization cachedPersonalization = GetCachedPersonalization();
				int result5;
				if (control.Id.StartsWith("btnInsAdmin", StringComparison.OrdinalIgnoreCase))
				{
					if (int.TryParse(control.Id.Substring("btnInsAdmin".Length), out var result))
					{
						int num = result - 1;
						List<AgencyProfile> list = ((cachedPersonalization.AgenciesCustom != null && cachedPersonalization.AgenciesCustom.Count > 0) ? cachedPersonalization.AgenciesCustom : cachedPersonalization.AgenciesAdmin);
						if (list != null && num >= 0 && num < list.Count)
						{
							string text = list[num].Alias;
							if (string.IsNullOrWhiteSpace(text))
							{
								text = list[num].AgencyName;
							}
							return $"{result}. {text}";
						}
						return $"{result}. Cơ quan {result}";
					}
				}
				else if (control.Id.StartsWith("btnInsDocTitleSaved", StringComparison.OrdinalIgnoreCase))
				{
					if (int.TryParse(control.Id.Substring("btnInsDocTitleSaved".Length), out var result2))
					{
						int num2 = result2 - 1;
						List<DocTitleProfile> docTitles = cachedPersonalization.DocTitles;
						if (docTitles != null && num2 >= 0 && num2 < docTitles.Count)
						{
							string text2 = docTitles[num2].Alias;
							if (string.IsNullOrWhiteSpace(text2))
							{
								text2 = docTitles[num2].DocType;
							}
							return $"{result2}. {text2}";
						}
						return $"{result2}. Tiêu đề {result2}";
					}
				}
				else if (control.Id.StartsWith("btnInsSigSaved", StringComparison.OrdinalIgnoreCase))
				{
					if (int.TryParse(control.Id.Substring("btnInsSigSaved".Length), out var result3))
					{
						int num3 = result3 - 1;
						List<SignerProfile> list2 = ((cachedPersonalization.SignersCustom != null && cachedPersonalization.SignersCustom.Count > 0) ? cachedPersonalization.SignersCustom : ((cachedPersonalization.Signers != null && cachedPersonalization.Signers.Count > 0) ? cachedPersonalization.Signers : cachedPersonalization.SignersAdmin));
						if (list2 != null && num3 >= 0 && num3 < list2.Count)
						{
							string text3 = list2[num3].Alias;
							if (string.IsNullOrWhiteSpace(text3))
							{
								text3 = list2[num3].DisplaySignerName;
							}
							return $"{result3}. {text3}";
						}
						return $"{result3}. Người ký {result3}";
					}
				}
				else if (control.Id.StartsWith("btnInsRecSaved", StringComparison.OrdinalIgnoreCase))
				{
					if (int.TryParse(control.Id.Substring("btnInsRecSaved".Length), out var result4))
					{
						int num4 = result4 - 1;
						List<RecipientProfile> recipients = cachedPersonalization.Recipients;
						if (recipients != null && num4 >= 0 && num4 < recipients.Count)
						{
							string title = recipients[num4].Title;
							return $"{result4}. {title}";
						}
						return $"{result4}. Nơi nhận {result4}";
					}
				}
				else if (control.Id.StartsWith("btnInsMarkSaved", StringComparison.OrdinalIgnoreCase) && int.TryParse(control.Id.Substring("btnInsMarkSaved".Length), out result5))
				{
					int num5 = result5 - 1;
					List<SpecialMarkProfile> specialMarks = cachedPersonalization.SpecialMarks;
					if (specialMarks != null && num5 >= 0 && num5 < specialMarks.Count)
					{
						string text4 = specialMarks[num5].Alias;
						if (string.IsNullOrWhiteSpace(text4))
						{
							text4 = specialMarks[num5].MarkText;
						}
						return $"{result5}. {text4}";
					}
					return $"{result5}. Ký hiệu {result5}";
				}
			}
			catch
			{
			}
			return "Bổ sung thể thức";
		}

		public bool Ribbon_GetFormatBlockVisible(IRibbonControl control)
		{
			try
			{
				if (control == null || string.IsNullOrEmpty(control.Id))
				{
					return false;
				}
				UserPersonalization cachedPersonalization = GetCachedPersonalization();
				int result5;
				if (control.Id.StartsWith("btnInsAdmin", StringComparison.OrdinalIgnoreCase))
				{
					if (int.TryParse(control.Id.Substring("btnInsAdmin".Length), out var result))
					{
						int num = result - 1;
						List<AgencyProfile> list = ((cachedPersonalization.AgenciesCustom != null && cachedPersonalization.AgenciesCustom.Count > 0) ? cachedPersonalization.AgenciesCustom : cachedPersonalization.AgenciesAdmin);
						return list != null && num >= 0 && num < list.Count;
					}
				}
				else if (control.Id.StartsWith("btnInsDocTitleSaved", StringComparison.OrdinalIgnoreCase))
				{
					if (int.TryParse(control.Id.Substring("btnInsDocTitleSaved".Length), out var result2))
					{
						int num2 = result2 - 1;
						List<DocTitleProfile> docTitles = cachedPersonalization.DocTitles;
						return docTitles != null && num2 >= 0 && num2 < docTitles.Count;
					}
				}
				else if (control.Id.StartsWith("btnInsSigSaved", StringComparison.OrdinalIgnoreCase))
				{
					if (int.TryParse(control.Id.Substring("btnInsSigSaved".Length), out var result3))
					{
						int num3 = result3 - 1;
						List<SignerProfile> list2 = ((cachedPersonalization.SignersCustom != null && cachedPersonalization.SignersCustom.Count > 0) ? cachedPersonalization.SignersCustom : ((cachedPersonalization.Signers != null && cachedPersonalization.Signers.Count > 0) ? cachedPersonalization.Signers : cachedPersonalization.SignersAdmin));
						return list2 != null && num3 >= 0 && num3 < list2.Count;
					}
				}
				else if (control.Id.StartsWith("btnInsRecSaved", StringComparison.OrdinalIgnoreCase))
				{
					if (int.TryParse(control.Id.Substring("btnInsRecSaved".Length), out var result4))
					{
						int num4 = result4 - 1;
						List<RecipientProfile> recipients = cachedPersonalization.Recipients;
						return recipients != null && num4 >= 0 && num4 < recipients.Count;
					}
				}
				else if (control.Id.StartsWith("btnInsMarkSaved", StringComparison.OrdinalIgnoreCase) && int.TryParse(control.Id.Substring("btnInsMarkSaved".Length), out result5))
				{
					int num5 = result5 - 1;
					List<SpecialMarkProfile> specialMarks = cachedPersonalization.SpecialMarks;
					return specialMarks != null && num5 >= 0 && num5 < specialMarks.Count;
				}
			}
			catch
			{
			}
			return false;
		}

		public void Ribbon_AuditDocument(IRibbonControl control)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
			{
				return;
			}
			string reportText = WordToolEngine.AuditDocument(doc, _selectedRulePack);
			if (!SuppressDialogs)
			{
				EnsureWpfApplication();
				int commentsCount = 0;
				try
				{
					commentsCount = ((doc.Comments != null) ? doc.Comments.Count : 0);
				}
				catch
				{
				}
				AuditReportDialog.ShowReport(reportText, commentsCount, GetWordHwnd());
			}
		}

		[HandleProcessCorruptedStateExceptions]
		[SecurityCritical]
		public void Ribbon_ConvertOldFontsToUnicode(IRibbonControl control)
		{
			try
			{
				if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
				{
					return;
				}
				using (new ScreenFreezeScope(_wordApp))
				{
					using (new SafeUndoScope(_wordApp, "HNA Văn bản - Chuyển Đổi Phông Chữ"))
					{
						WordToolEngine.ConvertOldFontsToUnicode(doc);
					}
				}
				ShowModernSuccess("Đã chuyển đổi toàn bộ phông chữ sang chuẩn Times New Roman (Unicode) thành công!");
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi chuyển đổi phông chữ: " + ex.Message);
			}
		}

		public void Ribbon_UndoStandardize(IRibbonControl control)
		{
			if (!EnsureActiveDocument(out var doc))
			{
				return;
			}
			try
			{
				Document document = doc;
				object Times = Missing.Value;
				document.Undo(ref Times);
			}
			catch
			{
				ShowModernInfo("Không có thao tác nào để hoàn tác.");
			}
		}

		public void Ribbon_ManualFormatHeader(IRibbonControl control)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
			{
				return;
			}
			try
			{
				_engine.ManualFormatHeader(doc, (RulePackType?)_selectedRulePack, false);
				ShowModernSuccess("Đã chuẩn hóa Khung Tiêu đề & Quốc hiệu thành công!");
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi chuẩn hóa tiêu đề: " + ex.Message);
			}
		}

		public void Ribbon_ManualFormatTitle(IRibbonControl control)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
			{
				return;
			}
			try
			{
				_engine.ManualFormatTitle(doc, (RulePackType?)_selectedRulePack);
				ShowModernSuccess("Đã chuẩn hóa Tên loại văn bản & Trích yếu thành công!");
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi chuẩn hóa tên loại & trích yếu: " + ex.Message);
			}
		}

		[HandleProcessCorruptedStateExceptions]
		[SecurityCritical]
		public void Ribbon_ManualFormatBody(IRibbonControl control)
		{
			try
			{
				if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
				{
					return;
				}
				Selection selection = null;
				try
				{
					selection = _wordApp.Selection;
				}
				catch
				{
				}
				if (selection != null && selection.Type == WdSelectionType.wdSelectionNormal)
				{
					if (RunLongOperationWithNotices("HNA Văn bản - Chuẩn Hóa Vùng Chọn", "Đang chuẩn hóa các đoạn trong vùng chọn...", delegate
					{
						_engine.StandardizeSelection(selection, (RulePackType?)_selectedRulePack, (StandardizeOptions)null);
					}))
					{
						ShowModernSuccess("Đã chuẩn hóa vùng văn bản được chọn thành công!");
					}
					return;
				}
				FormattingResult formattingResult = null;
				if (RunLongOperationWithNotices("HNA Văn bản - Chuẩn Hóa Đoạn Văn", "Đang căn đều 2 lề, thụt lề đầu dòng và chuẩn hóa giãn đoạn...", delegate
				{
					formattingResult = _engine.ManualFormatBody(doc, (RulePackType?)_selectedRulePack);
				}))
				{
					int num = ((formattingResult != null) ? formattingResult.ParagraphsProcessed : 0);
					ShowModernSuccess($"Đã chuẩn hóa Đề mục & Thân bài thành công ({num} đoạn)! Căn đều 2 lề, thụt dòng 1cm.");
				}
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi chuẩn hóa thân bài: " + ex.Message);
			}
		}

		public void Ribbon_ManualFormatSignature(IRibbonControl control)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
			{
				return;
			}
			try
			{
				_engine.ManualFormatSignature(doc, (RulePackType?)_selectedRulePack, false);
				ShowModernSuccess("Đã chuẩn hóa Khung Chữ ký & Nơi nhận thành công!");
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi chuẩn hóa chữ ký & nơi nhận: " + ex.Message);
			}
		}

		public void Ribbon_PageSetup(IRibbonControl control)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
			{
				return;
			}
			try
			{
				WordToolEngine.ApplyPageSetupA4(doc, _selectedRulePack, _selectedPrintLayout);
				string arg = ((_selectedRulePack == RulePackType.HD05_VPTW) ? "Văn bản Đảng (HD 05)" : ((_selectedRulePack == RulePackType.TT68_2023_BQP) ? "Bộ Công an (CAND)" : (_engine.RuleEngine.ActiveProfile?.CustomConfig?.Name ?? "Hành chính Nhà nước (Nghị định 30)")));
				string arg2 = ((_selectedPrintLayout == PrintLayoutMode.TwoSidedMirror) ? "In 2 mặt đối xứng (Mirror Margins lề gáy mặt trước - mặt sau)" : "Gửi file điện tử (1 mặt - Lề đơn phẳng chuẩn)");
				string message = $"Đã chuẩn hóa căn lề trang A4 thành công!\n\n- Quy chuẩn: {arg}\n- Bố cục: {arg2}";
				ShowModernSuccess(message, "HNA Văn bản - Căn Lề Trang A4");
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi khi căn lề trang: " + ex.Message);
			}
		}

		public void Ribbon_OpenPageMarginDialog(IRibbonControl control)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
			{
				return;
			}
			try
			{
				EnsureWpfApplication();
				PageMarginDialog pageMarginDialog = new PageMarginDialog(_selectedRulePack, _selectedPrintLayout);
				pageMarginDialog.OnApplyMarginsFull = delegate(float top, float bot, float left, float right, float hdr, float ftr, bool isLand, bool curSec, bool mirror, float gutter, int gPos, string pSize, float pW, float pH, int scope)
				{
					WordToolEngine.ApplyCustomPageMargins(doc, top, bot, left, right, hdr, ftr, isLand, curSec, mirror, gutter, gPos, pSize, pW, pH);
					_selectedPrintLayout = (mirror ? PrintLayoutMode.TwoSidedMirror : PrintLayoutMode.SingleSided);
					_selectedPrintLayoutIndex = (mirror ? 1 : 0);
					if (_ribbon != null)
					{
						try
						{
							_ribbon.InvalidateControl("ddPrintLayout");
						}
						catch
						{
						}
					}
					if (_taskPaneControl != null && _taskPaneControl.ViewModel != null)
					{
						_taskPaneControl.ViewModel.SelectedPrintLayout = _selectedPrintLayout;
						_taskPaneControl.ViewModel.MarginTopMm = top;
						_taskPaneControl.ViewModel.MarginBottomMm = bot;
						_taskPaneControl.ViewModel.MarginLeftMm = left;
						_taskPaneControl.ViewModel.MarginRightMm = right;
						_taskPaneControl.ViewModel.MarginGutterMm = gutter;
						_taskPaneControl.ViewModel.MarginHeaderMm = hdr;
						_taskPaneControl.ViewModel.MarginFooterMm = ftr;
						_taskPaneControl.ViewModel.SelectedPaperSize = pSize;
						_taskPaneControl.ViewModel.IsOrientationPortrait = !isLand;
					}
					ShowModernSuccess("Đã thiết lập và căn lề trang thành công!", "Chuẩn hoá VB");
				};
				pageMarginDialog.OnApplyMargins = delegate(float top, float bot, float left, float right, float hdr, float ftr, bool isLand, bool curSec, bool mirror)
				{
					WordToolEngine.ApplyCustomPageMargins(doc, top, bot, left, right, hdr, ftr, isLand, curSec, mirror);
					_selectedPrintLayout = (mirror ? PrintLayoutMode.TwoSidedMirror : PrintLayoutMode.SingleSided);
					_selectedPrintLayoutIndex = (mirror ? 1 : 0);
					if (_ribbon != null)
					{
						try
						{
							_ribbon.InvalidateControl("ddPrintLayout");
						}
						catch
						{
						}
					}
					if (_taskPaneControl != null && _taskPaneControl.ViewModel != null)
					{
						_taskPaneControl.ViewModel.SelectedPrintLayout = _selectedPrintLayout;
					}
					ShowModernSuccess("Đã thiết lập và căn lề trang thành công!", "Chuẩn hoá VB");
				};
				IntPtr mainWindowHandle = Process.GetCurrentProcess().MainWindowHandle;
				if (mainWindowHandle != IntPtr.Zero)
				{
					new WindowInteropHelper(pageMarginDialog).Owner = mainWindowHandle;
				}
				pageMarginDialog.ShowDialog();
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi khi mở hộp thoại căn lề trang: " + ex.Message);
			}
		}

		public void Ribbon_InsertLandscapePage(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				WordToolEngine.InsertLandscapePage(_wordApp);
			}
		}

		public void Ribbon_InsertPortraitPage(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				WordToolEngine.InsertPortraitPage(_wordApp);
			}
		}

		public void Ribbon_DeleteBlankPages(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out var doc))
			{
				int num = WordToolEngine.DeleteBlankPages(doc);
				ShowModernInfo((num > 0) ? $"Đã xóa {num} trang/dòng trống thừa vô nghĩa!" : "Không tìm thấy trang trắng thừa nào.");
			}
		}

		public void Ribbon_InsertPageNumbers(IRibbonControl control)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
			{
				return;
			}
			try
			{
				EnsureWpfApplication();
				PageNumberDialog pageNumberDialog = new PageNumberDialog();
				pageNumberDialog.OnApplyPageNumberingFull = delegate(int fromPg, int startNum, bool hideFirst, bool isHdr, bool alignRight)
				{
					WordToolEngine.ApplyCustomPageNumbering(doc, fromPg, startNum, hideFirst, isHdr, 14f, alignRight);
					string message = ((fromPg != 1) ? $"Đã đánh số trang: Bắt đầu từ trang {fromPg} (với số bắt đầu là {startNum}) đến hết văn bản!" : (hideFirst ? "Đã đánh số trang chuẩn Quy định (Căn giữa lề trên, Times New Roman, tự động ẩn trang 1)!" : $"Đã đánh số trang: Từ trang 1 (bắt đầu là số {startNum})!"));
					ShowModernSuccess(message);
				};
				pageNumberDialog.OnApplyPageNumbering = delegate(int fromPg, int startNum, bool hideFirst, bool isHdr)
				{
					WordToolEngine.ApplyCustomPageNumbering(doc, fromPg, startNum, hideFirst, isHdr, 14f);
					string message = ((fromPg != 1) ? $"Đã đánh số trang: Từ trang {fromPg} (bắt đầu là số {startNum}) đến hết văn bản!" : (hideFirst ? "Đã đánh số trang chuẩn Quy định (Căn giữa lề trên, Times New Roman, tự động ẩn trang 1)!" : $"Đã đánh số trang: Từ trang 1 (bắt đầu là số {startNum})!"));
					ShowModernSuccess(message);
				};
				pageNumberDialog.OnRemovePageNumbers = delegate
				{
					WordToolEngine.RemoveAllPageNumbers(doc);
					ShowModernSuccess("Đã xóa sạch toàn bộ số trang trong tài liệu!");
				};
				IntPtr mainWindowHandle = Process.GetCurrentProcess().MainWindowHandle;
				if (mainWindowHandle != IntPtr.Zero)
				{
					new WindowInteropHelper(pageNumberDialog).Owner = mainWindowHandle;
				}
				pageNumberDialog.ShowDialog();
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi khi mở hộp thoại đánh số trang: " + ex.Message);
			}
		}

		public void Ribbon_InsertQuocHieuAuto(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out var doc))
			{
				UserPersonalization userPersonalization = _profileRepo.LoadPersonalization();
				_engine.InsertAgencyHeader(doc, userPersonalization.GetSelectedAgency(), (ProfileModel)null);
			}
		}

		public void Ribbon_InsertQuocHieuCustom(IRibbonControl control)
		{
			Ribbon_InsertQuocHieuAuto(control);
		}

		public void Ribbon_InsertAdminAgency1(IRibbonControl control)
		{
			InsertAdminByIndex(0);
		}

		public void Ribbon_InsertAdminAgency2(IRibbonControl control)
		{
			InsertAdminByIndex(1);
		}

		public void Ribbon_InsertAdminAgency3(IRibbonControl control)
		{
			InsertAdminByIndex(2);
		}

		public void Ribbon_InsertAdminAgency4(IRibbonControl control)
		{
			InsertAdminByIndex(3);
		}

		public void Ribbon_InsertAdminAgency5(IRibbonControl control)
		{
			InsertAdminByIndex(4);
		}

		public void Ribbon_InsertAdminAgency6(IRibbonControl control)
		{
			InsertAdminByIndex(5);
		}

		public void Ribbon_InsertAdminAgency7(IRibbonControl control)
		{
			InsertAdminByIndex(6);
		}

		public void Ribbon_InsertAdminAgency8(IRibbonControl control)
		{
			InsertAdminByIndex(7);
		}

		public void Ribbon_InsertAdminAgency9(IRibbonControl control)
		{
			InsertAdminByIndex(8);
		}

		public void Ribbon_InsertAdminAgency10(IRibbonControl control)
		{
			InsertAdminByIndex(9);
		}

		private void InsertAdminByIndex(int index)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out _tempDoc))
			{
				return;
			}
			UserPersonalization userPersonalization = _profileRepo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			List<AgencyProfile> list = ((userPersonalization.AgenciesCustom != null && userPersonalization.AgenciesCustom.Count > 0) ? userPersonalization.AgenciesCustom : userPersonalization.AgenciesAdmin);
			if (list != null && index >= 0 && index < list.Count)
			{
				AgencyProfile agencyProfile = list[index];
				_engine.UpdatePersonalization(userPersonalization);
				_engine.InsertAgencyHeader(_tempDoc, agencyProfile, (ProfileModel)null);
				return;
			}
			switch (index)
			{
			case 0:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "", "BỘ NỘI VỤ", "Số: .../BNV", "Hà Nội, ngày ... tháng ... năm 20...", false, false);
				break;
			case 1:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "BỘ NỘI VỤ", "CỤC VĂN THƯ VÀ LƯU TRỮ NHÀ NƯỚC", "Số: .../VTLT", "Hà Nội, ngày ... tháng ... năm 20...", false, false);
				break;
			case 2:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "UBND TỈNH...", "SỞ KHOA HỌC VÀ CÔNG NGHỆ", "Số: .../SKHCN", "..., ngày ... tháng ... năm 20...", false, false);
				break;
			case 3:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "UBND TỈNH...", "UBND PHƯỜNG...", "Số: .../UBND", "..., ngày ... tháng ... năm 20...", false, false);
				break;
			case 4:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "UBND TỈNH...", "UBND ĐẶC KHU...", "Số: .../UBND", "..., ngày ... tháng ... năm 20...", false, false);
				break;
			default:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "UBND TỈNH...", "VĂN PHÒNG ỦY BAN NHÂN DÂN", "Số: .../VP", "..., ngày ... tháng ... năm 20...", false, false);
				break;
			}
		}

		public void Ribbon_InsertPartyAgency1(IRibbonControl control)
		{
			InsertPartyByIndex(0);
		}

		public void Ribbon_InsertPartyAgency2(IRibbonControl control)
		{
			InsertPartyByIndex(1);
		}

		public void Ribbon_InsertPartyAgency3(IRibbonControl control)
		{
			InsertPartyByIndex(2);
		}

		public void Ribbon_InsertPartyAgency4(IRibbonControl control)
		{
			InsertPartyByIndex(3);
		}

		private void InsertPartyByIndex(int index)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out _tempDoc))
			{
				return;
			}
			UserPersonalization userPersonalization = _profileRepo.LoadPersonalization();
			if (userPersonalization != null && userPersonalization.AgenciesParty != null && index >= 0 && index < userPersonalization.AgenciesParty.Count)
			{
				AgencyProfile agencyProfile = userPersonalization.AgenciesParty[index].Clone();
				agencyProfile.RulePack = RulePackType.HD05_VPTW;
				agencyProfile.RulePackId = string.Empty;
				_engine.UpdatePersonalization(userPersonalization);
				_engine.InsertAgencyHeader(_tempDoc, agencyProfile, (ProfileModel)null);
				return;
			}
			switch (index)
			{
			case 0:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "TỈNH ỦY...", "ĐẢNG ỦY CÁC CƠ QUAN ĐẢNG TỈNH", "Số     -NQ/DU", "..., ngày ... tháng ... năm 20...", true, false);
				break;
			case 1:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "TỈNH ỦY...", "BAN THƯỜNG VỤ", "Số     -NQ/TU", "..., ngày ... tháng ... năm 20...", true, false);
				break;
			case 2:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "TỈNH ỦY...", "ĐẢNG ỦY XÃ/PHƯỜNG...", "Số     -NQ/DU", "..., ngày ... tháng ... năm 20...", true, false);
				break;
			default:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "ĐẢNG ỦY XÃ/PHƯỜNG...", "CHI BỘ...", "Số     -NQ/CB", "..., ngày ... tháng ... năm 20...", true, false);
				break;
			}
		}

		public void Ribbon_InsertMilitaryAgency1(IRibbonControl control)
		{
			InsertMilByIndex(0);
		}

		public void Ribbon_InsertMilitaryAgency2(IRibbonControl control)
		{
			InsertMilByIndex(1);
		}

		public void Ribbon_InsertMilitaryAgency3(IRibbonControl control)
		{
			InsertMilByIndex(2);
		}

		public void Ribbon_InsertMilitaryAgency4(IRibbonControl control)
		{
			InsertMilByIndex(3);
		}

		public void Ribbon_InsertMilitaryAgency5(IRibbonControl control)
		{
			InsertMilByIndex(4);
		}

		public void Ribbon_InsertMilitaryAgency6(IRibbonControl control)
		{
			InsertMilByIndex(5);
		}

		private void InsertMilByIndex(int index)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out _tempDoc))
			{
				return;
			}
			UserPersonalization userPersonalization = _profileRepo.LoadPersonalization();
			if (userPersonalization != null && userPersonalization.AgenciesMilitary != null && index >= 0 && index < userPersonalization.AgenciesMilitary.Count)
			{
				AgencyProfile agencyProfile = userPersonalization.AgenciesMilitary[index];
				_engine.UpdatePersonalization(userPersonalization);
				_engine.InsertAgencyHeader(_tempDoc, agencyProfile, (ProfileModel)null);
				return;
			}
			switch (index)
			{
			case 0:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "BỘ CÔNG AN", "VĂN PHÒNG BỘ", "Số: .../BCA-V01", "Hà Nội, ngày ... tháng ... năm 20...", false, true);
				break;
			case 1:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "BỘ CÔNG AN", "CỤC CẢNH SÁT HÌNH SỰ", "Số: .../C02", "Hà Nội, ngày ... tháng ... năm 20...", false, true);
				break;
			case 2:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "BỘ CÔNG AN", "CỤC AN NINH ĐỐI NGOẠI", "Số: .../A01", "Hà Nội, ngày ... tháng ... năm 20...", false, true);
				break;
			case 3:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "CÔNG AN THÀNH PHỐ...", "CÔNG AN QUẬN/HUYỆN...", "Số: .../CATP-TM", "..., ngày ... tháng ... năm 20...", false, true);
				break;
			case 4:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "CÔNG AN THÀNH PHỐ...", "PHÒNG CẢNH SÁT GIAO THÔNG", "Số: .../PC08", "..., ngày ... tháng ... năm 20...", false, true);
				break;
			default:
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "CÔNG AN HUYỆN...", "CÔNG AN XÃ/PHƯỜNG...", "Số: .../CAX", "..., ngày ... tháng ... năm 20...", false, true);
				break;
			}
		}

		public void Ribbon_InsertQuocHieuND30(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				UserPersonalization userPersonalization = _profileRepo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
				AgencyProfile selectedAgency = userPersonalization.GetSelectedAgency();
				if (selectedAgency != null && (!string.IsNullOrEmpty(selectedAgency.AgencyName) || !string.IsNullOrEmpty(selectedAgency.ParentAgency)))
				{
					_engine.UpdatePersonalization(userPersonalization);
					_engine.InsertAgencyHeader(_tempDoc, selectedAgency, (ProfileModel)null);
				}
				else
				{
					WordToolEngine.InsertCustomHeader(_wordApp.Selection, "CƠ QUAN CHỦ QUẢN", "TÊN CƠ QUAN BAN HÀNH", "Số: .../...", "..., ngày ... tháng ... năm 20...", false, false);
				}
			}
		}

		public void Ribbon_InsertDangHeader(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "TỈNH ỦY...", "BAN THƯỜNG VỤ", "Số     -NQ/TU", "..., ngày ... tháng ... năm 20...", true, false);
			}
		}

		public void Ribbon_InsertMilitaryHeader(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				WordToolEngine.InsertCustomHeader(_wordApp.Selection, "BỘ CÔNG AN", "VĂN PHÒNG BỘ", "Số: .../BCA-V01", "Hà Nội, ngày ... tháng ... năm 20...", false, true);
			}
		}

		public void Ribbon_InsertPhuLucHeader(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				WordToolEngine.InsertDocTitle(_wordApp.Selection, "Phụ lục I", "Kèm theo Quyết định số: .../... ngày .../.../20...");
			}
		}

		public void Ribbon_InsertBanSaoHeader(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				WordToolEngine.InsertDocTitle(_wordApp.Selection, "SAO Y", "(Bản sao hợp lệ theo Mẫu 3.1 NĐ 30/2020/NĐ-CP)");
			}
		}

		public void Ribbon_InsertPersonalMottoHeader(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				WordToolEngine.InsertPersonalMottoHeader(_wordApp.Selection, (string)null);
			}
		}

		private void InsertDocTitleHelper(string title, string summary)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out _tempDoc))
			{
				return;
			}
			RulePackConfig config = null;
			try
			{
				UserPersonalization userPersonalization = _profileRepo.LoadPersonalization();
				if (userPersonalization != null && userPersonalization.DocTitles != null && userPersonalization.DocTitles.Count > 0)
				{
					DocTitleProfile docTitleProfile = userPersonalization.DocTitles.FirstOrDefault((DocTitleProfile d) => !string.IsNullOrEmpty(d.DocType) && (string.Equals(d.DocType.Trim(), title?.Trim(), StringComparison.OrdinalIgnoreCase) || (title != null && d.Alias != null && d.Alias.IndexOf(title, StringComparison.OrdinalIgnoreCase) >= 0)));
					if (docTitleProfile != null)
					{
						config = userPersonalization.GetTemplateConfig(docTitleProfile.RulePack, docTitleProfile.RulePackId);
						if (!string.IsNullOrEmpty(docTitleProfile.DocType))
						{
							title = docTitleProfile.DocType;
						}
						if (!string.IsNullOrEmpty(docTitleProfile.Subject))
						{
							summary = docTitleProfile.Subject;
						}
					}
				}
			}
			catch
			{
			}
			WordToolEngine.InsertDocTitle(_wordApp.Selection, title, summary, config);
		}

		public void Ribbon_InsertTitleCongVan(IRibbonControl control)
		{
			InsertDocTitleHelper("V/v ...", "Kính gửi: ...");
		}

		public void Ribbon_InsertTitleQuyetDinh(IRibbonControl control)
		{
			InsertDocTitleHelper("QUYẾT ĐỊNH", "Về việc ...");
		}

		public void Ribbon_InsertTitleQuyetDinhQuyChe(IRibbonControl control)
		{
			InsertDocTitleHelper("QUYẾT ĐỊNH", "Ban hành (Phê duyệt) Quy chế ...");
		}

		public void Ribbon_InsertTitleNghiQuyet(IRibbonControl control)
		{
			InsertDocTitleHelper("NGHỊ QUYẾT", "Về việc ...");
		}

		public void Ribbon_InsertTitleToTrinh(IRibbonControl control)
		{
			InsertDocTitleHelper("TỜ TRÌNH", "Về việc ...");
		}

		public void Ribbon_InsertTitleKeHoach(IRibbonControl control)
		{
			InsertDocTitleHelper("KẾ HOẠCH", "Thực hiện ...");
		}

		public void Ribbon_InsertTitleBaoCao(IRibbonControl control)
		{
			InsertDocTitleHelper("BÁO CÁO", "Kết quả ...");
		}

		public void Ribbon_InsertTitleThongBao(IRibbonControl control)
		{
			InsertDocTitleHelper("THÔNG BÁO", "Về việc ...");
		}

		public void Ribbon_InsertTitleBienBan(IRibbonControl control)
		{
			InsertDocTitleHelper("BIÊN BẢN", "Hoạt động ...");
		}

		public void Ribbon_InsertTitleCongDien(IRibbonControl control)
		{
			InsertDocTitleHelper("CÔNG ĐIỆN", "Về việc ...");
		}

		public void Ribbon_InsertTitleGiayMoi(IRibbonControl control)
		{
			InsertDocTitleHelper("GIẤY MỜI", "Dự cuộc họp ...");
		}

		public void Ribbon_InsertTitleGiayGioiThieu(IRibbonControl control)
		{
			InsertDocTitleHelper("GIẤY GIỚI THIỆU", "");
		}

		public void Ribbon_InsertTitleGiayNghiPhep(IRibbonControl control)
		{
			InsertDocTitleHelper("GIẤY NGHỈ PHÉP", "");
		}

		public void Ribbon_InsertSigAuto(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out var doc))
			{
				UserPersonalization userPersonalization = _profileRepo.LoadPersonalization();
				_engine.InsertSignerBlock(doc, userPersonalization.GetSelectedSigner(), userPersonalization.GetSelectedRecipient(), (ProfileModel)null);
			}
		}

		public void Ribbon_InsertSigCustom(IRibbonControl control)
		{
			Ribbon_InsertSigAuto(control);
		}

		public void Ribbon_InsertSigSaved1(IRibbonControl control)
		{
			InsertSavedSigByIndex(0);
		}

		public void Ribbon_InsertSigSaved2(IRibbonControl control)
		{
			InsertSavedSigByIndex(1);
		}

		public void Ribbon_InsertSigSaved3(IRibbonControl control)
		{
			InsertSavedSigByIndex(2);
		}

		public void Ribbon_InsertSigSaved4(IRibbonControl control)
		{
			InsertSavedSigByIndex(3);
		}

		public void Ribbon_InsertSigSaved5(IRibbonControl control)
		{
			InsertSavedSigByIndex(4);
		}

		public void Ribbon_InsertSigSaved6(IRibbonControl control)
		{
			InsertSavedSigByIndex(5);
		}

		public void Ribbon_InsertSigSaved7(IRibbonControl control)
		{
			InsertSavedSigByIndex(6);
		}

		public void Ribbon_InsertSigSaved8(IRibbonControl control)
		{
			InsertSavedSigByIndex(7);
		}

		public void Ribbon_InsertSigSaved9(IRibbonControl control)
		{
			InsertSavedSigByIndex(8);
		}

		public void Ribbon_InsertSigSaved10(IRibbonControl control)
		{
			InsertSavedSigByIndex(9);
		}

		public void Ribbon_InsertSigSaved11(IRibbonControl control)
		{
			InsertSavedSigByIndex(10);
		}

		public void Ribbon_InsertSigSaved12(IRibbonControl control)
		{
			InsertSavedSigByIndex(11);
		}

		private void InsertSavedSigByIndex(int index)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out _tempDoc))
			{
				return;
			}
			UserPersonalization userPersonalization = _profileRepo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			string text = "GIÁM ĐỐC";
			string text2 = "Nguyễn Văn A";
			string text3 = "- Như trên;\n- Lưu: VT.";
			List<SignerProfile> list = ((userPersonalization.SignersCustom != null && userPersonalization.SignersCustom.Count > 0) ? userPersonalization.SignersCustom : ((userPersonalization.Signers != null && userPersonalization.Signers.Count > 0) ? userPersonalization.Signers : userPersonalization.SignersAdmin));
			if (list != null && index >= 0 && index < list.Count)
			{
				SignerProfile signerProfile = list[index];
				string content = ((!string.IsNullOrEmpty(signerProfile.RecipientList)) ? signerProfile.RecipientList : text3);
				_engine.UpdatePersonalization(userPersonalization);
				_engine.InsertSignerBlock(_tempDoc, signerProfile, new RecipientProfile
				{
					Content = content,
					RulePack = signerProfile.RulePack
				}, (ProfileModel)null);
				return;
			}
			switch (index)
			{
			case 0:
				text = "GIÁM ĐỐC";
				text2 = "Nguyễn Văn A";
				break;
			case 1:
				text = "KT. GIÁM ĐỐC\nPHÓ GIÁM ĐỐC";
				text2 = "Trần Văn B";
				break;
			case 2:
				text = "TM. ỦY BAN NHÂN DÂN\nCHỦ TỊCH";
				text2 = "Trần Văn B";
				break;
			case 3:
				text = "KT. CHỦ TỊCH\nPHÓ CHỦ TỊCH";
				text2 = "Nguyễn Văn C";
				break;
			case 4:
				text = "TL. CHỦ TỊCH\nCHÁNH VĂN PHÒNG";
				text2 = "Hoàng Văn E";
				break;
			case 5:
				text = "TUQ. CHỦ TỊCH\nTRƯỞNG PHÒNG";
				text2 = "Lê Văn C";
				break;
			case 6:
				_engine.UpdatePersonalization(userPersonalization);
				_engine.InsertSignerBlock(_tempDoc, new SignerProfile("party_bch", "BCH Đảng", "T/M BAN CHẤP HÀNH", "BÍ THƯ", "Lê Văn C", "", "", RulePackType.HD05_VPTW, text3), new RecipientProfile
				{
					Content = text3,
					RulePack = RulePackType.HD05_VPTW
				}, (ProfileModel)null);
				return;
			case 7:
				_engine.UpdatePersonalization(userPersonalization);
				_engine.InsertSignerBlock(_tempDoc, new SignerProfile("party_btv", "BTV Đảng", "T/M BAN THƯỜNG VỤ", "PHÓ BÍ THƯ", "Nguyễn Văn A", "", "", RulePackType.HD05_VPTW, text3), new RecipientProfile
				{
					Content = text3,
					RulePack = RulePackType.HD05_VPTW
				}, (ProfileModel)null);
				return;
			case 8:
				_engine.UpdatePersonalization(userPersonalization);
				_engine.InsertSignerBlock(_tempDoc, new SignerProfile("party_cb", "Chi bộ", "T/M CHI BỘ", "BÍ THƯ", "Phạm Văn D", "", "", RulePackType.HD05_VPTW, text3), new RecipientProfile
				{
					Content = text3,
					RulePack = RulePackType.HD05_VPTW
				}, (ProfileModel)null);
				return;
			case 9:
				text = "BỘ TRƯỞNG";
				text2 = "Đại tướng Phan Văn Giang";
				break;
			default:
				text = "CHỈ HUY TRƯỞNG";
				text2 = "Đại tá Trần Văn B";
				break;
			}
			WordToolEngine.InsertCustomSignature(_wordApp.Selection, text3, text, text2);
		}

		public void Ribbon_InsertRecSaved1(IRibbonControl control)
		{
			InsertSavedRecByIndex(0);
		}

		public void Ribbon_InsertRecSaved2(IRibbonControl control)
		{
			InsertSavedRecByIndex(1);
		}

		public void Ribbon_InsertRecSaved3(IRibbonControl control)
		{
			InsertSavedRecByIndex(2);
		}

		public void Ribbon_InsertRecSaved4(IRibbonControl control)
		{
			InsertSavedRecByIndex(3);
		}

		public void Ribbon_InsertRecSaved5(IRibbonControl control)
		{
			InsertSavedRecByIndex(4);
		}

		public void Ribbon_InsertRecSaved6(IRibbonControl control)
		{
			InsertSavedRecByIndex(5);
		}

		public void Ribbon_InsertRecSaved7(IRibbonControl control)
		{
			InsertSavedRecByIndex(6);
		}

		public void Ribbon_InsertRecSaved8(IRibbonControl control)
		{
			InsertSavedRecByIndex(7);
		}

		private void InsertSavedRecByIndex(int index)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out _tempDoc))
			{
				return;
			}
			UserPersonalization userPersonalization = _profileRepo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			string text = "- Như trên;\n- Lưu: VT.";
			if (userPersonalization.Recipients != null && index >= 0 && index < userPersonalization.Recipients.Count)
			{
				text = userPersonalization.Recipients[index].Content;
			}
			else
			{
				switch (index)
				{
				case 0:
					text = "- Như Điều ...;\n- Thủ tướng, các Phó Thủ tướng Chính phủ;\n- Lưu: VT, PC.";
					break;
				case 1:
					text = "- Như kính gửi;\n- Giám đốc, các Phó Giám đốc;\n- Lưu: VT, TH.";
					break;
				case 2:
					text = "- Như Điều 3;\n- Thường trực Tỉnh ủy, HĐND tỉnh, UBND tỉnh;\n- Lưu: VT, TCCB.";
					break;
				case 3:
					text = "- Đảng ủy cấp trên (để b/c);\n- Các đồng chí đảng viên trong Chi bộ;\n- Lưu: Chi bộ.";
					break;
				default:
					text = "- Như Điều ...;\n- Thủ trưởng Bộ Công an (để b/c);\n- Lưu: VT, ...;";
					break;
				}
			}
			Selection selection = _wordApp.Selection;
			if (selection != null)
			{
				selection.Range.Text = "Nơi nhận:\r\n" + text + "\r\n";
			}
		}

		public void Ribbon_InsertDocTitleSaved1(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(0);
		}

		public void Ribbon_InsertDocTitleSaved2(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(1);
		}

		public void Ribbon_InsertDocTitleSaved3(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(2);
		}

		public void Ribbon_InsertDocTitleSaved4(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(3);
		}

		public void Ribbon_InsertDocTitleSaved5(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(4);
		}

		public void Ribbon_InsertDocTitleSaved6(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(5);
		}

		public void Ribbon_InsertDocTitleSaved7(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(6);
		}

		public void Ribbon_InsertDocTitleSaved8(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(7);
		}

		public void Ribbon_InsertDocTitleSaved9(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(8);
		}

		public void Ribbon_InsertDocTitleSaved10(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(9);
		}

		public void Ribbon_InsertDocTitleSaved11(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(10);
		}

		public void Ribbon_InsertDocTitleSaved12(IRibbonControl control)
		{
			InsertSavedDocTitleByIndex(11);
		}

		private void InsertSavedDocTitleByIndex(int index)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				UserPersonalization userPersonalization = _profileRepo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
				if (userPersonalization.DocTitles != null && index >= 0 && index < userPersonalization.DocTitles.Count)
				{
					DocTitleProfile docTitleProfile = userPersonalization.DocTitles[index];
					WordToolEngine.InsertDocTitle(_wordApp.Selection, docTitleProfile.DocType ?? "CÔNG VĂN", docTitleProfile.Subject ?? "", userPersonalization.GetTemplateConfig(docTitleProfile.RulePack, docTitleProfile.RulePackId));
				}
			}
		}

		public void Ribbon_InsertMarkSaved1(IRibbonControl control)
		{
			InsertSavedMarkByIndex(0);
		}

		public void Ribbon_InsertMarkSaved2(IRibbonControl control)
		{
			InsertSavedMarkByIndex(1);
		}

		public void Ribbon_InsertMarkSaved3(IRibbonControl control)
		{
			InsertSavedMarkByIndex(2);
		}

		public void Ribbon_InsertMarkSaved4(IRibbonControl control)
		{
			InsertSavedMarkByIndex(3);
		}

		public void Ribbon_InsertMarkSaved5(IRibbonControl control)
		{
			InsertSavedMarkByIndex(4);
		}

		public void Ribbon_InsertMarkSaved6(IRibbonControl control)
		{
			InsertSavedMarkByIndex(5);
		}

		public void Ribbon_InsertMarkSaved7(IRibbonControl control)
		{
			InsertSavedMarkByIndex(6);
		}

		public void Ribbon_InsertMarkSaved8(IRibbonControl control)
		{
			InsertSavedMarkByIndex(7);
		}

		private void InsertSavedMarkByIndex(int index)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				UserPersonalization userPersonalization = _profileRepo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
				if (userPersonalization.SpecialMarks != null && index >= 0 && index < userPersonalization.SpecialMarks.Count)
				{
					SpecialMarkProfile specialMarkProfile = userPersonalization.SpecialMarks[index];
					WordToolEngine.InsertCalloutBox(_wordApp, specialMarkProfile.MarkText ?? "MẬT", specialMarkProfile.IsRed, 45f, 9f);
				}
			}
		}

		private void InsertStandardSigHelper(string recipients, string title, string name)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				WordToolEngine.InsertCustomSignature(_wordApp.Selection, recipients, title, name);
			}
		}

		public void Ribbon_InsertSigChiBo(IRibbonControl control)
		{
			InsertStandardSigHelper("- Đảng ủy phường (b/c);\n- Lưu: Chi bộ.", "T/M CHI BỘ\r\nBÍ THƯ", "Nguyễn Văn A");
		}

		public void Ribbon_InsertSigChiBoPho(IRibbonControl control)
		{
			InsertStandardSigHelper("- Đảng ủy phường (b/c);\n- Lưu: Chi bộ.", "T/M CHI BỘ\r\nPHÓ BÍ THƯ", "Trần Văn B");
		}

		public void Ribbon_InsertSigDangUyXa(IRibbonControl control)
		{
			InsertStandardSigHelper("- Như kính gửi;\n- Lưu: VP.", "TM. BAN CHẤP HÀNH\r\nBÍ THƯ", "Nguyễn Văn A");
		}

		public void Ribbon_InsertSigBTV(IRibbonControl control)
		{
			InsertStandardSigHelper("- Thường trực Tỉnh ủy;\n- Lưu: VP.", "TM. BAN THƯỜNG VỤ\r\nPHÓ BÍ THƯ", "Nguyễn Văn B");
		}

		public void Ribbon_InsertSigBCH(IRibbonControl control)
		{
			InsertStandardSigHelper("- Ban Thường vụ;\n- Lưu: VP.", "TM. BAN CHẤP HÀNH\r\nBÍ THƯ", "Nguyễn Văn A");
		}

		public void Ribbon_InsertSigUBNDXa(IRibbonControl control)
		{
			InsertStandardSigHelper("- Như trên;\n- Lưu: VT.", "TM. ỦY BAN NHÂN DÂN\r\nCHỦ TỊCH", "Trần Văn B");
		}

		public void Ribbon_InsertSigUBND(IRibbonControl control)
		{
			InsertStandardSigHelper("- Thường trực Tỉnh ủy, HĐND tỉnh;\n- Lưu: VT, TH.", "TM. ỦY BAN NHÂN DÂN\r\nCHỦ TỊCH", "Nguyễn Văn A");
		}

		public void Ribbon_InsertSigThuTruong(IRibbonControl control)
		{
			InsertStandardSigHelper("- Như trên;\n- Lưu: VT.", "GIÁM ĐỐC", "Nguyễn Văn A");
		}

		public void Ribbon_InsertSigKT(IRibbonControl control)
		{
			InsertStandardSigHelper("- Như trên;\n- Lưu: VT.", "KT. CHỦ TỊCH\r\nPHÓ CHỦ TỊCH", "Nguyễn Văn C");
		}

		public void Ribbon_InsertSigTL(IRibbonControl control)
		{
			InsertStandardSigHelper("- Như trên;\n- Lưu: VT.", "TL. CHỦ TỊCH\r\nCHÁNH VĂN PHÒNG", "Trần Văn D");
		}

		public void Ribbon_InsertSigTUQ(IRibbonControl control)
		{
			InsertStandardSigHelper("- Như trên;\n- Lưu: VT.", "TUQ. CHỦ TỊCH\r\nTRƯỞNG PHÒNG", "Lê Văn E");
		}

		public void Ribbon_InsertSigQuyen(IRibbonControl control)
		{
			InsertStandardSigHelper("- Như trên;\n- Lưu: VT.", "Q. CHỦ TỊCH", "Nguyễn Văn F");
		}

		private void InsertCalloutHelper(string text, bool isRed, float width = 36f, float height = 8.5f)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out _tempDoc))
			{
				return;
			}
			try
			{
				UserPersonalization userPersonalization = _profileRepo.LoadPersonalization();
				if (userPersonalization != null && userPersonalization.SpecialMarks != null && userPersonalization.SpecialMarks.Count > 0)
				{
					SpecialMarkProfile specialMarkProfile = userPersonalization.SpecialMarks.FirstOrDefault((SpecialMarkProfile m) => !string.IsNullOrEmpty(m.MarkText) && (string.Equals(m.MarkText.Trim(), text?.Trim(), StringComparison.OrdinalIgnoreCase) || (text != null && m.Alias != null && m.Alias.IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0)));
					if (specialMarkProfile != null)
					{
						if (!string.IsNullOrEmpty(specialMarkProfile.MarkText))
						{
							text = specialMarkProfile.MarkText;
						}
						isRed = specialMarkProfile.IsRed;
					}
				}
			}
			catch
			{
			}
			WordToolEngine.InsertCalloutBox(_wordApp, text, isRed, width, height);
		}

		public void Ribbon_InsertDoKhanHoaToc(IRibbonControl control)
		{
			InsertCalloutHelper("HỎA TỐC", isRed: true);
		}

		public void Ribbon_InsertDoKhanThuongKhan(IRibbonControl control)
		{
			InsertCalloutHelper("THƯỢNG KHẨN", isRed: true);
		}

		public void Ribbon_InsertDoKhanKhan(IRibbonControl control)
		{
			InsertCalloutHelper("KHẨN", isRed: true);
		}

		public void Ribbon_InsertDoMatMat(IRibbonControl control)
		{
			InsertCalloutHelper("MẬT", isRed: true);
		}

		public void Ribbon_InsertDoMatToiMat(IRibbonControl control)
		{
			InsertCalloutHelper("TỐI MẬT", isRed: true);
		}

		public void Ribbon_InsertDoMatTuyetMat(IRibbonControl control)
		{
			InsertCalloutHelper("TUYỆT MẬT", isRed: true);
		}

		public void Ribbon_InsertPhamViLuuHanh(IRibbonControl control)
		{
			InsertCalloutHelper("LƯU HÀNH NỘI BỘ", isRed: false, 52f);
		}

		public void Ribbon_InsertPhamViXemXongTraLai(IRibbonControl control)
		{
			InsertCalloutHelper("XEM XONG TRẢ LẠI", isRed: false, 52f);
		}

		public void Ribbon_InsertFooterAgencyInfo(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out var doc))
			{
				WordToolEngine.InsertFooterAgencyInfo(doc, _wordApp.Selection, (string)null);
			}
		}

		public void Ribbon_CleanSpaces(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out var doc))
			{
				WordToolEngine.CleanSpacingErrors(doc, _wordApp.Selection, (Action<int, string>)null);
				ShowModernSuccess("Đã làm sạch khoảng trắng lỗi và dấu cách bất hợp lý thành công!");
			}
		}

		public void Ribbon_RemoveToneSelection(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out _tempDoc))
			{
				Selection selection = _wordApp.Selection;
				if (selection == null || selection.Type != WdSelectionType.wdSelectionNormal)
				{
					ShowModernInfo("Vui lòng bôi đen đoạn văn bản cần bỏ dấu tiếng Việt!");
				}
				else
				{
					WordToolEngine.RemoveToneSelection(selection);
				}
			}
		}

		public void Ribbon_FixToneMarks(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out var doc))
			{
				WordToolEngine.StandardizeToneMarks(doc, (Action<int, string>)null);
				ShowModernSuccess("Đã chuẩn hóa dấu thanh toàn văn bản sang kiểu mới (hòa, tòa, thủy, ủy, hoàn, quản, Quý...) thành công!");
			}
		}

		public void Ribbon_FixToneMarksOld(IRibbonControl control)
		{
			if (EnsureLicenseActive() && EnsureActiveDocument(out var doc))
			{
				WordToolEngine.ConvertToTraditionalToneMarks(doc);
				ShowModernSuccess("Đã chuyển đổi dấu thanh toàn văn bản sang kiểu cũ (hoà, toà, thuỷ, uỷ, hoàn, quản, Quý...) thành công!");
			}
		}

		private void OpenTemplateHelper(string templateFileName)
		{
			string message = default(string);
			if (EnsureLicenseActive() && !WordToolEngine.OpenTemplate(_wordApp, templateFileName, out message))
			{
				ShowModernWarning(message);
			}
		}

		public void Ribbon_InsertTplCongVan(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Cong_van_hanh_chinh.docx");
		}

		public void Ribbon_InsertTplQuyetDinh(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Quyet_dinh.docx");
		}

		public void Ribbon_InsertTplQuyetDinhQuyChe(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Quyet_dinh_quy_che.docx");
		}

		public void Ribbon_InsertTplNghiQuyetCaBiet(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Nghi_quyet_ca_biet.docx");
		}

		public void Ribbon_InsertTplChiThi(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Chi_thi.docx");
		}

		public void Ribbon_InsertTplHuongDan(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Huong_dan.docx");
		}

		public void Ribbon_InsertTplQuyDinh(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Quy_dinh.docx");
		}

		public void Ribbon_InsertTplDeAn(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_De_an.docx");
		}

		public void Ribbon_InsertTplToTrinh(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_To_trinh.docx");
		}

		public void Ribbon_InsertTplKeHoach(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Ke_hoach.docx");
		}

		public void Ribbon_InsertTplBaoCao(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Bao_cao.docx");
		}

		public void Ribbon_InsertTplThongBao(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Thong_bao.docx");
		}

		public void Ribbon_InsertTplBienBan(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Bien_ban.docx");
		}

		public void Ribbon_InsertTplCongDien(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Cong_dien.docx");
		}

		public void Ribbon_InsertTplGiayMoi(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Giay_moi.docx");
		}

		public void Ribbon_InsertTplGiayGioiThieu(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Giay_gioi_thieu.docx");
		}

		public void Ribbon_InsertTplGiayNghiPhep(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Giay_nghi_phep.docx");
		}

		public void Ribbon_InsertTplGiayUyQuyen(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Giay_uy_quyen.docx");
		}

		public void Ribbon_InsertTplPhieuChuyen(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Phieu_chuyen.docx");
		}

		public void Ribbon_InsertTplPhuLuc(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Phu_luc_van_ban.docx");
		}

		public void Ribbon_InsertTplBanSao(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Ban_sao_van_ban.docx");
		}

		public void Ribbon_InsertTplXaCV(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Hanh_chinh_Xa_Phuong_Cong_van.docx");
		}

		public void Ribbon_InsertTplXaQD(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Hanh_chinh_Xa_Phuong_Quyet_dinh.docx");
		}

		public void Ribbon_InsertTplXaTT(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Hanh_chinh_Xa_Phuong_To_trinh.docx");
		}

		public void Ribbon_InsertTplXaBC(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Hanh_chinh_Xa_Phuong_Bao_cao.docx");
		}

		public void Ribbon_InsertTplXaKH(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Hanh_chinh_Xa_Phuong_Ke_hoach.docx");
		}

		public void Ribbon_InsertTplXaTB(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Hanh_chinh_Xa_Phuong_Thong_bao.docx");
		}

		public void Ribbon_InsertTplXaBB(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Hanh_chinh_Xa_Phuong_Bien_ban.docx");
		}

		public void Ribbon_InsertTplXaGM(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Hanh_chinh_Xa_Phuong_Giay_moi.docx");
		}

		public void Ribbon_InsertTplXaGGT(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Hanh_chinh_Xa_Phuong_Giay_gioi_thieu.docx");
		}

		public void Ribbon_InsertTplDangNQ(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Nghi_quyet.docx");
		}

		public void Ribbon_InsertTplDangQD(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Quyet_dinh.docx");
		}

		public void Ribbon_InsertTplDangCT(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Chi_thi.docx");
		}

		public void Ribbon_InsertTplDangKL(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Ket_luan.docx");
		}

		public void Ribbon_InsertTplDangQDi(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Quy_dinh.docx");
		}

		public void Ribbon_InsertTplDangCTr(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Chuong_trinh.docx");
		}

		public void Ribbon_InsertTplDangKH(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Ke_hoach.docx");
		}

		public void Ribbon_InsertTplDangBC(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Bao_cao.docx");
		}

		public void Ribbon_InsertTplDangTB(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Thong_bao.docx");
		}

		public void Ribbon_InsertTplDangTTr(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_To_trinh.docx");
		}

		public void Ribbon_InsertTplDangTT(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Thong_tri.docx");
		}

		public void Ribbon_InsertTplDangCV(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Cong_van.docx");
		}

		public void Ribbon_InsertTplDangBB(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Bien_ban.docx");
		}

		public void Ribbon_InsertTplDangGM(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Giay_moi.docx");
		}

		public void Ribbon_InsertTplDangGGT(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Giay_gioi_thieu.docx");
		}

		public void Ribbon_InsertTplDangPhuLuc(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Phu_luc.docx");
		}

		public void Ribbon_InsertTplDangBanSao(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Ban_sao.docx");
		}

		public void Ribbon_InsertTplChiBoNQ(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Chi_bo_Nghi_quyet.docx");
		}

		public void Ribbon_InsertTplChiBoBC(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Chi_bo_Bao_cao.docx");
		}

		public void Ribbon_InsertTplChiBoKH(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Chi_bo_Ke_hoach.docx");
		}

		public void Ribbon_InsertTplChiBoBB(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Chi_bo_Bien_ban_sinh_hoat.docx");
		}

		public void Ribbon_InsertTplChiBoCV(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Dang_Chi_bo_Cong_van.docx");
		}

		public void Ribbon_InsertTplVBHN(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Van_ban_hop_nhat_VBHN.docx");
		}

		public void Ribbon_InsertTplGiaoAn5512(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Giao_an_KHBD_5512.docx");
		}

		public void Ribbon_InsertTplDonNghiPhep(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Don_xin_nghi_phep.docx");
		}

		public void Ribbon_InsertTplDonDeNghi(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Don_de_nghi.docx");
		}

		public void Ribbon_InsertTplDonKhieuNai(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Don_khieu_nai.docx");
		}

		public void Ribbon_InsertTplDonKienNghi(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Don_kien_nghi_phan_anh.docx");
		}

		public void Ribbon_InsertTplDonToCao(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Don_to_cao.docx");
		}

		public void Ribbon_InsertTplBanTuongTrinh(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Ban_tuong_trinh.docx");
		}

		public void Ribbon_InsertTplBanCamKet(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Ban_cam_ket.docx");
		}

		public void Ribbon_InsertTplGiayUyQuyenCaNhan(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Giay_uy_quyen_ca_nhan.docx");
		}

		public void Ribbon_InsertTplDonXinThoiViec(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Don_xin_thoi_viec.docx");
		}

		public void Ribbon_InsertTplDonTuChung(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_Don_tu_chung.docx");
		}

		public void Ribbon_InsertTplCAND_CV(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Cong_van.docx");
		}

		public void Ribbon_InsertTplCAND_QD(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Quyet_dinh.docx");
		}

		public void Ribbon_InsertTplCAND_QDQC(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Quyet_dinh_quy_che.docx");
		}

		public void Ribbon_InsertTplCAND_KH(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Ke_hoach.docx");
		}

		public void Ribbon_InsertTplCAND_BC(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Bao_cao.docx");
		}

		public void Ribbon_InsertTplCAND_TB(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Thong_bao.docx");
		}

		public void Ribbon_InsertTplCAND_TT(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_To_trinh.docx");
		}

		public void Ribbon_InsertTplCAND_BB(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Bien_ban.docx");
		}

		public void Ribbon_InsertTplCAND_ML(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Menh_lenh.docx");
		}

		public void Ribbon_InsertTplCAND_CD(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Cong_dien.docx");
		}

		public void Ribbon_InsertTplCAND_GM(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Giay_moi.docx");
		}

		public void Ribbon_InsertTplCAND_GGT(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Giay_gioi_thieu.docx");
		}

		public void Ribbon_InsertTplCAND_GNP(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Giay_nghi_phep.docx");
		}

		public void Ribbon_InsertTplCAND_PC(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Phieu_chuyen.docx");
		}

		public void Ribbon_InsertTplCAND_BS(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Ban_sao.docx");
		}

		public void Ribbon_InsertTplCAND_PL(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Phu_luc.docx");
		}

		public void Ribbon_InsertTplCAND_CAQ(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Cong_an_Quan_Huyen.docx");
		}

		public void Ribbon_InsertTplCAND_CAP(IRibbonControl control)
		{
			OpenTemplateHelper("Mau_CAND_Cong_an_Xa_Phuong.docx");
		}

		private void ScheduleFormatBlockManagerDialog(int sectionIndex = 0)
		{
			if (_isPersonalizationDialogOpen)
			{
				return;
			}
			try
			{
				if (_deferredPersonalizationTimer != null)
				{
					try
					{
						_deferredPersonalizationTimer.Stop();
						_deferredPersonalizationTimer.Dispose();
					}
					catch
					{
					}
					_deferredPersonalizationTimer = null;
				}
				Timer timer = new Timer
				{
					Interval = 50
				};
				_deferredPersonalizationTimer = timer;
				timer.Tick += delegate
				{
					try
					{
						timer.Stop();
						timer.Dispose();
					}
					catch
					{
					}
					if (_deferredPersonalizationTimer == timer)
					{
						_deferredPersonalizationTimer = null;
					}
					ShowFormatBlockManagerDialog(sectionIndex);
				};
				timer.Start();
			}
			catch
			{
				ShowFormatBlockManagerDialog(sectionIndex);
			}
		}

		public void Ribbon_OpenFormatBlockManager(IRibbonControl control)
		{
			ScheduleFormatBlockManagerDialog();
		}

		public void Ribbon_QuickAddFormatBlock(IRibbonControl control)
		{
			ScheduleFormatBlockManagerDialog();
		}

		public void Ribbon_OpenPersonalize(IRibbonControl control)
		{
			ScheduleFormatBlockManagerDialog();
		}

		public void Ribbon_ShowFeedback(IRibbonControl control)
		{
			ShowFeedbackDialog();
		}

		public void ShowFeedbackDialog()
		{
			try
			{
				EnsureWpfApplication();
				AboutAppDialog.ShowAbout(GetWordHwnd());
			}
			catch (Exception ex)
			{
				Trace.WriteLine("ShowFeedbackDialog Error: " + ex.Message);
			}
		}

		public void Ribbon_ShowHnaVBInfo(IRibbonControl control)
		{
			ShowLicenseDialog();
		}

		public void Ribbon_OpenUserGuidePdf(IRibbonControl control)
		{
			try
			{
				EnsureWpfApplication();
				UserGuideHelper.OpenUserGuidePdf(GetWordHwnd());
			}
			catch (Exception ex)
			{
				Trace.WriteLine("Ribbon_OpenUserGuidePdf Error: " + ex.Message);
			}
		}

		public void ShowPersonalizationDialog()
		{
			ShowFormatBlockManagerDialog();
		}

		public void ShowFormatBlockManagerDialog(int sectionIndex = 0)
		{
			if (_isPersonalizationDialogOpen)
			{
				return;
			}
			_isPersonalizationDialogOpen = true;
			try
			{
				EnsureWpfApplication();
				PersonalizationViewModel personalizationViewModel = new PersonalizationViewModel();
				if (sectionIndex >= 0 && sectionIndex <= 5)
				{
					personalizationViewModel.SelectedSectionIndex = sectionIndex;
				}
				PersonalizationDialog personalizationDialog = new PersonalizationDialog(personalizationViewModel);
				IntPtr wordHwnd = GetWordHwnd();
				if (wordHwnd != IntPtr.Zero && IsWindow(wordHwnd))
				{
					try
					{
						new WindowInteropHelper(personalizationDialog).Owner = wordHwnd;
						personalizationDialog.WindowStartupLocation = WindowStartupLocation.CenterOwner;
					}
					catch
					{
					}
				}
				personalizationDialog.ShowDialog();
			}
			catch (Exception ex)
			{
				try
				{
					string text = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "HnaVB");
					if (!Directory.Exists(text))
					{
						Directory.CreateDirectory(text);
					}
					File.AppendAllText(Path.Combine(text, "hnavb_debug.log"), $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] [ShowFormatBlockManagerDialog] {ex}\r\n");
				}
				catch
				{
				}
				ShowModernError("Không thể mở giao diện Cài đặt: " + ex.Message);
			}
			finally
			{
				_isPersonalizationDialogOpen = false;
				RefreshPersonalizationState();
			}
		}

		public void ShowLicenseDialog()
		{
			try
			{
				EnsureWpfApplication();
				AboutAppDialog.ShowAbout(GetWordHwnd());
			}
			catch (Exception)
			{
				ShowModernInfo("HNA Văn bản 1.1.6\n\nHNA Soft - Nguyễn Hoài Nam\nZalo/Số ĐT: 0972.173.064", "Thông tin phần mềm");
			}
		}

		private string GetSelectedWordText()
		{
			try
			{
				if (_wordApp != null && _wordApp.Selection != null)
				{
					string text = _wordApp.Selection.Text;
					if (!string.IsNullOrWhiteSpace(text) && text.Length < 100)
					{
						return text.Trim();
					}
				}
			}
			catch
			{
			}
			return null;
		}

		public void ShowSpellCheckDialog()
		{
			OpenChinhtaAITaskPane(autoScan: true);
		}

		public void OpenChinhtaAITaskPane(bool autoScan, bool forceUltra = false)
		{
			try
			{
				TaskPaneControl taskPaneControl = (EnsureTaskPane(makeVisible: true)?.ContentControl as TaskPaneControl) ?? _taskPaneControl;
				if (taskPaneControl?.ViewModel == null || taskPaneControl.View == null)
				{
					throw new InvalidOperationException("Không thể nạp nội dung panel Chính tả AI. Kiểm tra đăng ký HNA Văn bản và nhật ký hnavb_debug.log.");
				}
				_taskPaneControl = taskPaneControl;
				taskPaneControl.ViewModel.SelectedTabIndex = 1;
				if (forceUltra)
				{
					taskPaneControl.ViewModel.ChinhtaScanMode = "ultra";
				}
				if (autoScan)
				{
					taskPaneControl.ViewModel.AutoStartChinhtaScan(forceUltra);
				}
			}
			catch (Exception ex)
			{
				ShowModernError("Không thể mở Chính tả AI: " + ex.Message);
			}
		}

		public void Ribbon_OpenSpellCheck(IRibbonControl control)
		{
			ShowSpellCheckDialog();
		}

		public void Ribbon_OpenSpellCheckUltra(IRibbonControl control)
		{
			OpenChinhtaAITaskPane(autoScan: true, forceUltra: true);
		}

		public void Ribbon_SpellAddWord(IRibbonControl control)
		{
			try
			{
				EnsureWpfApplication();
				ChinhtaAIService.ShowAddWord(GetSelectedWordText(), GetWordHwnd());
				ChinhtaWorkerClient.Instance.ReloadDictionaries();
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi thêm từ đúng: " + ex.Message);
			}
		}

		public void Ribbon_SpellAddWrongWord(IRibbonControl control)
		{
			try
			{
				EnsureWpfApplication();
				ChinhtaAIService.ShowAddWrongWord(GetSelectedWordText(), GetWordHwnd());
				ChinhtaWorkerClient.Instance.ReloadDictionaries();
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi thêm từ sai: " + ex.Message);
			}
		}

		public void Ribbon_SpellViewDict(IRibbonControl control)
		{
			try
			{
				EnsureWpfApplication();
				ChinhtaAIService.ShowViewDictionary(GetWordHwnd());
				ChinhtaWorkerClient.Instance.ReloadDictionaries();
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi quản lý từ điển: " + ex.Message);
			}
		}

		public void Ribbon_SpellSettings(IRibbonControl control)
		{
			Ribbon_SpellViewDict(control);
		}

		public void Ribbon_SpellAbout(IRibbonControl control)
		{
		}

		[HandleProcessCorruptedStateExceptions]
		[SecurityCritical]
		public void Ribbon_StandardizeFontAndPunctuation(IRibbonControl control)
		{
			try
			{
				if (EnsureLicenseActive() && EnsureActiveDocument(out var doc))
				{
					Selection selection = null;
					try
					{
						selection = _wordApp?.Selection;
					}
					catch
					{
					}
					WordToolEngine.StandardizeFontAndPunctuation(doc, selection, (Action<int, string>)null);
					ShowModernSuccess("Đã hoàn tất chuẩn hóa phông chữ, khoảng cách và dấu câu từ thành công!\n\n• Đồng nhất phông chữ Times New Roman (Unicode).\n• Làm sạch khoảng trắng thừa (bảo toàn khoảng trống ngày tháng năm và số văn bản).\n• Chuẩn hóa dấu câu và chuyển đổi ngoặc kép thông minh (“...”).\n• In nghiêng nội dung trong ngoặc đơn (...) và ngoặc kép (“...”).\n• Chuẩn hóa dấu thanh tiếng Việt theo chuẩn mới (hòa, tòa, thủy, ủy...).", "HNA Văn bản - Chuẩn Hóa Font & Dấu Câu Từ");
				}
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi trong quá trình chuẩn hóa: " + ex.Message);
			}
		}

		[HandleProcessCorruptedStateExceptions]
		[SecurityCritical]
		public void Ribbon_StandardizeAIText(IRibbonControl control)
		{
			try
			{
				if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
				{
					return;
				}
				Selection selection = null;
				try
				{
					selection = _wordApp?.Selection;
				}
				catch
				{
				}
				bool num = selection != null && selection.Type == WdSelectionType.wdSelectionNormal && selection.Start != selection.End && selection.Range != null && selection.Range.Characters.Count > 1;
				Range range = null;
				if (num)
				{
					range = selection.Range;
				}
				else
				{
					if (!ShowModernConfirm("Bạn chưa bôi đen (chọn) đoạn văn bản nào.\n\n• Bấm 'Chuẩn Hóa Toàn Văn' để chuẩn hóa TOÀN BỘ tài liệu.\n• Bấm 'Hủy Để Bôi Đen' để quay lại và bôi đen đoạn văn bản cụ thể do AI tạo cần xử lý.", "HNA Văn bản - Chuẩn Hóa Văn Bản AI", "Chuẩn Hóa Toàn Văn", "Hủy Để Bôi Đen"))
					{
						return;
					}
					range = doc.Content;
				}
				WordToolEngine.StandardizeAIText(doc, range, (Action<int, string>)null);
				ShowModernSuccess("Đã hoàn tất chuẩn hóa văn bản do AI tạo thành công!\n\n• Đổi phông chữ sang Times New Roman (giữ nguyên cỡ chữ).\n• Căn đều 2 bên các đoạn văn bản (giữ nguyên các đoạn căn giữa và bảng biểu).\n• Chuẩn hóa danh sách gạch đầu dòng (bullets) theo chuẩn Việt Nam:\n   - Cấp cha: Dấu gạch đầu dòng (-)\n   - Cấp con: Dấu cộng (+)\n• Xóa bỏ các dòng trắng thừa (bảo toàn nguyên vẹn dòng trống vùng ký tên).\n• Làm sạch khoảng trắng liên tục (bảo toàn khoảng trống sau ngày, tháng, năm).\n• Chuẩn hóa dấu câu và chuyển đổi ngoặc kép thông minh (“...”).\n• Loại bỏ các ký tự dấu sao (*) markdown của AI.\n• In nghiêng nội dung trong ngoặc đơn (...) và ngoặc kép (“...”).", "HNA Văn bản - Chuẩn Hóa Văn Bản AI");
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi trong quá trình chuẩn hóa văn bản AI: " + ex.Message);
			}
		}

		public void Ribbon_GenerateQrCode(IRibbonControl control)
		{
			try
			{
				if (!EnsureLicenseActive() || !EnsureActiveDocument(out var _))
				{
					return;
				}
				EnsureWpfApplication();
				string initialText = "";
				try
				{
					Selection selection = _wordApp?.Selection;
					if (selection != null && !string.IsNullOrEmpty(selection.Text))
					{
						initialText = selection.Text.Replace("\r", " ").Replace("\n", " ").Replace("\a", "")
							.Replace("\v", " ")
							.Trim();
					}
				}
				catch
				{
				}
				QrCodeDialog qrCodeDialog = new QrCodeDialog(initialText, delegate(Bitmap bitmap, float sizeCm)
				{
					try
					{
						Selection selection2 = _wordApp?.Selection;
						if (selection2 != null)
						{
							WordToolEngine.InsertQrCodeImage(selection2, bitmap, sizeCm);
						}
					}
					catch (Exception ex2)
					{
						ShowModernError("Lỗi chèn mã QR vào văn bản Word: " + ex2.Message);
					}
				});
				IntPtr mainWindowHandle = Process.GetCurrentProcess().MainWindowHandle;
				if (mainWindowHandle != IntPtr.Zero)
				{
					new WindowInteropHelper(qrCodeDialog).Owner = mainWindowHandle;
				}
				qrCodeDialog.ShowDialog();
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi khởi chạy công cụ tạo mã QR: " + ex.Message);
			}
		}

		public void Ribbon_NumberToVndWords(IRibbonControl control)
		{
			if (!EnsureLicenseActive() || !EnsureActiveDocument(out var _))
			{
				return;
			}
			Selection comObj = null;
			try
			{
				comObj = _wordApp.Selection;
			}
			catch
			{
			}
			if (comObj == null || comObj.Type != WdSelectionType.wdSelectionNormal || comObj.Start == comObj.End)
			{
				ShowModernInfo("Vui lòng bôi đen số tiền cần chuyển (ví dụ 2345 hoặc 2.345.000) rồi bấm lại.", "HNA Văn bản - Chuyển số tiền sang chữ");
				return;
			}
			Range comObj2 = null;
			Range comObj3 = null;
			try
			{
				comObj2 = comObj.Range;
				string text = comObj2.Text ?? string.Empty;
				int i;
				for (i = 0; i < text.Length && " \t\r\n\a\v\f\u00a0".IndexOf(text[i]) >= 0; i++)
				{
				}
				int j;
				for (j = 0; j < text.Length - i && " \t\r\n\a\v\f\u00a0".IndexOf(text[text.Length - 1 - j]) >= 0; j++)
				{
				}
				if (i + j >= text.Length)
				{
					ShowModernInfo("Vui lòng bôi đen số tiền cần chuyển (ví dụ 2345 hoặc 2.345.000) rồi bấm lại.", "HNA Văn bản - Chuyển số tiền sang chữ");
					return;
				}
				string text2 = text.Substring(i, text.Length - i - j);
				VndReadingOptions vndReadingOptions = null;
				try
				{
					vndReadingOptions = new JsonProfileRepository().LoadPersonalization()?.GetVndReadingOptions();
				}
				catch
				{
				}
				if (vndReadingOptions == null)
				{
					vndReadingOptions = new VndReadingOptions();
				}
				if (!VndAmountReader.TryFormatAdjacent(text2, vndReadingOptions, out var parenthetical, out var trailingPunctuationLength, out var error))
				{
					ShowModernWarning("Không nhận dạng được số tiền hợp lệ từ văn bản đã chọn: '" + text2 + "'. " + error, "HNA Văn bản - Chuyển số tiền sang chữ");
					return;
				}
				using (new SafeUndoScope(_wordApp, "HNA Văn bản Đọc số tiền sang chữ"))
				{
					comObj3 = comObj2.Duplicate;
					int num = j + trailingPunctuationLength;
					if (num > 0)
					{
						object Unit = WdUnits.wdCharacter;
						object Count = -num;
						comObj3.MoveEnd(ref Unit, ref Count);
					}
					object Direction = WdCollapseDirection.wdCollapseEnd;
					comObj3.Collapse(ref Direction);
					comObj3.InsertAfter(" " + parenthetical);
				}
			}
			catch (Exception ex)
			{
				ShowModernError("Không thể chuyển đổi số tiền: " + ex.Message, "HNA Văn bản - Chuyển số tiền sang chữ");
			}
			finally
			{
				ComReleaser.Release(ref comObj3);
				ComReleaser.Release(ref comObj2);
				ComReleaser.Release(ref comObj);
			}
		}

		public void Ribbon_CalcAuto(IRibbonControl control)
		{
			RunCalc(CalcAction.Auto);
		}

		public void Ribbon_CalcExpression(IRibbonControl control)
		{
			RunCalc(CalcAction.Expression);
		}

		public void Ribbon_CalcSumColumn(IRibbonControl control)
		{
			RunCalc(CalcAction.SumColumn);
		}

		public void Ribbon_CalcSumRow(IRibbonControl control)
		{
			RunCalc(CalcAction.SumRow);
		}

		public void Ribbon_CalcProduct(IRibbonControl control)
		{
			RunCalc(CalcAction.Product);
		}

		public void Ribbon_CalcCheck(IRibbonControl control)
		{
			RunCalc(CalcAction.Check);
		}

		public void Ribbon_CalcCell(IRibbonControl control)
		{
			RunCalc(CalcAction.Cell);
		}

		public void Ribbon_CalcSumAbove(IRibbonControl control)
		{
			RunCalc(CalcAction.SumAbove);
		}

		public void Ribbon_CalcSumLeft(IRibbonControl control)
		{
			RunCalc(CalcAction.SumLeft);
		}

		public void Ribbon_CalcQuick(IRibbonControl control)
		{
			RunCalc(CalcAction.Quick);
		}

		private void RunCalc(CalcAction action)
		{
			if (!EnsureActiveDocument(out var doc))
			{
				return;
			}
			try
			{
				EnsureWpfApplication();
				string message = RibbonCalc.Run(_wordApp, doc, action, GetWordHwnd());
				if (message != null)
				{
					ShowModernInfo(message, "HNA Văn bản - Tính toán");
				}
			}
			catch (Exception ex)
			{
				ShowModernError("Không tính được: " + ex.Message, "HNA Văn bản - Tính toán");
			}
		}

		public void Ribbon_TronOpen(IRibbonControl control)
		{
			RunTron(doc => RibbonTron.Open(_wordApp, GetWordHwnd()));
		}

		public void Ribbon_TronInsert(IRibbonControl control)
		{
			string tag = control.Tag;
			RunTron(doc => RibbonTron.Insert(_wordApp, doc, tag));
		}

		public void Ribbon_TronAddRow(IRibbonControl control)
		{
			RunTron(doc => RibbonTron.AddRow(_wordApp, GetWordHwnd()));
		}

		public string Ribbon_TronMenu(IRibbonControl control)
		{
			return RibbonTron.Menu();
		}

		private void RunTron(Func<Document, string> work)
		{
			if (!EnsureActiveDocument(out var doc))
			{
				return;
			}
			try
			{
				EnsureWpfApplication();
				string message = work(doc);
				if (!string.IsNullOrEmpty(message))
				{
					ShowModernInfo(message, "HNA Văn bản - Trộn văn bản");
				}
			}
			catch (Exception ex)
			{
				ShowModernError("Không làm được: " + ex.Message, "HNA Văn bản - Trộn văn bản");
			}
		}

		public void Ribbon_DeleteAuditComments(IRibbonControl control)
		{
			DeleteDocumentComments(onlyHnaVB: true);
		}

		public void Ribbon_DeleteAllComments(IRibbonControl control)
		{
			DeleteDocumentComments(onlyHnaVB: false);
		}

		private void DeleteDocumentComments(bool onlyHnaVB)
		{
			if (!EnsureActiveDocument(out var doc))
			{
				return;
			}
			string title = (onlyHnaVB ? "Xóa nhận xét rà soát HNA Văn bản" : "Xóa tất cả nhận xét");
			try
			{
				if (doc.Comments.Count == 0)
				{
					ShowModernInfo("Tài liệu không có nhận xét nào để xóa.", title);
				}
				else
				{
					if (!onlyHnaVB && !ShowModernConfirm($"Xóa tất cả {doc.Comments.Count} nhận xét trong tài liệu này, gồm cả nhận xét do người dùng thêm?\r\n\r\nCó thể nhấn Ctrl+Z để hoàn tác sau khi xóa.", title, "Xóa tất cả", "Giữ lại"))
					{
						return;
					}
					int num = 0;
					int num2 = 0;
					int num3 = 0;
					num = WordToolEngine.DeleteDocumentComments(doc, onlyHnaVB, out num2, out num3);
					if (onlyHnaVB)
					{
						string text = $"Đã xóa {num} nhận xét rà soát do HNA Văn bản tạo.";
						if (num3 > 0)
						{
							text += $"\r\nGiữ lại {num3} nhận xét vì có người dùng trao đổi phản hồi.";
						}
						if (num2 > 0)
						{
							text += $"\r\nCó {num2} nhận xét không xóa được (có thể do bị khóa).";
						}
						ShowModernSuccess(text, title);
					}
					else
					{
						ShowModernSuccess($"Đã xóa {num} nhận xét trong văn bản.", title);
					}
				}
			}
			catch (Exception ex)
			{
				ShowModernError("Không thể xóa nhận xét: " + ex.Message, title);
			}
		}

		public void Ribbon_OpenMyTemplatesManager(IRibbonControl control)
		{
			ShowMyTemplatesManagerDialog();
		}

		public void ShowMyTemplatesManagerDialog()
		{
			try
			{
				EnsureWpfApplication();
				MyTemplatesManagerWindow myTemplatesManagerWindow = new MyTemplatesManagerWindow();
				IntPtr mainWindowHandle = Process.GetCurrentProcess().MainWindowHandle;
				if (mainWindowHandle != IntPtr.Zero)
				{
					new WindowInteropHelper(myTemplatesManagerWindow).Owner = mainWindowHandle;
				}
				myTemplatesManagerWindow.OpenTemplateCallback = delegate(UserTemplateItem item)
				{
					if (item != null)
					{
						string templateFullPath = UserTemplateService.Instance.GetTemplateFullPath(item);
						string text = default(string);
						WordToolEngine.OpenTemplate(_wordApp, templateFullPath, out text);
					}
				};
				myTemplatesManagerWindow.ShowDialog();
			}
			catch (Exception ex)
			{
				ShowModernError("Không thể mở cửa sổ Quản lý biểu mẫu: " + ex.Message);
			}
		}

		public void Ribbon_QuickImportUserTemplate(IRibbonControl control)
		{
			try
			{
				EnsureWpfApplication();
				AddUserTemplateDialog addUserTemplateDialog = new AddUserTemplateDialog();
				IntPtr mainWindowHandle = Process.GetCurrentProcess().MainWindowHandle;
				if (mainWindowHandle != IntPtr.Zero)
				{
					new WindowInteropHelper(addUserTemplateDialog).Owner = mainWindowHandle;
				}
				if (addUserTemplateDialog.ShowDialog() == true)
				{
					ShowModernSuccess("Đã lưu biểu mẫu '" + addUserTemplateDialog.CreatedTemplateItem.Name + "' vào Thư viện cá nhân của bạn!");
				}
			}
			catch (Exception ex)
			{
				ShowModernError("Không thể mở hộp thoại thêm biểu mẫu: " + ex.Message);
			}
		}

		public void Ribbon_OpenTemplateLibrary(IRibbonControl control)
		{
			ShowTemplateLibraryDialog();
		}

		public void ShowTemplateLibraryDialog(string initialCategory = null)
		{
			try
			{
				EnsureWpfApplication();
				TemplateLibraryWindow templateLibraryWindow = ((!string.IsNullOrEmpty(initialCategory)) ? new TemplateLibraryWindow(initialCategory) : new TemplateLibraryWindow());
				IntPtr mainWindowHandle = Process.GetCurrentProcess().MainWindowHandle;
				if (mainWindowHandle != IntPtr.Zero)
				{
					new WindowInteropHelper(templateLibraryWindow).Owner = mainWindowHandle;
				}
				templateLibraryWindow.OpenTemplateCallback = delegate(TemplateItem item)
				{
					if (item != null)
					{
						string text = default(string);
						WordToolEngine.OpenTemplate(_wordApp, item.File, out text);
					}
				};
				templateLibraryWindow.ShowDialog();
			}
			catch (Exception ex)
			{
				ShowModernError("Không thể mở Thư viện biểu mẫu: " + ex.Message);
			}
		}

		public void Ribbon_OpenHealthReminderSettings(IRibbonControl control)
		{
			try
			{
				ScheduleFormatBlockManagerDialog(5);
			}
			catch (Exception ex)
			{
				Trace.WriteLine("Ribbon_OpenHealthReminderSettings Error: " + ex.Message);
			}
		}

		public void Ribbon_OpenWordShortcuts(IRibbonControl control)
		{
			try
			{
				EnsureWpfApplication();
				WordShortcutsDialog.ShowShortcuts(GetWordHwnd());
			}
			catch (Exception ex)
			{
				Trace.WriteLine("Ribbon_OpenWordShortcuts Error: " + ex.Message);
			}
		}

		public void Ribbon_OfficeResiliency(IRibbonControl control)
		{
			try
			{
				RegistryKey currentUser = Registry.CurrentUser;
				OfficeResiliencyCleanup.RemoveOwnValues(currentUser, "Software\\Microsoft\\Office\\16.0\\Word\\Resiliency\\DisabledItems");
				OfficeResiliencyCleanup.RemoveOwnValues(currentUser, "Software\\Microsoft\\Office\\15.0\\Word\\Resiliency\\DisabledItems");
				OfficeResiliencyCleanup.RemoveOwnValues(currentUser, "Software\\Microsoft\\Office\\14.0\\Word\\Resiliency\\DisabledItems");
				ShowModernSuccess("Đã làm sạch trạng thái Disabled Items của Microsoft Office. Add-in HNA Văn bản luôn sẵn sàng hoạt động ổn định!", "Khôi phục Add-in");
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi khôi phục Add-in: " + ex.Message);
			}
		}

		[HandleProcessCorruptedStateExceptions]
		[SecurityCritical]
		public void Ribbon_StandardizeFormulas(IRibbonControl control)
		{
			try
			{
				if (!EnsureLicenseActive() || !EnsureActiveDocument(out var doc))
				{
					return;
				}
				Selection selection = null;
				try
				{
					selection = _wordApp?.Selection;
				}
				catch
				{
				}
				bool num = selection != null && selection.Type == WdSelectionType.wdSelectionNormal && selection.Start != selection.End && selection.Range != null && selection.Range.Characters.Count > 1;
				Range range = null;
				if (num)
				{
					range = selection.Range;
				}
				else
				{
					if (!ShowModernConfirm("Bạn chưa bôi đen (chọn) đoạn công thức nào.\n\n• Bấm 'Chuẩn Hóa Toàn Văn' để chuyển đổi và chuẩn hóa công thức trên TOÀN BỘ tài liệu.\n• Bấm 'Hủy Để Bôi Đen' để quay lại và bôi đen vùng chứa công thức cần xử lý.", "HNA Văn bản - Chuẩn Hóa Công Thức", "Chuẩn Hóa Toàn Văn", "Hủy Để Bôi Đen"))
					{
						return;
					}
					range = doc.Content;
				}
				int num2 = WordToolEngine.StandardizeFormulas(doc, range, (Action<int, string>)null);
				if (num2 > 0)
				{
					ShowModernSuccess($"Đã chuẩn hóa thành công {num2} công thức toán học!\n\n" + "• Chuyển đổi các biểu thức LaTeX / Markdown ($...$, $$...$$, \\(...\\), \\[...\\]) từ AI sang đối tượng Equation (OMath) chuẩn của Word.\n• Dựng công thức dạng 2D chuyên nghiệp (phân số, căn thức, tích phân, tổng sigma, chỉ số trên/dưới, hệ phương trình).\n• Đồng bộ phông chữ toán học Cambria Math chuẩn mực.", "HNA Văn bản - Chuẩn Hóa Công Thức");
				}
				else
				{
					ShowModernInfo("Không tìm thấy công thức LaTeX ($...$, $$...$$, \\(...\\), \\[...\\]) hoặc đối tượng Equation nào trong vùng đã chọn.", "HNA Văn bản - Chuẩn Hóa Công Thức");
				}
			}
			catch (Exception ex)
			{
				ShowModernError("Lỗi trong quá trình chuẩn hóa công thức: " + ex.Message);
			}
		}

		private static void EnsureAddinRegistryMetadataClean()
		{
			RegistryKey[] array = new RegistryKey[2]
			{
				Registry.CurrentUser,
				Registry.LocalMachine
			};
			foreach (RegistryKey registryKey in array)
			{
				string[] array2 = new string[2] { "Software\\Microsoft\\Office\\Word\\Addins\\HnaVB.AddIn", "Software\\Wow6432Node\\Microsoft\\Office\\Word\\Addins\\HnaVB.AddIn" };
				foreach (string name in array2)
				{
					try
					{
						using (RegistryKey registryKey2 = registryKey.OpenSubKey(name, writable: true))
						{
							if (registryKey2 != null)
							{
								if (!string.Equals(registryKey2.GetValue("FriendlyName") as string, "HNA Văn bản", StringComparison.Ordinal))
								{
									registryKey2.SetValue("FriendlyName", "HNA Văn bản", RegistryValueKind.String);
								}
								if (!string.Equals(registryKey2.GetValue("Description") as string, "Chuẩn hóa thể thức văn bản và kiểm tra chính tả tiếng Việt - HNA Soft", StringComparison.Ordinal))
								{
									registryKey2.SetValue("Description", "Chuẩn hóa thể thức văn bản và kiểm tra chính tả tiếng Việt - HNA Soft", RegistryValueKind.String);
								}
							}
						}
					}
					catch
					{
					}
				}
			}
		}

		public void Ribbon_DisableAddin(IRibbonControl control)
		{
			try
			{
				if (!ShowModernConfirm("Bạn có muốn tạm tắt (Disable) Add-in HNA Văn bản không?\n\n• Add-in sẽ ngắt kết nối khỏi phiên Word hiện tại (giúp mở và chạy Macro VBA không bị xung đột), nhưng VẪN GIỮ NGUYÊN trong danh sách COM Add-ins của Word (LoadBehavior = 0).\n• Khi cần kích hoạt lại, bạn chỉ cần:\n  1) Trong Word: File → Options → Add-ins → Manage: COM Add-ins (Go...) → tích chọn lại 'HNA Văn bản Chuẩn Hóa Văn Bản Tiếng Việt', HOẶC\n  2) Chạy 'Sửa lỗi Add in không hiển thị' trong Start Menu / thư mục cài đặt.", "HNA Văn bản - Tạm Tắt Add-in (Hỗ trợ Macro)", "Tạm Tắt Add-in"))
				{
					return;
				}
				EnsureAddinRegistryMetadataClean();
				string[] array = new string[2] { "Software\\Microsoft\\Office\\Word\\Addins\\HnaVB.AddIn", "Software\\Wow6432Node\\Microsoft\\Office\\Word\\Addins\\HnaVB.AddIn" };
				foreach (string subkey in array)
				{
					try
					{
						using (RegistryKey registryKey = Registry.CurrentUser.CreateSubKey(subkey))
						{
							if (registryKey != null)
							{
								registryKey.SetValue("LoadBehavior", 0, RegistryValueKind.DWord);
								registryKey.SetValue("CommandLineSafe", 0, RegistryValueKind.DWord);
							}
						}
					}
					catch
					{
					}
				}
				try
				{
					if (_taskPane != null)
					{
						_taskPane.Visible = false;
					}
					foreach (CustomTaskPane value in _windowTaskPanes.Values)
					{
						try
						{
							if (value != null)
							{
								value.Visible = false;
							}
						}
						catch
						{
						}
					}
				}
				catch
				{
				}
				try
				{
					StatusBarFocusButtonManager.Shutdown();
				}
				catch
				{
				}
				ShowModernSuccess("Đã tạm tắt (Disable) Add-in HNA Văn bản thành công!\n\n• Bạn có thể mở và sử dụng Macro VBA bình thường.\n• Để bật lại ngay trong Word: File → Options → Add-ins → COM Add-ins (Go...) → tích chọn lại HNA Văn bản.\n• Hoặc chạy 'Sửa lỗi Add in không hiển thị' trong Start Menu khi cần.", "HNA Văn bản - Đã Tạm Tắt Add-in");
				Timer disconnectTimer = new Timer
				{
					Interval = 80
				};
				disconnectTimer.Tick += delegate
				{
					disconnectTimer.Stop();
					disconnectTimer.Dispose();
					try
					{
						if (_wordApp != null && _wordApp.COMAddIns != null)
						{
							object Index = "HnaVB.AddIn";
							COMAddIn cOMAddIn = _wordApp.COMAddIns.Item(ref Index);
							if (cOMAddIn != null)
							{
								cOMAddIn.Connect = false;
							}
						}
						string[] array2 = new string[2] { "Software\\Microsoft\\Office\\Word\\Addins\\HnaVB.AddIn", "Software\\Wow6432Node\\Microsoft\\Office\\Word\\Addins\\HnaVB.AddIn" };
						foreach (string name in array2)
						{
							try
							{
								using (RegistryKey registryKey2 = Registry.CurrentUser.OpenSubKey(name, writable: true))
								{
									registryKey2?.SetValue("LoadBehavior", 0, RegistryValueKind.DWord);
								}
							}
							catch
							{
							}
						}
					}
					catch
					{
					}
				};
				disconnectTimer.Start();
			}
			catch (Exception ex)
			{
				ShowModernError("Không thể tạm tắt Add-in: " + ex.Message);
			}
		}

		public Bitmap Ribbon_GetCustomIcon(IRibbonControl control)
		{
			try
			{
				string version = null;
				try
				{
					version = _wordApp?.Version;
				}
				catch
				{
				}
				return RibbonIcons.Get(control?.Id ?? string.Empty, version);
			}
			catch (Exception ex)
			{
				Trace.WriteLine("Ribbon_GetCustomIcon: " + ex.Message);
				return null;
			}
		}
	}
}
