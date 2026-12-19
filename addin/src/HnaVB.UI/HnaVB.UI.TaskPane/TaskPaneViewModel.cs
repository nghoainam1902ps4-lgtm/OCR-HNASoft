#define TRACE
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using HnaVB.Core.Rules;
using HnaVB.Core.Serialization;
using HnaVB.UI.Auditing;
using HnaVB.UI.Common;
using HnaVB.UI.Services;
using HnaVB.UI.SpellCheck.ChinhtaAI;
using HnaVB.WordEngine;
using HnaVB.WordEngine.Interop;

namespace HnaVB.UI.TaskPane;

public class TaskPaneViewModel : ViewModelBase, IDisposable
{
	private static readonly Brush BrushBadgeBgNormal;

	private static readonly Brush BrushBadgeBorderNormal;

	private static readonly Brush BrushIconNormal;

	private static readonly Brush BrushTextNormal;

	private static readonly Brush BrushBadgeBgError;

	private static readonly Brush BrushBadgeBorderError;

	private static readonly Brush BrushIconError;

	private static readonly Brush BrushTextError;

	private static readonly Brush BrushBadgeBgParty;

	private static readonly Brush BrushTextParty;

	private static readonly Brush BrushBadgeBgUser;

	private static readonly Brush BrushTextUser;

	private readonly Dispatcher _dispatcher;

	private readonly WordFormatEngine _engine;

	private readonly JsonProfileRepository _repo;

	private int _selectedTabIndex;

	private RulePackType _selectedRulePack = RulePackType.ND30_2020;

	private string _selectedRulePackId;          // lần đầu: theo lựa chọn đã lưu, chưa có thì Agribank

	private PrintLayoutMode _selectedPrintLayout;

	private bool _isProcessing;

	private int _progressValue;

	private string _statusMessage = "Sẵn sàng chuẩn hóa văn bản.";

	private string _licenseStatusBadge = "Thông tin phần mềm";

	private bool _isLicenseValid;

	private bool _optPageSetup = true;

	private bool _optFontAndSize = true;

	private bool _optParagraphSpacing = true;

	private bool _optHeaderBlock = true;

	private bool _optTitleAndSubject = true;

	private bool _optSignatureBlock = true;

	private bool _optTables = true;

	private bool _optPageNumbers = true;

	private bool _optPunctuationAndSpaces = true;

	private bool _optItalicQuotes = true;

	private bool _optAntiRunt = true;

	private bool _optRemoveBlankPages = true;

	private bool _optFormulas;

	private bool _optCleanAIText;

	private bool _isFirstRunBannerVisible;

	private readonly Dictionary<string, RulePackType> _userManuallySelectedRules = new Dictionary<string, RulePackType>(StringComparer.OrdinalIgnoreCase);

	private bool _isAutoDetectingRulePack;

	private string _rulePackDetectionBadge = "";

	private Brush _detectionBadgeBackground = BrushBadgeBgNormal;

	private Brush _detectionBadgeForeground = BrushIconNormal;

	private Visibility _detectionBadgeVisibility = Visibility.Collapsed;

	private float _marginTopMm = 20f;

	private float _marginBottomMm = 20f;

	private float _marginLeftMm = 30f;

	private float _marginRightMm = 15f;

	private float _marginGutterMm;

	private float _marginHeaderMm = 10f;

	private float _marginFooterMm = 10f;

	private string _selectedPaperSize = "A4 (210 × 297 mm)";

	private bool _isOrientationPortrait = true;

	private bool _isApplyingConfig;

	private string _chinhtaStatusMessage = "Mô hình AI sẵn sàng quét lỗi chính tả.";

	private int _chinhtaProgressValue;

	private bool _isChinhtaScanning;

	private bool _isChinhtaWorkerStarting;

	private bool _hasScannedOnce;

	private string _chinhtaStatsText = "";

	private string _chinhtaCurrentRequestId;

	private string _chinhtaCurrentSnapshotId;

	private string _pendingScanText;

	private Document _chinhtaDocument;

	private string _chinhtaDocumentKey;

	private string _chinhtaDocumentName;

	private string _chinhtaSnapshotText;

	private int _chinhtaCurrentDictRevision;

	private bool _isChinhtaDialogOpen;

	private string _chinhtaScanMode = "ultra";

	private string _pendingScanMode = "hybrid";

	private AgencyProfile _selectedAgency;

	private DocTitleProfile _selectedDocTitle;

	private SignerProfile _selectedSigner;

	private SpecialMarkProfile _selectedSpecialMark;

	private bool _hasCheckedFirstRunGuide;

	public Func<object> GetActiveDocument { get; set; }

	public Func<object> GetActiveSelection { get; set; }

	public Action OpenPersonalizationDialogAction { get; set; }

	public Action<int> OpenPersonalizationSectionAction { get; set; }

	public Action OpenTemplateLibraryAction { get; set; }

	public Action OpenMyTemplatesAction { get; set; }

	public bool IsFirstRunBannerVisible
	{
		get
		{
			return _isFirstRunBannerVisible;
		}
		set
		{
			SetProperty(ref _isFirstRunBannerVisible, value, "IsFirstRunBannerVisible");
		}
	}

	public ICommand OpenQuickGuideCommand { get; private set; }

	public ICommand OpenFormatConfigGuideCommand { get; private set; }

	public ICommand OpenTemplateManageGuideCommand { get; private set; }

	public ICommand DismissFirstRunBannerCommand { get; private set; }

	public Action OpenLicenseDialogAction { get; set; }

	public Action OpenFeedbackDialogAction { get; set; }

	public ICommand OpenFeedbackCommand { get; private set; }

	public Action OpenPageMarginDialogAction { get; set; }

	public Action OpenFormatInspectionAction { get; set; }

	public Func<IntPtr> GetWordHwnd { get; set; }

	public ICommand CheckFormatCommand { get; private set; }

	public Action<PrintLayoutMode> OnPrintLayoutChangedAction { get; set; }

	public Action<RulePackType> OnRulePackChangedAction { get; set; }

	public List<RulePackOption> RulePackOptions { get; private set; }

	public List<PrintLayoutOption> PrintLayoutOptions { get; private set; }

	public string RulePackDetectionBadge
	{
		get
		{
			return _rulePackDetectionBadge;
		}
		set
		{
			SetProperty(ref _rulePackDetectionBadge, value, "RulePackDetectionBadge");
		}
	}

	public Brush DetectionBadgeBackground
	{
		get
		{
			return _detectionBadgeBackground;
		}
		set
		{
			SetProperty(ref _detectionBadgeBackground, value, "DetectionBadgeBackground");
		}
	}

	public Brush DetectionBadgeForeground
	{
		get
		{
			return _detectionBadgeForeground;
		}
		set
		{
			SetProperty(ref _detectionBadgeForeground, value, "DetectionBadgeForeground");
		}
	}

	public Visibility DetectionBadgeVisibility
	{
		get
		{
			return _detectionBadgeVisibility;
		}
		set
		{
			SetProperty(ref _detectionBadgeVisibility, value, "DetectionBadgeVisibility");
		}
	}

	public ICommand AutoDetectRulePackCommand { get; private set; }

	public RulePackType SelectedRulePack
	{
		get
		{
			return _selectedRulePack;
		}
		set
		{
			if (!SetProperty(ref _selectedRulePack, value, "SelectedRulePack"))
			{
				return;
			}
			if (RulePackOptions != null)
			{
				RulePackOption rulePackOption = RulePackOptions.FirstOrDefault((RulePackOption o) => string.Equals(o.Id, _selectedRulePackId, StringComparison.OrdinalIgnoreCase) && o.Type == value) ?? RulePackOptions.FirstOrDefault((RulePackOption o) => o.Type == value);
				if (rulePackOption != null && !string.Equals(_selectedRulePackId, rulePackOption.Id, StringComparison.OrdinalIgnoreCase))
				{
					_selectedRulePackId = rulePackOption.Id;
					OnPropertyChanged("SelectedRulePackId");
				}
			}
			ApplyRulePackConfigToTaskPane(value, _selectedRulePackId);
			if (!_isAutoDetectingRulePack)
			{
				string documentIdentity = GetDocumentIdentity((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
				if (!string.IsNullOrEmpty(documentIdentity))
				{
					_userManuallySelectedRules[documentIdentity] = value;
				}
				RulePackDetectionBadge = "Người dùng chọn";
				DetectionBadgeBackground = BrushBadgeBgUser;
				DetectionBadgeForeground = BrushTextUser;
				DetectionBadgeVisibility = Visibility.Visible;
			}
			if (OnRulePackChangedAction != null)
			{
				OnRulePackChangedAction(value);
			}
		}
	}

	public string SelectedRulePackId
	{
		get
		{
			return _selectedRulePackId;
		}
		set
		{
			if (!string.IsNullOrWhiteSpace(value) && SetProperty(ref _selectedRulePackId, value, "SelectedRulePackId"))
			{
				RulePackOption rulePackOption = RulePackOptions?.FirstOrDefault((RulePackOption o) => string.Equals(o.Id, value, StringComparison.OrdinalIgnoreCase));
				if (rulePackOption != null && _selectedRulePack != rulePackOption.Type)
				{
					SelectedRulePack = rulePackOption.Type;
				}
				else
				{
					ApplyRulePackConfigToTaskPane(SelectedRulePack, value);
				}
			}
		}
	}

	public PrintLayoutMode SelectedPrintLayout
	{
		get
		{
			return _selectedPrintLayout;
		}
		set
		{
			if (SetProperty(ref _selectedPrintLayout, value, "SelectedPrintLayout") && OnPrintLayoutChangedAction != null)
			{
				OnPrintLayoutChangedAction(value);
			}
		}
	}

	public bool IsProcessing
	{
		get
		{
			return _isProcessing;
		}
		set
		{
			if (SetProperty(ref _isProcessing, value, "IsProcessing"))
			{
				OnPropertyChanged("CanExecuteActions");
			}
		}
	}

	public bool CanExecuteActions => !_isProcessing;

	public int ProgressValue
	{
		get
		{
			return _progressValue;
		}
		set
		{
			SetProperty(ref _progressValue, value, "ProgressValue");
		}
	}

	public string StatusMessage
	{
		get
		{
			return _statusMessage;
		}
		set
		{
			SetProperty(ref _statusMessage, value, "StatusMessage");
		}
	}

	public string LicenseStatusBadge
	{
		get
		{
			return _licenseStatusBadge;
		}
		set
		{
			SetProperty(ref _licenseStatusBadge, value, "LicenseStatusBadge");
		}
	}

	public bool IsLicenseValid
	{
		get
		{
			return _isLicenseValid;
		}
		set
		{
			SetProperty(ref _isLicenseValid, value, "IsLicenseValid");
		}
	}

	public float MarginTopMm
	{
		get
		{
			return _marginTopMm;
		}
		set
		{
			if (SetProperty(ref _marginTopMm, value, "MarginTopMm"))
			{
				SaveCurrentTaskPaneMarginsToRulePackConfig();
			}
		}
	}

	public float MarginBottomMm
	{
		get
		{
			return _marginBottomMm;
		}
		set
		{
			if (SetProperty(ref _marginBottomMm, value, "MarginBottomMm"))
			{
				SaveCurrentTaskPaneMarginsToRulePackConfig();
			}
		}
	}

	public float MarginLeftMm
	{
		get
		{
			return _marginLeftMm;
		}
		set
		{
			if (SetProperty(ref _marginLeftMm, value, "MarginLeftMm"))
			{
				SaveCurrentTaskPaneMarginsToRulePackConfig();
			}
		}
	}

	public float MarginRightMm
	{
		get
		{
			return _marginRightMm;
		}
		set
		{
			if (SetProperty(ref _marginRightMm, value, "MarginRightMm"))
			{
				SaveCurrentTaskPaneMarginsToRulePackConfig();
			}
		}
	}

	public float MarginGutterMm
	{
		get
		{
			return _marginGutterMm;
		}
		set
		{
			if (SetProperty(ref _marginGutterMm, value, "MarginGutterMm"))
			{
				SaveCurrentTaskPaneMarginsToRulePackConfig();
			}
		}
	}

	public float MarginHeaderMm
	{
		get
		{
			return _marginHeaderMm;
		}
		set
		{
			SetProperty(ref _marginHeaderMm, value, "MarginHeaderMm");
		}
	}

	public float MarginFooterMm
	{
		get
		{
			return _marginFooterMm;
		}
		set
		{
			SetProperty(ref _marginFooterMm, value, "MarginFooterMm");
		}
	}

	public string SelectedPaperSize
	{
		get
		{
			return _selectedPaperSize;
		}
		set
		{
			SetProperty(ref _selectedPaperSize, value, "SelectedPaperSize");
		}
	}

	public bool IsOrientationPortrait
	{
		get
		{
			return _isOrientationPortrait;
		}
		set
		{
			if (SetProperty(ref _isOrientationPortrait, value, "IsOrientationPortrait"))
			{
				OnPropertyChanged("IsOrientationLandscape");
			}
		}
	}

	public bool IsOrientationLandscape
	{
		get
		{
			return !_isOrientationPortrait;
		}
		set
		{
			if (value)
			{
				IsOrientationPortrait = false;
			}
			else
			{
				IsOrientationPortrait = true;
			}
		}
	}

	public bool OptPageSetup
	{
		get
		{
			return _optPageSetup;
		}
		set
		{
			SetProperty(ref _optPageSetup, value, "OptPageSetup");
		}
	}

	public bool OptFontAndSize
	{
		get
		{
			return _optFontAndSize;
		}
		set
		{
			if (SetProperty(ref _optFontAndSize, value, "OptFontAndSize"))
			{
				OnPropertyChanged("OptTypography");
			}
		}
	}

	public bool OptParagraphSpacing
	{
		get
		{
			return _optParagraphSpacing;
		}
		set
		{
			if (SetProperty(ref _optParagraphSpacing, value, "OptParagraphSpacing"))
			{
				OnPropertyChanged("OptTypography");
			}
		}
	}

	public bool OptHeaderBlock
	{
		get
		{
			return _optHeaderBlock;
		}
		set
		{
			if (SetProperty(ref _optHeaderBlock, value, "OptHeaderBlock"))
			{
				OnPropertyChanged("OptTypography");
			}
		}
	}

	public bool OptTitleAndSubject
	{
		get
		{
			return _optTitleAndSubject;
		}
		set
		{
			if (SetProperty(ref _optTitleAndSubject, value, "OptTitleAndSubject"))
			{
				OnPropertyChanged("OptTypography");
			}
		}
	}

	public bool OptSignatureBlock
	{
		get
		{
			return _optSignatureBlock;
		}
		set
		{
			if (SetProperty(ref _optSignatureBlock, value, "OptSignatureBlock"))
			{
				OnPropertyChanged("OptTypography");
			}
		}
	}

	public bool OptPunctuationAndSpaces
	{
		get
		{
			return _optPunctuationAndSpaces;
		}
		set
		{
			if (SetProperty(ref _optPunctuationAndSpaces, value, "OptPunctuationAndSpaces"))
			{
				OnPropertyChanged("OptTypography");
			}
		}
	}

	public bool OptTypography
	{
		get
		{
			if (!_optFontAndSize && !_optParagraphSpacing && !_optHeaderBlock && !_optTitleAndSubject && !_optSignatureBlock)
			{
				return _optPunctuationAndSpaces;
			}
			return true;
		}
		set
		{
			OptFontAndSize = value;
			OptParagraphSpacing = value;
			OptHeaderBlock = value;
			OptTitleAndSubject = value;
			OptSignatureBlock = value;
			OptPunctuationAndSpaces = value;
			OnPropertyChanged("OptTypography");
		}
	}

	public bool OptTables
	{
		get
		{
			return _optTables;
		}
		set
		{
			SetProperty(ref _optTables, value, "OptTables");
		}
	}

	public bool OptPageNumbers
	{
		get
		{
			return _optPageNumbers;
		}
		set
		{
			SetProperty(ref _optPageNumbers, value, "OptPageNumbers");
		}
	}

	public bool OptItalicQuotes
	{
		get
		{
			return _optItalicQuotes;
		}
		set
		{
			SetProperty(ref _optItalicQuotes, value, "OptItalicQuotes");
		}
	}

	public bool OptAntiRunt
	{
		get
		{
			return _optAntiRunt;
		}
		set
		{
			SetProperty(ref _optAntiRunt, value, "OptAntiRunt");
		}
	}

	public bool OptRemoveBlankPages
	{
		get
		{
			return _optRemoveBlankPages;
		}
		set
		{
			SetProperty(ref _optRemoveBlankPages, value, "OptRemoveBlankPages");
		}
	}

	public bool OptFormulas
	{
		get
		{
			return _optFormulas;
		}
		set
		{
			SetProperty(ref _optFormulas, value, "OptFormulas");
		}
	}

	public bool OptCleanAIText
	{
		get
		{
			return _optCleanAIText;
		}
		set
		{
			SetProperty(ref _optCleanAIText, value, "OptCleanAIText");
		}
	}

	public ICommand SelectAllOptionsCommand { get; private set; }

	public ICommand UnselectAllOptionsCommand { get; private set; }

	public ICommand SelectStandardOptionsCommand { get; private set; }

	public int SelectedTabIndex
	{
		get
		{
			return _selectedTabIndex;
		}
		set
		{
			if (SetProperty(ref _selectedTabIndex, value, "SelectedTabIndex"))
			{
				OnPropertyChanged("IsFormatTab");
				OnPropertyChanged("IsSpellCheckTab");
				if (value == 1 && ChinhtaWorkerClient.Instance.State == ChinhtaWorkerState.Stopped)
				{
					ChinhtaWorkerClient.Instance.Start();
				}
				NotifyChinhtaState();
			}
		}
	}

	public bool IsFormatTab => _selectedTabIndex == 0;

	public bool IsSpellCheckTab => _selectedTabIndex == 1;

	public ICommand SwitchToFormatTabCommand { get; private set; }

	public ICommand SwitchToSpellCheckTabCommand { get; private set; }

	public ObservableCollection<ChinhtaMistakeViewModel> ChinhtaMistakes { get; } = new ObservableCollection<ChinhtaMistakeViewModel>();

	public bool IsPanelVisible { get; set; } = true;

	public string ChinhtaScanMode
	{
		get
		{
			return _chinhtaScanMode;
		}
		set
		{
			string text = (string.Equals(value, "ultra", StringComparison.OrdinalIgnoreCase) ? "ultra" : "hybrid");
			if (SetProperty(ref _chinhtaScanMode, text, "ChinhtaScanMode"))
			{
				OnPropertyChanged("IsChinhtaHybridMode");
				OnPropertyChanged("IsChinhtaUltraMode");
				OnPropertyChanged("ChinhtaScanButtonText");
				OnPropertyChanged("ChinhtaModeHintText");
				OnPropertyChanged("ChinhtaScanningHeaderText");
				SaveChinhtaScanMode(text);
			}
		}
	}

	public bool IsChinhtaHybridMode => !string.Equals(_chinhtaScanMode, "ultra", StringComparison.OrdinalIgnoreCase);

	public bool IsChinhtaUltraMode => string.Equals(_chinhtaScanMode, "ultra", StringComparison.OrdinalIgnoreCase);

	public string ChinhtaScanButtonText
	{
		get
		{
			if (!IsChinhtaUltraMode)
			{
				return "QUÉT CHÍNH TẢ VĂN BẢN";
			}
			return "KIỂM TRA TOÀN DIỆN VĂN BẢN";
		}
	}

	public string ChinhtaScanningHeaderText
	{
		get
		{
			if (!IsChinhtaUltraMode)
			{
				return "AI ĐANG SOÁT LỖI CHÍNH TẢ...";
			}
			return "AI ĐANG KIỂM TRA TOÀN DIỆN...";
		}
	}

	public string ChinhtaModeHintText
	{
		get
		{
			if (!IsChinhtaUltraMode)
			{
				return "Chỉ báo những chỗ chắc chắn sai";
			}
			return "Báo cả những chỗ nghi ngờ để bạn tự xem lại";
		}
	}

	public string ChinhtaStatusMessage
	{
		get
		{
			return _chinhtaStatusMessage;
		}
		set
		{
			if (SetProperty(ref _chinhtaStatusMessage, value, "ChinhtaStatusMessage"))
			{
				OnPropertyChanged("ChinhtaModelStatusSubtitle");
				OnPropertyChanged("HasChinhtaModelSubtitle");
			}
		}
	}

	public int ChinhtaProgressValue
	{
		get
		{
			return _chinhtaProgressValue;
		}
		set
		{
			SetProperty(ref _chinhtaProgressValue, value, "ChinhtaProgressValue");
		}
	}

	public bool IsChinhtaScanning
	{
		get
		{
			return _isChinhtaScanning;
		}
		set
		{
			if (SetProperty(ref _isChinhtaScanning, value, "IsChinhtaScanning"))
			{
				OnPropertyChanged("CanExecuteChinhtaScan");
				OnPropertyChanged("CanCancelChinhtaScan");
				OnPropertyChanged("IsChinhtaEmptyState");
				OnPropertyChanged("IsChinhtaSuccessState");
			}
		}
	}

	public bool IsChinhtaWorkerStarting
	{
		get
		{
			return _isChinhtaWorkerStarting;
		}
		set
		{
			if (SetProperty(ref _isChinhtaWorkerStarting, value, "IsChinhtaWorkerStarting"))
			{
				OnPropertyChanged("CanExecuteChinhtaScan");
			}
		}
	}

	public bool CanExecuteChinhtaScan
	{
		get
		{
			if (!IsChinhtaScanning && !IsChinhtaWorkerStarting && !_isProcessing)
			{
				return ChinhtaWorkerClient.Instance.State != ChinhtaWorkerState.Scanning;
			}
			return false;
		}
	}

	public bool CanCancelChinhtaScan => IsChinhtaScanning;

	public bool CanApplyAllChinhtaMistakes
	{
		get
		{
			if (HasChinhtaMistakes)
			{
				return !IsChinhtaScanning;
			}
			return false;
		}
	}

	public bool HasChinhtaMistakes
	{
		get
		{
			if (ChinhtaMistakes != null)
			{
				return ChinhtaMistakes.Count > 0;
			}
			return false;
		}
	}

	public bool IsChinhtaEmptyState
	{
		get
		{
			if (!_isChinhtaScanning && !_hasScannedOnce)
			{
				return !HasChinhtaMistakes;
			}
			return false;
		}
	}

	public string ChinhtaModelStatusTitle
	{
		get
		{
			ChinhtaWorkerState state = ChinhtaWorkerClient.Instance.State;
			if (!IsChinhtaWorkerStarting)
			{
				switch (state)
				{
				case ChinhtaWorkerState.Starting:
					break;
				case ChinhtaWorkerState.Error:
					return "Mô hình AI gặp sự cố";
				case ChinhtaWorkerState.Stopped:
					return "Mô hình AI chưa sẵn sàng";
				default:
					return "Mô hình AI sẵn sàng quét lỗi chính tả";
				}
			}
			return "Mô hình AI đang khởi động...";
		}
	}

	public string ChinhtaModelStatusSubtitle
	{
		get
		{
			ChinhtaWorkerState state = ChinhtaWorkerClient.Instance.State;
			if (!IsChinhtaWorkerStarting)
			{
				switch (state)
				{
				case ChinhtaWorkerState.Starting:
					break;
				case ChinhtaWorkerState.Error:
					return _chinhtaStatusMessage;
				case ChinhtaWorkerState.Stopped:
					return "Mô hình sẽ tự động khởi động khi bạn bắt đầu rà soát";
				default:
					return "";
				}
			}
			if (!string.IsNullOrEmpty(_chinhtaStatusMessage) && !_chinhtaStatusMessage.StartsWith("Mô hình AI sẵn sàng", StringComparison.OrdinalIgnoreCase) && !_chinhtaStatusMessage.StartsWith("Mô hình AI đang khởi động", StringComparison.OrdinalIgnoreCase))
			{
				return _chinhtaStatusMessage;
			}
			return "Đang nạp mô hình trí tuệ nhân tạo và từ điển...";
		}
	}

	public bool HasChinhtaModelSubtitle => !string.IsNullOrEmpty(ChinhtaModelStatusSubtitle);

	public bool IsChinhtaModelLoading
	{
		get
		{
			if (!IsChinhtaWorkerStarting)
			{
				return ChinhtaWorkerClient.Instance.State == ChinhtaWorkerState.Starting;
			}
			return true;
		}
	}

	public bool IsChinhtaModelError => ChinhtaWorkerClient.Instance.State == ChinhtaWorkerState.Error;

	public bool IsChinhtaModelReady
	{
		get
		{
			if (!IsChinhtaModelLoading)
			{
				return !IsChinhtaModelError;
			}
			return false;
		}
	}

	public bool IsChinhtaModelNormalOrLoading => !IsChinhtaModelError;

	public Brush ChinhtaModelBadgeBackground
	{
		get
		{
			if (!IsChinhtaModelError)
			{
				return BrushBadgeBgNormal;
			}
			return BrushBadgeBgError;
		}
	}

	public Brush ChinhtaModelBadgeBorder
	{
		get
		{
			if (!IsChinhtaModelError)
			{
				return BrushBadgeBorderNormal;
			}
			return BrushBadgeBorderError;
		}
	}

	public Brush ChinhtaModelIconFill
	{
		get
		{
			if (!IsChinhtaModelError)
			{
				return BrushIconNormal;
			}
			return BrushIconError;
		}
	}

	public Brush ChinhtaModelStatusForeground
	{
		get
		{
			if (!IsChinhtaModelError)
			{
				return BrushTextNormal;
			}
			return BrushTextError;
		}
	}

	public bool IsChinhtaSuccessState
	{
		get
		{
			if (!_isChinhtaScanning && _hasScannedOnce)
			{
				if (ChinhtaMistakes != null)
				{
					return ChinhtaMistakes.Count == 0;
				}
				return true;
			}
			return false;
		}
	}

	public string ChinhtaMistakesHeader
	{
		get
		{
			if (ChinhtaMistakes != null && ChinhtaMistakes.Count > 0)
			{
				return $"PHÁT HIỆN {ChinhtaMistakes.Count} TỪ CẦN SỬA";
			}
			return "KẾT QUẢ QUÉT";
		}
	}

	public string ChinhtaStatsText
	{
		get
		{
			return _chinhtaStatsText;
		}
		set
		{
			SetProperty(ref _chinhtaStatsText, value, "ChinhtaStatsText");
		}
	}

	public ICommand ChinhtaScanCommand { get; private set; }

	public ICommand ChinhtaCancelCommand { get; private set; }

	public ICommand ChinhtaApplyAllMistakesCommand { get; private set; }

	public ICommand ChinhtaClearHighlightsCommand { get; private set; }

	public ICommand ChinhtaOpenDictionaryCommand { get; private set; }

	public ICommand ChinhtaAddWordCommand { get; private set; }

	public ICommand ChinhtaAddWrongWordCommand { get; private set; }

	public ICommand SetChinhtaHybridModeCommand { get; private set; }

	public ICommand SetChinhtaUltraModeCommand { get; private set; }

	public ICommand StandardizeAllCommand { get; private set; }

	public ICommand StandardizeSelectionCommand { get; private set; }

	public ICommand StandardizeAITextCommand { get; private set; }

	public ICommand InsertHeaderCommand { get; private set; }

	public ICommand InsertDocTitleCommand { get; private set; }

	public ICommand InsertSignerCommand { get; private set; }

	public ICommand InsertSpecialMarkCommand { get; private set; }

	public ICommand OpenWordShortcutsCommand { get; private set; }

	public ICommand OpenPersonalizationCommand { get; private set; }

	public ICommand OpenLicenseCommand { get; private set; }

	public ICommand OpenPageMarginCommand { get; private set; }

	public ICommand ApplyQuickMarginsCommand { get; private set; }

	public ICommand PresetND30MinCommand { get; private set; }

	public ICommand PresetND30NormCommand { get; private set; }

	public ICommand PresetHD05Command { get; private set; }

	public ObservableCollection<AgencyProfile> SavedAgencies { get; } = new ObservableCollection<AgencyProfile>();

	public AgencyProfile SelectedAgency
	{
		get
		{
			return _selectedAgency;
		}
		set
		{
			SetProperty(ref _selectedAgency, value, "SelectedAgency");
		}
	}

	public ObservableCollection<DocTitleProfile> SavedDocTitles { get; } = new ObservableCollection<DocTitleProfile>();

	public DocTitleProfile SelectedDocTitle
	{
		get
		{
			return _selectedDocTitle;
		}
		set
		{
			SetProperty(ref _selectedDocTitle, value, "SelectedDocTitle");
		}
	}

	public ObservableCollection<SignerProfile> SavedSigners { get; } = new ObservableCollection<SignerProfile>();

	public SignerProfile SelectedSigner
	{
		get
		{
			return _selectedSigner;
		}
		set
		{
			SetProperty(ref _selectedSigner, value, "SelectedSigner");
		}
	}

	public ObservableCollection<SpecialMarkProfile> SavedSpecialMarks { get; } = new ObservableCollection<SpecialMarkProfile>();

	public SpecialMarkProfile SelectedSpecialMark
	{
		get
		{
			return _selectedSpecialMark;
		}
		set
		{
			SetProperty(ref _selectedSpecialMark, value, "SelectedSpecialMark");
		}
	}

	static TaskPaneViewModel()
	{
		BrushBadgeBgNormal = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FBECEF"));
		BrushBadgeBorderNormal = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F3CFD8"));
		BrushIconNormal = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#AE1C3F"));
		BrushTextNormal = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#0F172A"));
		BrushBadgeBgError = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FEF2F2"));
		BrushBadgeBorderError = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FECACA"));
		BrushIconError = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#DC2626"));
		BrushTextError = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#DC2626"));
		BrushBadgeBgParty = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FEF2F2"));
		BrushTextParty = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#B91C1C"));
		BrushBadgeBgUser = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F1F5F9"));
		BrushTextUser = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#475569"));
		BrushBadgeBgNormal.Freeze();
		BrushBadgeBorderNormal.Freeze();
		BrushIconNormal.Freeze();
		BrushTextNormal.Freeze();
		BrushBadgeBgError.Freeze();
		BrushBadgeBorderError.Freeze();
		BrushIconError.Freeze();
		BrushTextError.Freeze();
		BrushBadgeBgParty.Freeze();
		BrushTextParty.Freeze();
		BrushBadgeBgUser.Freeze();
		BrushTextUser.Freeze();
	}

	[DllImport("user32.dll")]
	[return: MarshalAs(UnmanagedType.Bool)]
	private static extern bool EnableWindow(IntPtr hWnd, [MarshalAs(UnmanagedType.Bool)] bool bEnable);

	[DllImport("user32.dll")]
	[return: MarshalAs(UnmanagedType.Bool)]
	private static extern bool IsWindowEnabled(IntPtr hWnd);

	[DllImport("user32.dll")]
	private static extern bool SetForegroundWindow(IntPtr hWnd);

	[DllImport("user32.dll")]
	private static extern void DisableProcessWindowsGhosting();

	public void ApplyRulePackConfigToTaskPane(RulePackType rulePack, string configId = null)
	{
		try
		{
			UserPersonalization obj = _repo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			obj.EnsureDefaultRulePacks();
			RulePackConfig rulePackConfigFor = obj.GetRulePackConfigFor(rulePack, configId);
			if (rulePackConfigFor != null)
			{
				RulePackConfig rulePackConfig = rulePackConfigFor.Clone();
				RulePackComplianceValidator.SanitizeSafeBounds(rulePackConfig);
				_isApplyingConfig = true;
				try
				{
					MarginTopMm = rulePackConfig.MarginTopMm;
					MarginBottomMm = rulePackConfig.MarginBottomMm;
					MarginLeftMm = rulePackConfig.MarginLeftMm;
					MarginRightMm = rulePackConfig.MarginRightMm;
					MarginGutterMm = rulePackConfig.MarginGutterMm;
					IsOrientationPortrait = rulePackConfig.IsPortrait;
					return;
				}
				finally
				{
					_isApplyingConfig = false;
				}
			}
		}
		catch
		{
		}
	}

	public void SaveCurrentTaskPaneMarginsToRulePackConfig()
	{
		if (_isApplyingConfig)
		{
			return;
		}
		try
		{
			UserPersonalization userPersonalization = _repo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			userPersonalization.EnsureDefaultRulePacks();
			RulePackConfig rulePackConfigFor = userPersonalization.GetRulePackConfigFor(SelectedRulePack, SelectedRulePackId);
			if (rulePackConfigFor != null)
			{
				rulePackConfigFor.MarginTopMm = MarginTopMm;
				rulePackConfigFor.MarginBottomMm = MarginBottomMm;
				rulePackConfigFor.MarginLeftMm = MarginLeftMm;
				rulePackConfigFor.MarginRightMm = MarginRightMm;
				rulePackConfigFor.MarginGutterMm = MarginGutterMm;
				rulePackConfigFor.IsPortrait = IsOrientationPortrait;
				RulePackComplianceValidator.SanitizeSafeBounds(rulePackConfigFor);
				userPersonalization.ActiveRulePackId = rulePackConfigFor.Id;
				userPersonalization.ActiveRulePack = rulePackConfigFor.BaseType;
				_repo.SavePersonalization(userPersonalization);
				try
				{
					_engine?.UpdatePersonalization(userPersonalization);
					return;
				}
				catch
				{
					return;
				}
			}
		}
		catch
		{
		}
	}

	private void ExecuteSelectAllOptions()
	{
		OptPageSetup = true;
		OptFontAndSize = true;
		OptParagraphSpacing = true;
		OptHeaderBlock = true;
		OptTitleAndSubject = true;
		OptSignatureBlock = true;
		OptTables = true;
		OptPageNumbers = true;
		OptPunctuationAndSpaces = true;
		OptItalicQuotes = true;
		OptAntiRunt = true;
		OptRemoveBlankPages = true;
		OptFormulas = true;
		OptCleanAIText = true;
		StatusMessage = "Đã tích chọn toàn bộ 14 chức năng chuẩn hóa.";
	}

	private void ExecuteUnselectAllOptions()
	{
		OptPageSetup = false;
		OptFontAndSize = false;
		OptParagraphSpacing = false;
		OptHeaderBlock = false;
		OptTitleAndSubject = false;
		OptSignatureBlock = false;
		OptTables = false;
		OptPageNumbers = false;
		OptPunctuationAndSpaces = false;
		OptItalicQuotes = false;
		OptAntiRunt = false;
		OptRemoveBlankPages = false;
		OptFormulas = false;
		OptCleanAIText = false;
		StatusMessage = "Đã bỏ chọn toàn bộ. Hãy tích chọn từng chức năng theo nhu cầu.";
	}

	private void ExecuteSelectStandardOptions()
	{
		OptPageSetup = true;
		OptFontAndSize = true;
		OptParagraphSpacing = true;
		OptHeaderBlock = true;
		OptTitleAndSubject = true;
		OptSignatureBlock = true;
		OptTables = true;
		OptPageNumbers = true;
		OptPunctuationAndSpaces = true;
		OptItalicQuotes = false;
		OptAntiRunt = false;
		OptRemoveBlankPages = true;
		OptFormulas = false;
		OptCleanAIText = false;
		StatusMessage = "Đã chọn bộ chức năng chuẩn hóa thể thức mặc định.";
	}

	private void LoadChinhtaScanMode()
	{
		try
		{
			UserPersonalization userPersonalization = _repo?.LoadPersonalization();
			if (userPersonalization != null && string.Equals(userPersonalization.ChinhtaScanMode, "ultra", StringComparison.OrdinalIgnoreCase))
			{
				_chinhtaScanMode = "ultra";
			}
			else
			{
				_chinhtaScanMode = "hybrid";
			}
		}
		catch
		{
			_chinhtaScanMode = "hybrid";
		}
	}

	private void SaveChinhtaScanMode(string mode)
	{
		try
		{
			UserPersonalization userPersonalization = _repo?.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			if (!string.Equals(userPersonalization.ChinhtaScanMode, mode, StringComparison.OrdinalIgnoreCase))
			{
				userPersonalization.ChinhtaScanMode = mode;
				_repo?.SavePersonalization(userPersonalization);
			}
		}
		catch
		{
		}
	}

	public TaskPaneViewModel()
	{
		_dispatcher = Dispatcher.CurrentDispatcher;
		_engine = new WordFormatEngine();
		_repo = new JsonProfileRepository();
		InitRulePackOptions();
		ApplyRulePackConfigToTaskPane(SelectedRulePack);
		ReloadFormatBlockTemplates();
		InitPrintLayoutOptions();
		InitCommands();
		InitChinhtaClient();
		RefreshLicenseStatus();
		WordFormatEngine engine = _engine;
		Action<int, int, string> value = delegate(int current, int total, string msg)
		{
			ProgressValue = (int)((float)current / (float)Math.Max(total, 1) * 100f);
			StatusMessage = msg;
		};
		engine.ProgressChanged += value;
		RunOnUIThread(delegate
		{
			AutoDetectRulePackForActiveDocument();
		});
	}

	public void InitRulePackOptions()
	{
		List<RulePackOption> list = new List<RulePackOption>();
		string savedActiveId = null;
		try
		{
			UserPersonalization userPersonalization = _repo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			userPersonalization.EnsureDefaultRulePacks();
			savedActiveId = userPersonalization.ActiveRulePackId;
			foreach (RulePackConfig rulePackConfig in userPersonalization.RulePackConfigs)
			{
				list.Add(new RulePackOption
				{
					Id = rulePackConfig.Id,
					Type = rulePackConfig.BaseType,
					Title = rulePackConfig.Name,
					Subtitle = rulePackConfig.Description
				});
			}
		}
		catch
		{
			list.Add(new RulePackOption
			{
				Id = "ND30_2020",
				Type = RulePackType.ND30_2020,
				Title = "1. Văn bản Hành chính (NĐ 30/2020)",
				Subtitle = "Font Times New Roman 14pt, giãn dòng 1.15, lề 20-20-30-15/20mm"
			});
			list.Add(new RulePackOption
			{
				Id = "HD05_VPTW",
				Type = RulePackType.HD05_VPTW,
				Title = "2. Văn bản Đảng (HD 05-HD/VPTW)",
				Subtitle = "Font 14pt, giãn dòng Exactly 20pt, trích yếu 5 gạch"
			});
		}
		RulePackOptions = list;
		OnPropertyChanged("RulePackOptions");
		if (RulePackOptions.Count > 0)
		{
			RulePackOption rulePackOption = ((!string.IsNullOrWhiteSpace(_selectedRulePackId)) ? RulePackOptions.FirstOrDefault((RulePackOption o) => string.Equals(o.Id, _selectedRulePackId, StringComparison.OrdinalIgnoreCase)) : null) ?? ((!string.IsNullOrWhiteSpace(savedActiveId)) ? RulePackOptions.FirstOrDefault((RulePackOption o) => string.Equals(o.Id, savedActiveId, StringComparison.OrdinalIgnoreCase) && o.Type == SelectedRulePack) : null) ?? RulePackOptions.FirstOrDefault((RulePackOption o) => o.Type == SelectedRulePack) ?? RulePackOptions[0];
			if (rulePackOption.Type != SelectedRulePack)
			{
				_selectedRulePackId = rulePackOption.Id;
				SelectedRulePack = rulePackOption.Type;
			}
			else if (!string.Equals(_selectedRulePackId, rulePackOption.Id, StringComparison.OrdinalIgnoreCase))
			{
				_selectedRulePackId = rulePackOption.Id;
				OnPropertyChanged("SelectedRulePackId");
				ApplyRulePackConfigToTaskPane(SelectedRulePack, _selectedRulePackId);
			}
			else
			{
				ApplyRulePackConfigToTaskPane(SelectedRulePack, _selectedRulePackId);
			}
			OnPropertyChanged("SelectedRulePackId");          // danh sách vừa thay mới: ô chọn phải chọn lại
		}
	}

	public void ReloadAllPersonalization()
	{
		try
		{
			UserPersonalization personalization = _repo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			_engine?.UpdatePersonalization(personalization);
		}
		catch
		{
		}
		InitRulePackOptions();
		ReloadFormatBlockTemplates();
	}

	private void InitPrintLayoutOptions()
	{
		PrintLayoutOptions = new List<PrintLayoutOption>
		{
			new PrintLayoutOption
			{
				Type = PrintLayoutMode.SingleSided,
				Title = "Gửi file (1 mặt: Lề đơn)",
				Subtitle = "Lề cố định mọi trang (Trái 30, Phải 15/20mm). Chuẩn gửi mạng, xem trên máy."
			},
			new PrintLayoutOption
			{
				Type = PrintLayoutMode.TwoSidedMirror,
				Title = "In 2 mặt (Đối xứng)",
				Subtitle = "Mirror Margins: Lề gáy so le mặt trước và mặt sau theo HĐ 05/BCA/NĐ 30."
			}
		};
		SelectedPrintLayout = PrintLayoutMode.SingleSided;
	}

	private void InitCommands()
	{
		SwitchToFormatTabCommand = new RelayCommand((Action)delegate
		{
			SelectedTabIndex = 0;
		}, (Func<bool>)null);
		SwitchToSpellCheckTabCommand = new RelayCommand((Action)delegate
		{
			SelectedTabIndex = 1;
		}, (Func<bool>)null);
		ChinhtaScanCommand = new RelayCommand(ExecuteChinhtaScan, () => CanExecuteChinhtaScan);
		ChinhtaCancelCommand = new RelayCommand(ExecuteChinhtaCancel, () => CanCancelChinhtaScan);
		ChinhtaApplyAllMistakesCommand = new RelayCommand(ExecuteApplyAllChinhtaMistakes, () => CanApplyAllChinhtaMistakes);
		ChinhtaClearHighlightsCommand = new RelayCommand(ExecuteChinhtaClearHighlights);
		ChinhtaOpenDictionaryCommand = new RelayCommand(ExecuteChinhtaOpenDictionary);
		ChinhtaAddWordCommand = new RelayCommand(ExecuteChinhtaAddWord);
		ChinhtaAddWrongWordCommand = new RelayCommand(ExecuteChinhtaAddWrongWord);
		SetChinhtaHybridModeCommand = new RelayCommand(delegate
		{
			ChinhtaScanMode = "hybrid";
		}, () => !IsChinhtaScanning);
		SetChinhtaUltraModeCommand = new RelayCommand(delegate
		{
			ChinhtaScanMode = "ultra";
		}, () => !IsChinhtaScanning);
		StandardizeAllCommand = new RelayCommand(ExecuteStandardizeAll, () => CanExecuteActions);
		StandardizeSelectionCommand = new RelayCommand(ExecuteStandardizeSelection, () => CanExecuteActions);
		StandardizeAITextCommand = new RelayCommand(ExecuteStandardizeAIText, () => CanExecuteActions);
		CheckFormatCommand = new RelayCommand(ExecuteCheckFormat, () => CanExecuteActions);
		InsertHeaderCommand = new RelayCommand(ExecuteInsertHeader, () => CanExecuteActions);
		InsertDocTitleCommand = new RelayCommand(ExecuteInsertDocTitle, () => CanExecuteActions);
		InsertSignerCommand = new RelayCommand(ExecuteInsertSigner, () => CanExecuteActions);
		InsertSpecialMarkCommand = new RelayCommand(ExecuteInsertSpecialMark, () => CanExecuteActions);
		OpenWordShortcutsCommand = new RelayCommand(ExecuteOpenWordShortcuts);
		OpenPersonalizationCommand = new RelayCommand(ExecuteOpenPersonalization);
		OpenQuickGuideCommand = new RelayCommand((Action)delegate
		{
			ShowQuickGuideDialog();
		}, (Func<bool>)null);
		OpenFormatConfigGuideCommand = new RelayCommand((Action)delegate
		{
			ShowQuickGuideDialog();
		}, (Func<bool>)null);
		OpenTemplateManageGuideCommand = new RelayCommand((Action)delegate
		{
			ShowQuickGuideDialog(1);
		}, (Func<bool>)null);
		DismissFirstRunBannerCommand = new RelayCommand(ExecuteDismissFirstRunBanner);
		OpenLicenseCommand = new RelayCommand(ExecuteOpenLicense);
		OpenFeedbackCommand = new RelayCommand(ExecuteOpenFeedback);
		OpenPageMarginCommand = new RelayCommand(ExecuteOpenPageMargin);
		ApplyQuickMarginsCommand = new RelayCommand(ExecuteApplyQuickMargins, () => CanExecuteActions);
		PresetND30MinCommand = new RelayCommand(ExecutePresetND30Min);
		PresetND30NormCommand = new RelayCommand(ExecutePresetND30Norm);
		PresetHD05Command = new RelayCommand(ExecutePresetHD05);
		AutoDetectRulePackCommand = new RelayCommand((Action)delegate
		{
			AutoDetectRulePackForActiveDocument(isExplicitUserRequest: true);
		}, (Func<bool>)null);
		SelectAllOptionsCommand = new RelayCommand(ExecuteSelectAllOptions);
		UnselectAllOptionsCommand = new RelayCommand(ExecuteUnselectAllOptions);
		SelectStandardOptionsCommand = new RelayCommand(ExecuteSelectStandardOptions);
	}

	public StandardizeOptions BuildCurrentStandardizeOptions(bool includePageSetup = true)
	{
		return new StandardizeOptions
		{
			PageSetup = (includePageSetup && OptPageSetup),
			FontAndSize = OptFontAndSize,
			ParagraphSpacing = OptParagraphSpacing,
			HeaderBlock = OptHeaderBlock,
			TitleAndSubject = OptTitleAndSubject,
			SignatureBlock = OptSignatureBlock,
			Tables = OptTables,
			PageNumbers = OptPageNumbers,
			PunctuationAndSpaces = OptPunctuationAndSpaces,
			ItalicQuotes = OptItalicQuotes,
			AntiRunt = OptAntiRunt,
			RemoveBlankPages = OptRemoveBlankPages,
			Formulas = OptFormulas,
			CleanAIText = OptCleanAIText
		};
	}

	private void ExecuteCheckFormat()
	{
		if (OpenFormatInspectionAction != null)
		{
			OpenFormatInspectionAction();
			return;
		}
		Document document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
		if (document == null)
		{
			StatusMessage = "Vui lòng mở một tài liệu Word để kiểm tra thể thức.";
			return;
		}
		try
		{
			IntPtr value = ((GetWordHwnd != null) ? GetWordHwnd() : IntPtr.Zero);
			UserPersonalization personalization = _repo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			FormatInspectionWindow.ShowInspection(document, SelectedRulePack, SelectedPrintLayout, value, personalization);
		}
		catch (Exception ex)
		{
			StatusMessage = "Lỗi khởi chạy kiểm tra thể thức: " + ex.Message;
		}
	}

	private void ExecuteOpenPageMargin()
	{
		if (OpenPageMarginDialogAction != null)
		{
			OpenPageMarginDialogAction();
		}
	}

	private void ExecutePresetND30Min()
	{
		MarginTopMm = 20f;
		MarginBottomMm = 20f;
		MarginLeftMm = 30f;
		MarginRightMm = 15f;
		MarginGutterMm = 0f;
		SelectedRulePack = RulePackType.ND30_2020;
		StatusMessage = "Đã chọn lề chuẩn NĐ 30: 20-20-30-15 mm";
	}

	private void ExecutePresetND30Norm()
	{
		MarginTopMm = 20f;
		MarginBottomMm = 20f;
		MarginLeftMm = 30f;
		MarginRightMm = 20f;
		MarginGutterMm = 0f;
		SelectedRulePack = RulePackType.ND30_2020;
		StatusMessage = "Đã chọn lề chuẩn NĐ 30: 20-20-30-20 mm";
	}

	private void ExecutePresetHD05()
	{
		MarginTopMm = 20f;
		MarginBottomMm = 20f;
		MarginLeftMm = 30f;
		MarginRightMm = 15f;
		MarginGutterMm = 0f;
		SelectedRulePack = RulePackType.HD05_VPTW;
		StatusMessage = "Đã chọn lề chuẩn Đảng HD 05: 20-20-30-15 mm";
	}

	private void ExecuteApplyQuickMargins()
	{
		if (GetActiveDocument == null)
		{
			return;
		}
		if (!(GetActiveDocument() is Document document))
		{
			StatusMessage = "Vui lòng mở một tài liệu Word để căn lề.";
			return;
		}
		try
		{
			bool flag = SelectedPrintLayout == PrintLayoutMode.TwoSidedMirror;
			WordToolEngine.ApplyCustomPageMargins(document, MarginTopMm, MarginBottomMm, MarginLeftMm, MarginRightMm, MarginHeaderMm, MarginFooterMm, !IsOrientationPortrait, false, flag, MarginGutterMm, 0, "A4", 210f, 297f);
			StatusMessage = string.Format("Đã căn lề ({0}-{1}-{2}-{3} mm{4}) thành công!", MarginTopMm, MarginBottomMm, MarginLeftMm, MarginRightMm, (MarginGutterMm > 0f) ? $", gáy {MarginGutterMm}mm" : "");
		}
		catch (Exception ex)
		{
			StatusMessage = "Lỗi khi căn lề: " + ex.Message;
		}
	}

	private void ExecuteOpenWordShortcuts()
	{
		try
		{
			WordShortcutsDialog.ShowShortcuts((IntPtr)0);
		}
		catch (Exception ex)
		{
			Trace.WriteLine("ExecuteOpenWordShortcuts Error: " + ex.Message);
		}
	}

	private void ExecuteOpenPersonalization()
	{
		if (OpenPersonalizationDialogAction != null)
		{
			OpenPersonalizationDialogAction();
			InitRulePackOptions();
			ApplyRulePackConfigToTaskPane(SelectedRulePack);
			ReloadFormatBlockTemplates();
		}
	}

	public void CheckFirstRunGuide()
	{
		if (_hasCheckedFirstRunGuide)
		{
			return;
		}
		_hasCheckedFirstRunGuide = true;
		try
		{
			if (!(_repo.LoadPersonalization() ?? UserPersonalization.CreateDefault()).FirstRunGuideDismissed)
			{
				IsFirstRunBannerVisible = true;
				System.Windows.Application.Current?.Dispatcher?.BeginInvoke((Action)delegate
				{
					if (WordModalDialogGuard.IsWordModalDialogOrMenuOpen((IntPtr)0, (IntPtr)0))
					{
						_hasCheckedFirstRunGuide = false;
					}
					else
					{
						ShowQuickGuideDialog();
					}
				}, DispatcherPriority.Background);
			}
		}
		catch
		{
		}
	}

	private void ExecuteDismissFirstRunBanner()
	{
		IsFirstRunBannerVisible = false;
		try
		{
			UserPersonalization userPersonalization = _repo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			userPersonalization.FirstRunGuideDismissed = true;
			_repo.SavePersonalization(userPersonalization);
		}
		catch
		{
		}
	}

	public void ShowQuickGuideDialog(int initialTabIndex = 0)
	{
		try
		{
			QuickGuideDialog quickGuideDialog = new QuickGuideDialog(initialTabIndex);
			IntPtr intPtr = GetWordHwnd?.Invoke() ?? IntPtr.Zero;
			if (intPtr != IntPtr.Zero)
			{
				try
				{
					new WindowInteropHelper(quickGuideDialog).Owner = intPtr;
				}
				catch
				{
				}
			}
			quickGuideDialog.OpenFormatConfigAction = delegate
			{
				if (OpenPersonalizationSectionAction != null)
				{
					OpenPersonalizationSectionAction(0);
					InitRulePackOptions();
					ApplyRulePackConfigToTaskPane(SelectedRulePack);
					ReloadFormatBlockTemplates();
				}
				else
				{
					ExecuteOpenPersonalization();
				}
			};
			quickGuideDialog.OpenAgencyManageAction = delegate
			{
				if (OpenPersonalizationSectionAction != null)
				{
					OpenPersonalizationSectionAction(1);
					InitRulePackOptions();
					ApplyRulePackConfigToTaskPane(SelectedRulePack);
					ReloadFormatBlockTemplates();
				}
				else
				{
					ExecuteOpenPersonalization();
				}
			};
			quickGuideDialog.OpenTemplateLibraryAction = delegate
			{
				OpenTemplateLibraryAction?.Invoke();
			};
			quickGuideDialog.DismissCallback = delegate(bool dontShowAgain)
			{
				if (dontShowAgain)
				{
					ExecuteDismissFirstRunBanner();
				}
			};
			quickGuideDialog.ShowDialog();
		}
		catch (Exception ex)
		{
			Trace.WriteLine("ShowQuickGuideDialog error: " + ex);
		}
	}

	private void ExecuteOpenLicense()
	{
		if (OpenLicenseDialogAction != null)
		{
			OpenLicenseDialogAction();
		}
	}

	private void ExecuteOpenFeedback()
	{
		if (OpenFeedbackDialogAction != null)
		{
			OpenFeedbackDialogAction();
		}
	}

	public void RefreshLicenseStatus()
	{
		IsLicenseValid = true;
		LicenseStatusBadge = "Thông tin phần mềm";
	}

	public bool EnsureLicenseValid()
	{
		IsLicenseValid = true;
		return true;
	}

	private void ExecuteStandardizeAll()
	{
		if (!EnsureLicenseValid() || GetActiveDocument == null)
		{
			return;
		}
		Document document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
		if (document == null)
		{
			StatusMessage = "Vui lòng mở một tài liệu Word để chuẩn hóa.";
			return;
		}
		string documentIdentity = GetDocumentIdentity(document);
		if (!string.IsNullOrEmpty(documentIdentity) && !_userManuallySelectedRules.ContainsKey(documentIdentity))
		{
			AutoDetectRulePackForActiveDocument(isExplicitUserRequest: false, document);
		}
		try
		{
			DisableProcessWindowsGhosting();
		}
		catch
		{
		}
		try
		{
			WordFormatEngine.SafelyExitTableSelection(document);
		}
		catch
		{
		}
		IsProcessing = true;
		ProgressValue = 0;
		StatusMessage = "Bắt đầu chuẩn hóa toàn văn bản...";
		IntPtr intPtr = IntPtr.Zero;
		try
		{
			if (GetWordHwnd != null)
			{
				intPtr = GetWordHwnd();
			}
			if (intPtr == IntPtr.Zero)
			{
				try
				{
					intPtr = (IntPtr)HnaVB.WordEngine.Interop.WordWindow.Hwnd(document.Application.ActiveWindow);
				}
				catch
				{
				}
			}
			if (intPtr == IntPtr.Zero)
			{
				intPtr = Process.GetCurrentProcess().MainWindowHandle;
			}
		}
		catch
		{
		}
		ProgressDialogHost progressHost = null;
		try
		{
			progressHost = ProgressDialogHost.Start("Chuẩn hoá VB: Đang Chuẩn Hóa Toàn Văn Bản", "Đang khởi tạo cấu hình chuẩn hóa...", intPtr, allowCancel: true);
		}
		catch
		{
		}
		try
		{
			using (OperationProgress.Begin(delegate(int pct, string msg)
			{
				if (progressHost != null)
				{
					progressHost.Update(pct, msg);
				}
			}, () => progressHost != null && progressHost.IsCancelRequested))
			{
				using (new ScreenFreezeScope(document.Application))
				{
					using (new SafeUndoScope(document.Application, "HNA Văn bản Chuẩn Hóa Toàn Văn Bản"))
					{
						if (BuildCurrentStandardizeOptions().IsEmpty)
						{
							StatusMessage = "Vui lòng tích chọn ít nhất 1 chức năng chuẩn hóa trước khi thực hiện.";
							return;
						}
						if (OptPageSetup)
						{
							progressHost?.Update(10, "Đang áp dụng căn lề trang và khổ giấy...");
							try
							{
								bool flag = SelectedPrintLayout == PrintLayoutMode.TwoSidedMirror;
								WordToolEngine.ApplyCustomPageMargins(document, MarginTopMm, MarginBottomMm, MarginLeftMm, MarginRightMm, MarginHeaderMm, MarginFooterMm, !IsOrientationPortrait, false, flag, MarginGutterMm, 0, "A4", 210f, 297f);
							}
							catch
							{
							}
						}
						StandardizeOptions standardizeOptions = BuildCurrentStandardizeOptions(includePageSetup: false);
						FormattingResult formattingResult = _engine.StandardizeDocument(document, (RulePackType?)SelectedRulePack, (PrintLayoutMode?)SelectedPrintLayout, false, standardizeOptions, SelectedRulePackId);
						if (formattingResult.Success)
						{
							progressHost?.Update(100, "Hoàn tất chuẩn hóa theo các chức năng đã chọn!");
							StatusMessage = formattingResult.Message;
							ProgressValue = 100;
						}
						else
						{
							StatusMessage = "Lỗi: " + formattingResult.Message;
						}
					}
				}
			}
		}
		catch (OperationCancelledByUserException)
		{
			StatusMessage = "Đã dừng chuẩn hóa theo yêu cầu người dùng.";
		}
		catch (Exception ex2)
		{
			StatusMessage = "Lỗi ngoại lệ: " + ex2.Message;
		}
		finally
		{
			if (progressHost != null)
			{
				try
				{
					progressHost.Dispose();
				}
				catch
				{
				}
			}
			IsProcessing = false;
		}
	}

	private void ExecuteStandardizeSelection()
	{
		if (!EnsureLicenseValid() || GetActiveSelection == null)
		{
			return;
		}
		Selection selection = ((GetActiveSelection != null) ? (GetActiveSelection() as Selection) : null);
		if (selection == null)
		{
			StatusMessage = "Vui lòng chọn vùng văn bản cần chuẩn hóa.";
			return;
		}
		try
		{
			DisableProcessWindowsGhosting();
		}
		catch
		{
		}
		IsProcessing = true;
		ProgressValue = 0;
		StatusMessage = "Đang chuẩn hóa vùng chọn...";
		try
		{
			_ = selection.Range.Duplicate;
		}
		catch
		{
		}
		IntPtr ownerHwnd = IntPtr.Zero;
		try
		{
			ownerHwnd = Process.GetCurrentProcess().MainWindowHandle;
		}
		catch
		{
		}
		ProgressDialogHost progressHost = null;
		try
		{
			progressHost = ProgressDialogHost.Start("Chuẩn hoá VB: Đang Chuẩn Hóa Vùng Chọn", "Đang chuẩn hóa vùng chọn...", ownerHwnd, allowCancel: true);
		}
		catch
		{
		}
		try
		{
			using (OperationProgress.Begin(delegate(int pct, string msg)
			{
				if (progressHost != null)
				{
					progressHost.Update(pct, msg);
				}
			}, () => progressHost != null && progressHost.IsCancelRequested))
			{
				using (new ScreenFreezeScope(selection.Application))
				{
					using (new SafeUndoScope(selection.Application, "HNA Văn bản Chuẩn Hóa Vùng Chọn"))
					{
						StandardizeOptions standardizeOptions = BuildCurrentStandardizeOptions(includePageSetup: false);
						FormattingResult formattingResult = _engine.StandardizeSelection(selection, (RulePackType?)SelectedRulePack, standardizeOptions);
						if (formattingResult.Success)
						{
							progressHost?.Update(100, "Hoàn tất chuẩn hóa vùng chọn!");
							StatusMessage = formattingResult.Message;
							ProgressValue = 100;
						}
						else
						{
							StatusMessage = "Lỗi: " + formattingResult.Message;
						}
					}
				}
			}
		}
		catch (OperationCancelledByUserException)
		{
			StatusMessage = "Đã dừng chuẩn hóa theo yêu cầu người dùng.";
		}
		catch (Exception ex2)
		{
			StatusMessage = "Lỗi ngoại lệ: " + ex2.Message;
		}
		finally
		{
			if (progressHost != null)
			{
				try
				{
					progressHost.Dispose();
				}
				catch
				{
				}
			}
			IsProcessing = false;
		}
	}

	private void ExecuteStandardizeAIText()
	{
		if (!EnsureLicenseValid() || GetActiveDocument == null)
		{
			return;
		}
		Document document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
		if (document == null)
		{
			StatusMessage = "Vui lòng mở một tài liệu Word để chuẩn hóa.";
			return;
		}
		string documentIdentity = GetDocumentIdentity(document);
		if (!string.IsNullOrEmpty(documentIdentity) && !_userManuallySelectedRules.ContainsKey(documentIdentity))
		{
			AutoDetectRulePackForActiveDocument(isExplicitUserRequest: false, document);
		}
		Selection selection = ((GetActiveSelection != null) ? (GetActiveSelection() as Selection) : null);
		Range range = null;
		range = ((selection == null || selection.Type != WdSelectionType.wdSelectionNormal || selection.Start == selection.End || selection.Range == null || selection.Range.Characters.Count <= 1) ? document.Content : selection.Range);
		IsProcessing = true;
		ProgressValue = 0;
		StatusMessage = "Đang chuẩn hóa văn bản do AI tạo...";
		try
		{
			WordToolEngine.StandardizeAIText(document, range, (Action<int, string>)delegate(int pct, string msg)
			{
				ProgressValue = pct;
				StatusMessage = msg;
			});
			StatusMessage = "Đã hoàn tất chuẩn hóa văn bản do AI tạo thành công!";
			ProgressValue = 100;
		}
		catch (Exception ex)
		{
			StatusMessage = "Lỗi khi chuẩn hóa văn bản AI: " + ex.Message;
		}
		finally
		{
			IsProcessing = false;
		}
	}

	public void ReloadFormatBlockTemplates()
	{
		try
		{
			UserPersonalization p = _repo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			SavedAgencies.Clear();
			List<AgencyProfile> list = ((p.AgenciesCustom != null && p.AgenciesCustom.Count > 0) ? p.AgenciesCustom : ((p.AgenciesAdmin != null && p.AgenciesAdmin.Count > 0) ? p.AgenciesAdmin : null));
			if (list == null || list.Count == 0)
			{
				list = p.AgenciesCustom ?? new List<AgencyProfile>();
			}
			if (list.Count == 0)
			{
				list = new List<AgencyProfile>
				{
					new AgencyProfile
					{
						Id = "default_agency",
						Alias = "Cơ quan hành chính chuẩn",
						AgencyName = "UBND TỈNH / THÀNH PHỐ",
						Location = "Hà Nội"
					}
				};
			}
			foreach (AgencyProfile item in list)
			{
				if (string.IsNullOrEmpty(item.Alias))
				{
					item.Alias = item.AgencyName;
				}
				SavedAgencies.Add(item);
			}
			SelectedAgency = SavedAgencies.FirstOrDefault((AgencyProfile a) => a.Id == p.SelectedAgencyId) ?? SavedAgencies.FirstOrDefault();
			SavedDocTitles.Clear();
			List<DocTitleProfile> docTitles = p.DocTitles;
			if (docTitles != null && docTitles.Count > 0)
			{
				foreach (DocTitleProfile item2 in docTitles)
				{
					if (string.IsNullOrEmpty(item2.Alias))
					{
						item2.Alias = item2.DocType + ": " + item2.Subject;
					}
					SavedDocTitles.Add(item2);
				}
			}
			else
			{
				SavedDocTitles.Add(new DocTitleProfile
				{
					Id = "dt_qd",
					Alias = "QUYẾT ĐỊNH - Ban hành quy chế",
					DocType = "QUYẾT ĐỊNH",
					Subject = "Về việc ban hành quy chế làm việc"
				});
				SavedDocTitles.Add(new DocTitleProfile
				{
					Id = "dt_tt",
					Alias = "TỜ TRÌNH - Phê duyệt kế hoạch",
					DocType = "TỜ TRÌNH",
					Subject = "Về việc phê duyệt kế hoạch công tác năm"
				});
				SavedDocTitles.Add(new DocTitleProfile
				{
					Id = "dt_cv",
					Alias = "CÔNG VĂN - Phối hợp công tác",
					DocType = "CÔNG VĂN",
					Subject = "V/v phối hợp triển khai nhiệm vụ"
				});
			}
			SelectedDocTitle = SavedDocTitles.FirstOrDefault();
			SavedSigners.Clear();
			List<SignerProfile> list2 = ((p.SignersCustom != null && p.SignersCustom.Count > 0) ? p.SignersCustom : ((p.SignersAdmin != null && p.SignersAdmin.Count > 0) ? p.SignersAdmin : ((p.Signers != null && p.Signers.Count > 0) ? p.Signers : null)));
			if (list2 == null || list2.Count == 0)
			{
				list2 = p.SignersCustom ?? new List<SignerProfile>();
			}
			if (list2.Count == 0)
			{
				list2 = new List<SignerProfile>
				{
					new SignerProfile
					{
						Id = "sig_default",
						Alias = "Thủ trưởng (Giám đốc)",
						Position = "GIÁM ĐỐC",
						FullName = "Nguyễn Văn A",
						RecipientList = "- Như trên;\n- Lưu: VT."
					}
				};
			}
			foreach (SignerProfile item3 in list2)
			{
				if (string.IsNullOrEmpty(item3.Alias))
				{
					item3.Alias = item3.Position + " - " + item3.FullName;
				}
				SavedSigners.Add(item3);
			}
			SelectedSigner = SavedSigners.FirstOrDefault((SignerProfile s) => s.Id == p.SelectedSignerId) ?? SavedSigners.FirstOrDefault();
			SavedSpecialMarks.Clear();
			List<SpecialMarkProfile> specialMarks = p.SpecialMarks;
			if (specialMarks != null && specialMarks.Count > 0)
			{
				foreach (SpecialMarkProfile item4 in specialMarks)
				{
					if (string.IsNullOrEmpty(item4.Alias))
					{
						item4.Alias = item4.MarkText;
					}
					SavedSpecialMarks.Add(item4);
				}
			}
			else
			{
				SavedSpecialMarks.Add(new SpecialMarkProfile
				{
					Id = "sm_mat",
					Alias = "MẬT (Chữ đỏ viền khung)",
					MarkText = "MẬT",
					IsRed = true
				});
				SavedSpecialMarks.Add(new SpecialMarkProfile
				{
					Id = "sm_toimat",
					Alias = "TỐI MẬT (Chữ đỏ viền khung)",
					MarkText = "TỐI MẬT",
					IsRed = true
				});
				SavedSpecialMarks.Add(new SpecialMarkProfile
				{
					Id = "sm_tuyetmat",
					Alias = "TUYỆT MẬT (Chữ đỏ viền khung)",
					MarkText = "TUYỆT MẬT",
					IsRed = true
				});
				SavedSpecialMarks.Add(new SpecialMarkProfile
				{
					Id = "sm_hoatoc",
					Alias = "HỎA TỐC (Chữ đỏ viền khung)",
					MarkText = "HỎA TỐC",
					IsRed = true
				});
				SavedSpecialMarks.Add(new SpecialMarkProfile
				{
					Id = "sm_thuongkhan",
					Alias = "THƯỢNG KHẨN (Chữ đỏ viền khung)",
					MarkText = "THƯỢNG KHẨN",
					IsRed = true
				});
			}
			SelectedSpecialMark = SavedSpecialMarks.FirstOrDefault();
		}
		catch
		{
		}
	}

	private void ExecuteInsertHeader()
	{
		Document document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
		if (!EnsureLicenseValid() || document == null)
		{
			return;
		}
		try
		{
			AgencyProfile agencyProfile = SelectedAgency;
			if (agencyProfile == null)
			{
				agencyProfile = _repo.LoadPersonalization()?.GetSelectedAgency();
			}
			if (agencyProfile != null)
			{
				_engine.InsertAgencyHeader(document, agencyProfile, (ProfileModel)null);
				StatusMessage = "Đã chèn khối Tiêu đề: " + (agencyProfile.Alias ?? agencyProfile.AgencyName);
			}
		}
		catch (Exception ex)
		{
			StatusMessage = "Lỗi chèn tiêu đề: " + ex.Message;
		}
	}

	private void ExecuteInsertDocTitle()
	{
		Document document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
		if (!EnsureLicenseValid() || document == null)
		{
			return;
		}
		try
		{
			if (SelectedDocTitle != null)
			{
				WordToolEngine.InsertDocTitle((GetActiveSelection != null) ? (GetActiveSelection() as Selection) : document.Application.Selection, SelectedDocTitle.DocType ?? "CÔNG VĂN", SelectedDocTitle.Subject ?? "", _repo.LoadPersonalization()?.GetTemplateConfig(SelectedDocTitle.RulePack, SelectedDocTitle.RulePackId));
				StatusMessage = "Đã chèn Tên loại văn bản: " + SelectedDocTitle.DocType;
			}
		}
		catch (Exception ex)
		{
			StatusMessage = "Lỗi chèn tên loại văn bản: " + ex.Message;
		}
	}

	private void ExecuteInsertSigner()
	{
		Document document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
		if (!EnsureLicenseValid() || document == null)
		{
			return;
		}
		try
		{
			SignerProfile signerProfile = SelectedSigner;
			UserPersonalization userPersonalization = _repo.LoadPersonalization();
			if (signerProfile == null)
			{
				signerProfile = userPersonalization?.GetSelectedSigner();
			}
			RecipientProfile recipientProfile = userPersonalization?.GetSelectedRecipient() ?? new RecipientProfile
			{
				Content = ((!string.IsNullOrEmpty(signerProfile?.RecipientList)) ? signerProfile.RecipientList : "- Như điều 3;\r\n- Lưu: VT.")
			};
			if (signerProfile != null)
			{
				_engine.InsertSignerBlock(document, signerProfile, recipientProfile, (ProfileModel)null);
				StatusMessage = "Đã chèn Chữ ký: " + signerProfile.Position + " " + signerProfile.FullName;
			}
		}
		catch (Exception ex)
		{
			StatusMessage = "Lỗi chèn chữ ký: " + ex.Message;
		}
	}

	private void ExecuteInsertSpecialMark()
	{
		Document document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
		if (!EnsureLicenseValid() || document == null)
		{
			return;
		}
		try
		{
			if (SelectedSpecialMark != null)
			{
				WordToolEngine.InsertCalloutBox(document.Application, SelectedSpecialMark.MarkText ?? "MẬT", SelectedSpecialMark.IsRed, 45f, 9f);
				StatusMessage = "Đã chèn ký hiệu: " + SelectedSpecialMark.MarkText;
			}
		}
		catch (Exception ex)
		{
			StatusMessage = "Lỗi chèn ký hiệu mật/khẩn: " + ex.Message;
		}
	}

	private void RunOnUIThread(Action action)
	{
		if (_dispatcher != null && !_dispatcher.CheckAccess())
		{
			_dispatcher.BeginInvoke(action);
		}
		else
		{
			action();
		}
	}

	private void InitChinhtaClient()
	{
		LoadChinhtaScanMode();
		ChinhtaWorkerClient.Instance.OnStateChanged += Worker_OnStateChanged;
		ChinhtaWorkerClient.Instance.OnScanProgress += Worker_OnScanProgress;
		ChinhtaWorkerClient.Instance.OnScanResult += Worker_OnScanResult;
		ChinhtaWorkerClient.Instance.OnScanCancelled += Worker_OnScanCancelled;
		ChinhtaWorkerClient.Instance.OnWorkerError += Worker_OnWorkerError;
		ChinhtaWorkerClient.Instance.OnDictionariesReloaded += Worker_OnDictionariesReloaded;
		switch (ChinhtaWorkerClient.Instance.State)
		{
		case ChinhtaWorkerState.Starting:
			_isChinhtaWorkerStarting = true;
			_chinhtaStatusMessage = ChinhtaWorkerClient.Instance.StatusMessage ?? "Đang khởi tạo trí tuệ nhân tạo...";
			break;
		case ChinhtaWorkerState.Ready:
			_chinhtaStatusMessage = "Mô hình AI sẵn sàng quét lỗi chính tả.";
			break;
		case ChinhtaWorkerState.Stopped:
			_chinhtaStatusMessage = "Mô hình AI chưa sẵn sàng.";
			break;
		case ChinhtaWorkerState.Error:
			_chinhtaStatusMessage = ChinhtaWorkerClient.Instance.StatusMessage ?? "Mô hình AI gặp sự cố.";
			break;
		}
	}

	private void Worker_OnStateChanged(ChinhtaWorkerState state, string msg)
	{
		RunOnUIThread(delegate
		{
			if (state == ChinhtaWorkerState.Starting)
			{
				IsChinhtaWorkerStarting = true;
				ChinhtaStatusMessage = (string.IsNullOrEmpty(msg) ? "Đang khởi tạo trí tuệ nhân tạo..." : msg);
			}
			else if (state == ChinhtaWorkerState.Ready)
			{
				IsChinhtaWorkerStarting = false;
				if (!IsChinhtaScanning)
				{
					ChinhtaStatusMessage = "Mô hình AI sẵn sàng quét lỗi chính tả.";
				}
				if (_pendingScanText != null && IsChinhtaScanning)
				{
					string pendingScanText = _pendingScanText;
					string mode = _pendingScanMode ?? ChinhtaScanMode;
					_pendingScanText = null;
					ChinhtaWorkerClient.Instance.SendScan(_chinhtaCurrentRequestId, _chinhtaCurrentSnapshotId, pendingScanText, mode);
				}
			}
			else if (state == ChinhtaWorkerState.Error)
			{
				IsChinhtaWorkerStarting = false;
				IsChinhtaScanning = false;
				ChinhtaStatusMessage = "Lỗi động cơ AI: " + msg;
				_pendingScanText = null;
			}
			else if (state == ChinhtaWorkerState.Stopped)
			{
				IsChinhtaWorkerStarting = false;
				if (IsChinhtaScanning)
				{
					IsChinhtaScanning = false;
					_pendingScanText = null;
					ChinhtaStatusMessage = "Tiến trình AI đã dừng. Vui lòng kiểm tra lại.";
				}
			}
			NotifyChinhtaState();
		});
	}

	private void Worker_OnScanProgress(string reqId, int current, int total)
	{
		RunOnUIThread(delegate
		{
			if (IsChinhtaScanning && !(reqId != _chinhtaCurrentRequestId) && total > 0)
			{
				ChinhtaProgressValue = (int)((float)current / (float)total * 100f);
				ChinhtaStatusMessage = (IsChinhtaUltraMode ? $"Đang kiểm tra toàn diện: {current}/{total} phần..." : $"Đang phân tích: {current}/{total} phần...");
			}
		});
	}

	private void Worker_OnScanResult(string reqId, string snapId, int dictRev, List<ChinhtaMistakeItem> mistakes)
	{
		RunOnUIThread(delegate
		{
			if (!IsPanelVisible)
			{
				IsChinhtaScanning = false;
			}
			else if (IsChinhtaScanning && !(reqId != _chinhtaCurrentRequestId) && !(snapId != _chinhtaCurrentSnapshotId))
			{
				int dictRevision = ChinhtaWorkerClient.Instance.DictRevision;
				if (dictRev < _chinhtaCurrentDictRevision || dictRev < dictRevision)
				{
					IsChinhtaScanning = false;
					_hasScannedOnce = false;
					ChinhtaMistakes.Clear();
					ChinhtaStatusMessage = "Từ điển đã thay đổi trong khi quét. Vui lòng bấm Quét lại.";
					NotifyChinhtaState();
				}
				else
				{
					Document document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
					string documentIdentity = GetDocumentIdentity(document);
					if (document == null || string.IsNullOrEmpty(_chinhtaDocumentKey) || !string.Equals(documentIdentity, _chinhtaDocumentKey, StringComparison.OrdinalIgnoreCase))
					{
						IsChinhtaScanning = false;
						_hasScannedOnce = false;
						ChinhtaMistakes.Clear();
						ChinhtaStatusMessage = "Bạn đã chuyển sang tài liệu khác trong khi quét. Lượt quét trước đó đã được hủy.";
						NotifyChinhtaState();
					}
					else
					{
						string a = null;
						try
						{
							a = document.Content.Text;
						}
						catch
						{
						}
						if (!string.Equals(a, _chinhtaSnapshotText, StringComparison.Ordinal))
						{
							IsChinhtaScanning = false;
							_hasScannedOnce = false;
							ChinhtaMistakes.Clear();
							ChinhtaStatusMessage = "Nội dung tài liệu đã thay đổi trong khi quét. Vui lòng bấm Quét lại.";
							NotifyChinhtaState();
						}
						else
						{
							ChinhtaAICustomDictionary.Load();
							if (mistakes != null && mistakes.Count > 0)
							{
								mistakes.RemoveAll((ChinhtaMistakeItem m) => string.IsNullOrWhiteSpace(m?.wrong) || ChinhtaAICustomDictionary.Contains(m.wrong));
								mistakes.Sort((ChinhtaMistakeItem chinhtaMistakeItem, ChinhtaMistakeItem b) => chinhtaMistakeItem.start.CompareTo(b.start));
							}
							_hasScannedOnce = true;
							IsChinhtaScanning = false;
							ChinhtaProgressValue = 100;
							ChinhtaMistakes.Clear();
							if (mistakes != null && mistakes.Count > 0)
							{
								foreach (ChinhtaMistakeItem mistake in mistakes)
								{
									ChinhtaMistakeViewModel chinhtaMistakeViewModel = new ChinhtaMistakeViewModel(mistake, GetValidatedChinhtaDocument);
									chinhtaMistakeViewModel.RequestRemove += OnMistakeRemoved;
									ChinhtaMistakes.Add(chinhtaMistakeViewModel);
								}
								ChinhtaDocumentSession.HighlightMistakes(document, mistakes);
								ChinhtaStatusMessage = (IsChinhtaUltraMode ? $"Phát hiện {mistakes.Count} mục cần rà soát." : $"Phát hiện {mistakes.Count} từ cần kiểm tra.");
								ChinhtaStatsText = "Đã đánh dấu xanh trên Word. Bấm vào từ để đến vị trí.";
							}
							else
							{
								ChinhtaDocumentSession.ClearSessionHighlights(document);
								ChinhtaStatusMessage = "Tuyệt vời! Không phát hiện lỗi chính tả.";
								ChinhtaStatsText = "Văn bản đạt chuẩn chính tả tiếng Việt.";
							}
							NotifyChinhtaState();
						}
					}
				}
			}
		});
	}

	private void Worker_OnScanCancelled(string reqId)
	{
		RunOnUIThread(delegate
		{
			if (!(reqId != _chinhtaCurrentRequestId))
			{
				IsChinhtaScanning = false;
				_pendingScanText = null;
				ChinhtaStatusMessage = "Đã dừng phiên quét.";
				NotifyChinhtaState();
			}
		});
	}

	private void Worker_OnWorkerError(string msg, bool isFatal)
	{
		RunOnUIThread(delegate
		{
			ChinhtaStatusMessage = msg;
			if (isFatal || IsChinhtaScanning)
			{
				IsChinhtaScanning = false;
				IsChinhtaWorkerStarting = false;
				_pendingScanText = null;
			}
			NotifyChinhtaState();
		});
	}

	private void Worker_OnDictionariesReloaded()
	{
		RunOnUIThread(delegate
		{
			ChinhtaStatusMessage = "Đã cập nhật từ điển mới.";
		});
	}

	private void OnMistakeRemoved(ChinhtaMistakeViewModel vm)
	{
		RunOnUIThread(delegate
		{
			ChinhtaMistakes.Remove(vm);
			NotifyChinhtaState();
		});
	}

	private void NotifyChinhtaState()
	{
		CommandManager.InvalidateRequerySuggested();
		OnPropertyChanged("HasChinhtaMistakes");
		OnPropertyChanged("IsChinhtaEmptyState");
		OnPropertyChanged("IsChinhtaSuccessState");
		OnPropertyChanged("ChinhtaMistakesHeader");
		OnPropertyChanged("CanExecuteChinhtaScan");
		OnPropertyChanged("CanCancelChinhtaScan");
		OnPropertyChanged("CanApplyAllChinhtaMistakes");
		OnPropertyChanged("ChinhtaModelStatusTitle");
		OnPropertyChanged("ChinhtaModelStatusSubtitle");
		OnPropertyChanged("HasChinhtaModelSubtitle");
		OnPropertyChanged("IsChinhtaModelLoading");
		OnPropertyChanged("IsChinhtaModelError");
		OnPropertyChanged("IsChinhtaModelReady");
		OnPropertyChanged("IsChinhtaModelNormalOrLoading");
		OnPropertyChanged("ChinhtaModelBadgeBackground");
		OnPropertyChanged("ChinhtaModelBadgeBorder");
		OnPropertyChanged("ChinhtaModelIconFill");
		OnPropertyChanged("ChinhtaModelStatusForeground");
	}

	public void AutoStartChinhtaScan(bool forceUltra = false)
	{
		SelectedTabIndex = 1;
		if (forceUltra)
		{
			ChinhtaScanMode = "ultra";
		}
		ExecuteChinhtaScan();
	}

	private void ExecuteChinhtaScan()
	{
		if (IsChinhtaScanning || IsProcessing || ChinhtaWorkerClient.Instance.State == ChinhtaWorkerState.Scanning)
		{
			return;
		}
		Document document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
		if (document == null)
		{
			ChinhtaStatusMessage = "Vui lòng mở một tài liệu Word để kiểm tra.";
			return;
		}
		if (!ChinhtaDocumentSession.GetDocumentSnapshot(document, out var text, out var snapshotId))
		{
			ChinhtaStatusMessage = "Tài liệu trống hoặc không có nội dung chữ để kiểm tra.";
			return;
		}
		_chinhtaCurrentSnapshotId = snapshotId;
		_chinhtaCurrentRequestId = Guid.NewGuid().ToString("N");
		_chinhtaDocument = document;
		_chinhtaDocumentKey = GetDocumentIdentity(document);
		_chinhtaDocumentName = document.Name;
		_chinhtaSnapshotText = text;
		_chinhtaCurrentDictRevision = ChinhtaWorkerClient.Instance.DictRevision;
		_pendingScanMode = ChinhtaScanMode;
		_hasScannedOnce = false;
		ChinhtaMistakes.Clear();
		IsPanelVisible = true;
		IsChinhtaScanning = true;
		ChinhtaProgressValue = 0;
		if (ChinhtaWorkerClient.Instance.State == ChinhtaWorkerState.Stopped || ChinhtaWorkerClient.Instance.State == ChinhtaWorkerState.Error)
		{
			ChinhtaStatusMessage = "Đang khởi động công cụ AI...";
			IsChinhtaWorkerStarting = true;
			_pendingScanText = text;
			ChinhtaWorkerClient.Instance.Start();
		}
		else if (ChinhtaWorkerClient.Instance.State == ChinhtaWorkerState.Starting)
		{
			ChinhtaStatusMessage = "Đang chờ mô hình AI nạp xong...";
			_pendingScanText = text;
		}
		else if (ChinhtaWorkerClient.Instance.State == ChinhtaWorkerState.Ready)
		{
			ChinhtaStatusMessage = (IsChinhtaUltraMode ? "Đang gửi văn bản tới bộ chính tả..." : "Đang gửi văn bản tới động cơ AI...");
			_pendingScanText = null;
			ChinhtaWorkerClient.Instance.SendScan(_chinhtaCurrentRequestId, _chinhtaCurrentSnapshotId, text, ChinhtaScanMode);
		}
		NotifyChinhtaState();
	}

	private void ExecuteChinhtaCancel()
	{
		if (!string.IsNullOrEmpty(_chinhtaCurrentRequestId))
		{
			ChinhtaWorkerClient.Instance.CancelScan(_chinhtaCurrentRequestId);
		}
		_pendingScanText = null;
		_chinhtaCurrentRequestId = null;
		_chinhtaCurrentSnapshotId = null;
		IsChinhtaScanning = false;
		ChinhtaStatusMessage = "Đã dừng quét.";
		NotifyChinhtaState();
	}

	public DocumentDetectionResult AutoDetectRulePackForActiveDocument(bool isExplicitUserRequest = false, Document targetDoc = null)
	{
		Document document = targetDoc ?? ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
		if (document == null)
		{
			return null;
		}
		string documentIdentity = GetDocumentIdentity(document);
		if (!string.IsNullOrEmpty(documentIdentity) && !isExplicitUserRequest && _userManuallySelectedRules.TryGetValue(documentIdentity, out var value))
		{
			_isAutoDetectingRulePack = true;
			try
			{
				SelectedRulePack = value;
				RulePackDetectionBadge = "Người dùng chọn";
				DetectionBadgeBackground = BrushBadgeBgUser;
				DetectionBadgeForeground = BrushTextUser;
				DetectionBadgeVisibility = Visibility.Visible;
			}
			finally
			{
				_isAutoDetectingRulePack = false;
			}
			return null;
		}
		if (isExplicitUserRequest && !string.IsNullOrEmpty(documentIdentity))
		{
			_userManuallySelectedRules.Remove(documentIdentity);
		}
		DocumentDetectionResult documentDetectionResult = DocumentRulePackDetector.Detect(document);
		if (documentDetectionResult != null)
		{
			_isAutoDetectingRulePack = true;
			try
			{
				SelectedRulePack = documentDetectionResult.RulePack;
				RulePackDetectionBadge = documentDetectionResult.BadgeText;
				if (documentDetectionResult.RulePack == RulePackType.HD05_VPTW)
				{
					DetectionBadgeBackground = BrushBadgeBgParty;
					DetectionBadgeForeground = BrushTextParty;
				}
				else
				{
					DetectionBadgeBackground = BrushBadgeBgNormal;
					DetectionBadgeForeground = BrushIconNormal;
				}
				DetectionBadgeVisibility = Visibility.Visible;
				if (isExplicitUserRequest)
				{
					StatusMessage = "Đã nhận diện: " + documentDetectionResult.BadgeText + " (" + documentDetectionResult.Reason + ")";
				}
			}
			finally
			{
				_isAutoDetectingRulePack = false;
			}
		}
		return documentDetectionResult;
	}

	public void OnActiveDocumentChanged(Document newDoc)
	{
		RunOnUIThread(delegate
		{
			Document document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
			AutoDetectRulePackForActiveDocument(isExplicitUserRequest: false, newDoc ?? document);
			string documentIdentity = GetDocumentIdentity(document);
			if (string.IsNullOrEmpty(_chinhtaDocumentKey) || !string.Equals(documentIdentity, _chinhtaDocumentKey, StringComparison.OrdinalIgnoreCase))
			{
				string documentIdentity2 = GetDocumentIdentity(newDoc);
				if (IsChinhtaScanning)
				{
					if (newDoc == null || string.IsNullOrEmpty(_chinhtaDocumentKey) || !string.Equals(documentIdentity2, _chinhtaDocumentKey, StringComparison.OrdinalIgnoreCase))
					{
						ExecuteChinhtaCancel();
						ChinhtaStatusMessage = "Đã chuyển tài liệu. Đã dừng phiên quét trước.";
					}
				}
				else if (!string.IsNullOrEmpty(_chinhtaDocumentKey) && !string.Equals(documentIdentity2, _chinhtaDocumentKey, StringComparison.OrdinalIgnoreCase) && (ChinhtaMistakes.Count > 0 || _hasScannedOnce))
				{
					ChinhtaMistakes.Clear();
					_hasScannedOnce = false;
					_chinhtaDocumentKey = null;
					_chinhtaSnapshotText = null;
					ChinhtaStatusMessage = "Đã chuyển tài liệu. Bấm 'Bắt đầu kiểm tra' để quét tài liệu này.";
					ChinhtaStatsText = "";
					NotifyChinhtaState();
				}
			}
		});
	}

	private static string GetDocumentIdentity(Document doc)
	{
		if (doc == null)
		{
			return null;
		}
		try
		{
			string fullName = doc.FullName;
			string name = doc.Name;
			return string.Format("{0}|{1}", fullName ?? "", name ?? "");
		}
		catch
		{
			return null;
		}
	}

	private Document GetValidatedChinhtaDocument()
	{
		try
		{
			if (string.IsNullOrEmpty(_chinhtaDocumentKey))
			{
				return null;
			}
			Document document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
			string documentIdentity = GetDocumentIdentity(document);
			if (document != null && string.Equals(documentIdentity, _chinhtaDocumentKey, StringComparison.OrdinalIgnoreCase))
			{
				return document;
			}
			Microsoft.Office.Interop.Word.Application application = null;
			try
			{
				application = document?.Application ?? _chinhtaDocument?.Application;
			}
			catch
			{
			}
			if (application != null)
			{
				foreach (Document document2 in application.Documents)
				{
					if (string.Equals(GetDocumentIdentity(document2), _chinhtaDocumentKey, StringComparison.OrdinalIgnoreCase))
					{
						try
						{
							document2.Activate();
						}
						catch
						{
						}
						return document2;
					}
				}
			}
		}
		catch
		{
		}
		ChinhtaStatusMessage = "Không tìm thấy tài liệu tương ứng với lượt quét này.";
		return null;
	}

	private void ExecuteApplyAllChinhtaMistakes()
	{
		if (!HasChinhtaMistakes || IsChinhtaScanning)
		{
			return;
		}
		Document validatedChinhtaDocument = GetValidatedChinhtaDocument();
		if (validatedChinhtaDocument == null)
		{
			ChinhtaStatusMessage = "Vui lòng mở đúng tài liệu Word đã quét để áp dụng chỉnh sửa.";
			return;
		}
		try
		{
			List<ChinhtaMistakeViewModel> list = new List<ChinhtaMistakeViewModel>(ChinhtaMistakes);
			int num = 0;
			foreach (ChinhtaMistakeViewModel item in list)
			{
				// chỗ chỉ nghi ngờ (tên riêng, từ đúng chính tả) không tự đổi hàng loạt: để người dùng xem từng chỗ
				if (string.Equals(item.Severity, "warning", StringComparison.OrdinalIgnoreCase))
				{
					continue;
				}
				ChinhtaMistakes.Remove(item);
				if (item.HasSuggestion)
				{
					if (ChinhtaDocumentSession.ReplaceWord(validatedChinhtaDocument, item.Wrong, item.Right, item.ContextBefore, item.ContextAfter))
					{
						num++;
					}
				}
				else
				{
					ChinhtaDocumentSession.IgnoreWord(validatedChinhtaDocument, item.Wrong, item.ContextBefore, item.ContextAfter);
				}
			}
			_hasScannedOnce = true;
			int left = ChinhtaMistakes.Count;
			ChinhtaStatusMessage = ((left == 0) ? $"Đã sửa {num} từ." : $"Đã sửa {num} từ. Còn {left} chỗ nghi ngờ, hãy xem từng chỗ.");
			ChinhtaStatsText = ((left == 0) ? "Toàn bộ lỗi chính tả đã được sửa." : $"Còn {left} chỗ nghi ngờ cần bạn xem.");
			NotifyChinhtaState();
		}
		catch (Exception ex)
		{
			ChinhtaStatusMessage = "Lỗi khi áp dụng chỉnh sửa: " + ex.Message;
		}
	}

	public void OnPanelClosed()
	{
		IsPanelVisible = false;
		RunOnUIThread(delegate
		{
			try
			{
				if (IsChinhtaScanning)
				{
					ExecuteChinhtaCancel();
				}
				Document document = GetValidatedChinhtaDocument();
				if (document == null)
				{
					try
					{
						document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
					}
					catch
					{
					}
				}
				if (document == null && _chinhtaDocument != null)
				{
					try
					{
						document = _chinhtaDocument;
					}
					catch
					{
					}
				}
				if (document != null)
				{
					ChinhtaDocumentSession.ClearSessionHighlights(document);
				}
			}
			catch (Exception ex)
			{
				Trace.WriteLine("TaskPaneViewModel.OnPanelClosed error: " + ex.Message);
			}
		});
	}

	private void ExecuteChinhtaClearHighlights()
	{
		Document document = GetValidatedChinhtaDocument();
		if (document == null)
		{
			try
			{
				document = ((GetActiveDocument != null) ? (GetActiveDocument() as Document) : null);
			}
			catch
			{
			}
		}
		if (document == null && _chinhtaDocument != null)
		{
			try
			{
				document = _chinhtaDocument;
			}
			catch
			{
			}
		}
		if (document != null)
		{
			ChinhtaDocumentSession.ClearSessionHighlights(document);
			ChinhtaStatusMessage = "Đã xóa toàn bộ đánh dấu màu xanh trên Word.";
		}
	}

	private void ShowChinhtaModalDialog(Action<IntPtr> openDialogAction, string errorPrefix)
	{
		if (_isChinhtaDialogOpen)
		{
			return;
		}
		_isChinhtaDialogOpen = true;
		Action action = delegate
		{
			try
			{
				IntPtr obj2 = GetWordHwnd?.Invoke() ?? IntPtr.Zero;
				openDialogAction(obj2);
				ChinhtaWorkerClient.Instance.ReloadDictionaries();
			}
			catch (Exception ex)
			{
				ChinhtaStatusMessage = errorPrefix + ": " + ex.Message;
			}
			finally
			{
				_isChinhtaDialogOpen = false;
			}
		};
		if (_dispatcher != null)
		{
			try
			{
				_dispatcher.BeginInvoke(DispatcherPriority.Background, action);
				return;
			}
			catch
			{
			}
		}
		action();
	}

	private void ExecuteChinhtaOpenDictionary()
	{
		ShowChinhtaModalDialog(delegate(IntPtr ownerHwnd)
		{
			ChinhtaAIService.ShowViewDictionary(ownerHwnd);
		}, "Lỗi mở từ điển");
	}

	private void ExecuteChinhtaAddWord()
	{
		ShowChinhtaModalDialog(delegate(IntPtr ownerHwnd)
		{
			ChinhtaAIService.ShowAddWord(null, ownerHwnd);
		}, "Lỗi thêm từ đúng");
	}

	private void ExecuteChinhtaAddWrongWord()
	{
		ShowChinhtaModalDialog(delegate(IntPtr ownerHwnd)
		{
			ChinhtaAIService.ShowAddWrongWord(null, ownerHwnd);
		}, "Lỗi thêm từ sai");
	}

	public void Dispose()
	{
		OnPanelClosed();
		if (IsChinhtaScanning)
		{
			ExecuteChinhtaCancel();
		}
		ChinhtaWorkerClient instance = ChinhtaWorkerClient.Instance;
		instance.OnStateChanged -= Worker_OnStateChanged;
		instance.OnScanProgress -= Worker_OnScanProgress;
		instance.OnScanResult -= Worker_OnScanResult;
		instance.OnScanCancelled -= Worker_OnScanCancelled;
		instance.OnWorkerError -= Worker_OnWorkerError;
		instance.OnDictionariesReloaded -= Worker_OnDictionariesReloaded;
		_chinhtaDocument = null;
		_chinhtaDocumentKey = null;
		_chinhtaSnapshotText = null;
		GetActiveDocument = null;
		GetActiveSelection = null;
		GetWordHwnd = null;
		OpenPersonalizationDialogAction = null;
		OpenPersonalizationSectionAction = null;
		OpenTemplateLibraryAction = null;
		OpenMyTemplatesAction = null;
		OpenLicenseDialogAction = null;
		OpenFeedbackDialogAction = null;
		OpenPageMarginDialogAction = null;
		OpenFormatInspectionAction = null;
		OnRulePackChangedAction = null;
		OnPrintLayoutChangedAction = null;
	}
}
