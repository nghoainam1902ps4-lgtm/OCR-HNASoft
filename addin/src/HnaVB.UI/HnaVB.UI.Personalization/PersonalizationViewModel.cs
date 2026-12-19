using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Input;
using Microsoft.Win32;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using HnaVB.Core.Rules;
using HnaVB.Core.Serialization;
using HnaVB.UI.Common;
using HnaVB.UI.Services;
using HnaVB.UI.SpellCheck.ChinhtaAI;

namespace HnaVB.UI.Personalization;

public class PersonalizationViewModel : ViewModelBase
{
	private readonly JsonProfileRepository _repo;

	private UserPersonalization _personalization;

	private int _selectedSectionIndex;

	private bool _healthReminderEnabled = true;

	private int _healthReminderIntervalMinutes = 60;

	private int _healthReminderSnoozeMinutes = 30;

	private int _healthReminderMaxPerShift = 2;

	private ObservableCollection<AgencyProfile> _agencies;

	private AgencyProfile _selectedAgency;

	private bool _useCustomAgency;

	private ObservableCollection<DocTitleProfile> _docTitles;

	private DocTitleProfile _selectedDocTitle;

	private ObservableCollection<SignerProfile> _signers;

	private SignerProfile _selectedSigner;

	private bool _useCustomSigner;

	private ObservableCollection<RecipientProfile> _recipients;

	private RecipientProfile _selectedRecipient;

	private ObservableCollection<SpecialMarkProfile> _specialMarks;

	private SpecialMarkProfile _selectedSpecialMark;

	private bool _useCustomMargins;

	private bool _useCustomParagraph;

	private float _marginTopMm = 20f;

	private float _marginBottomMm = 20f;

	private float _marginLeftMm = 30f;

	private float _marginRightMm = 15f;

	private float _firstLineIndentCm = 1f;

	private string _firstLineIndentCmText = "1";

	private string _lineSpacingRule = "1.15 lines";

	private float _spacingAfterPt = 6f;

	private string _spacingAfterPtText = "6";

	private bool _useCustomTypography;

	private float _sizeQuocHieu = 13f;

	private float _sizeTieuNgu = 14f;

	private float _sizeCoQuan = 13f;

	private float _sizeSoKyHieu = 14f;

	private float _sizeDiaDanh = 14f;

	private float _sizeTenLoai = 14f;

	private float _sizeTrichYeu = 14f;

	private float _sizeThanBai = 14f;

	private float _sizeNoiNhan = 11f;

	private float _sizeChuKy = 14f;

	private string _statusMessage;

	private bool _isSaved;

	private ObservableCollection<RulePackConfig> _rulePackConfigs;

	private RulePackConfig _selectedRulePackConfig;

	private bool _isUpdatingRulePackConfig;

	private bool _isSelectedRulePackCompliant = true;

	private string _selectedRulePackComplianceStatus = "✓ Hợp chuẩn quy định thể thức hiện hành";

	private string _selectedRulePackLegalGuide = RulePackComplianceValidator.GetLegalGuidanceSummary(RulePackType.ND30_2020);

	public Action CloseAction { get; set; }

	public Action BeforeSaveAction { get; set; }

	public int SelectedSectionIndex
	{
		get
		{
			return _selectedSectionIndex;
		}
		set
		{
			if (SetProperty(ref _selectedSectionIndex, value, "SelectedSectionIndex"))
			{
				OnPropertyChanged("IsSectionRulePack");
				OnPropertyChanged("IsSectionAgency");
				OnPropertyChanged("IsSectionDocTitle");
				OnPropertyChanged("IsSectionSigner");
				OnPropertyChanged("IsSectionRecipient");
				OnPropertyChanged("IsSectionSpecialMark");
				OnPropertyChanged("IsSectionMarginsAndTypography");
				OnPropertyChanged("IsSectionHealthReminder");
				RefreshRulePackOptions();          // có thể vừa thêm, đổi tên hay xóa quy chuẩn ở phần «Cấu hình quy chuẩn»
			}
		}
	}

	public bool IsSectionRulePack
	{
		get
		{
			return _selectedSectionIndex == 0;
		}
		set
		{
			if (value)
			{
				SelectedSectionIndex = 0;
			}
		}
	}

	public bool IsSectionAgency
	{
		get
		{
			return _selectedSectionIndex == 1;
		}
		set
		{
			if (value)
			{
				SelectedSectionIndex = 1;
			}
		}
	}

	public bool IsSectionDocTitle
	{
		get
		{
			return _selectedSectionIndex == 2;
		}
		set
		{
			if (value)
			{
				SelectedSectionIndex = 2;
			}
		}
	}

	public bool IsSectionSigner
	{
		get
		{
			return _selectedSectionIndex == 3;
		}
		set
		{
			if (value)
			{
				SelectedSectionIndex = 3;
			}
		}
	}

	public bool IsSectionRecipient
	{
		get
		{
			return false;
		}
		set
		{
			if (value)
			{
				SelectedSectionIndex = 3;
			}
		}
	}

	public bool IsSectionSpecialMark
	{
		get
		{
			return _selectedSectionIndex == 4;
		}
		set
		{
			if (value)
			{
				SelectedSectionIndex = 4;
			}
		}
	}

	public bool IsSectionHealthReminder
	{
		get
		{
			return _selectedSectionIndex == 5;
		}
		set
		{
			if (value)
			{
				SelectedSectionIndex = 5;
			}
		}
	}

	public bool IsSectionMarginsAndTypography
	{
		get
		{
			return false;
		}
		set
		{
			if (value)
			{
				SelectedSectionIndex = 0;
			}
		}
	}

	private int? _rulePackCount;

	public string RulePackBadgeText => $"{_rulePackCount ?? RulePackConfigs?.Count ?? 0} quy chuẩn";

	/// <summary>Màn hình quy chuẩn dùng chung (KieuEditor) gắn vào ba việc dưới đây.</summary>
	public Action SaveRulePacksAction { get; set; }

	/// <summary>Các quy chuẩn đang hiện trên màn hình (kể cả chưa lưu) và mã quy chuẩn đang chọn.</summary>
	public Func<KeyValuePair<List<RulePackConfig>, string>> RulePacksFromEditor { get; set; }

	/// <summary>Cấu hình vừa nạp lại (true: về mặc định).</summary>
	public Action<bool> RulePacksReloadedAction { get; set; }

	public void SetRulePackCount(int count)
	{
		_rulePackCount = count;
		OnPropertyChanged("RulePackBadgeText");
	}

	public void ShowStatus(string message)
	{
		StatusMessage = message;
	}

	private void PullRulePacksFromEditor()
	{
		if (RulePacksFromEditor == null)
		{
			return;
		}
		KeyValuePair<List<RulePackConfig>, string> state = RulePacksFromEditor();
		RulePackConfigs = new ObservableCollection<RulePackConfig>(state.Key);
		SelectedRulePackConfig = RulePackConfigs.FirstOrDefault((RulePackConfig c) => string.Equals(c.Id, state.Value, StringComparison.OrdinalIgnoreCase)) ?? RulePackConfigs.FirstOrDefault();
	}

	public string AgencyBadgeText => $"{Agencies?.Count ?? 0} mẫu";

	public string DocTitleBadgeText => $"{DocTitles?.Count ?? 0} mẫu";

	public string SignerBadgeText => $"{Signers?.Count ?? 0} mẫu";

	public string RecipientBadgeText => $"{Recipients?.Count ?? 0} mẫu";

	public string SpecialMarkBadgeText => $"{SpecialMarks?.Count ?? 0} mẫu";

	public string HealthReminderBadgeText
	{
		get
		{
			if (!_healthReminderEnabled)
			{
				return "Đang tắt";
			}
			if (_healthReminderIntervalMinutes < 60 || _healthReminderIntervalMinutes % 60 != 0)
			{
				return $"{_healthReminderIntervalMinutes} phút/lần";
			}
			return $"{_healthReminderIntervalMinutes / 60} giờ/lần";
		}
	}

	public string MarginBadgeText => "Đã tích hợp vào Quy chuẩn";

	public ObservableCollection<RulePackConfig> RulePackConfigs
	{
		get
		{
			return _rulePackConfigs;
		}
		set
		{
			if (SetProperty(ref _rulePackConfigs, value, "RulePackConfigs"))
			{
				OnPropertyChanged("RulePackBadgeText");
			}
		}
	}

	public RulePackConfig SelectedRulePackConfig
	{
		get
		{
			return _selectedRulePackConfig;
		}
		set
		{
			if (_selectedRulePackConfig != value)
			{
				if (_selectedRulePackConfig != null)
				{
					_selectedRulePackConfig.PropertyChanged -= OnSelectedRulePackConfigPropertyChanged;
				}
				_selectedRulePackConfig = value;
				if (_selectedRulePackConfig != null)
				{
					_selectedRulePackConfig.PropertyChanged += OnSelectedRulePackConfigPropertyChanged;
				}
				OnPropertyChanged("SelectedRulePackConfig");
				OnPropertyChanged("CanDeleteSelectedRulePack");
				RefreshComplianceStatus();
			}
		}
	}

	public bool IsSelectedRulePackCompliant
	{
		get
		{
			return _isSelectedRulePackCompliant;
		}
		set
		{
			SetProperty(ref _isSelectedRulePackCompliant, value, "IsSelectedRulePackCompliant");
		}
	}

	public string SelectedRulePackComplianceStatus
	{
		get
		{
			return _selectedRulePackComplianceStatus;
		}
		set
		{
			SetProperty(ref _selectedRulePackComplianceStatus, value, "SelectedRulePackComplianceStatus");
		}
	}

	public string SelectedRulePackLegalGuide
	{
		get
		{
			return _selectedRulePackLegalGuide;
		}
		set
		{
			SetProperty(ref _selectedRulePackLegalGuide, value, "SelectedRulePackLegalGuide");
		}
	}

	public bool CanDeleteSelectedRulePack
	{
		get
		{
			if (_selectedRulePackConfig != null && RulePackConfigs != null)
			{
				return RulePackConfigs.Count > 1;
			}
			return false;
		}
	}

	public List<string> PaperSizeOptions { get; } = new List<string> { "A4", "A5", "A3" };

	public List<string> FontNameOptions { get; } = new List<string> { "Times New Roman" };

	public List<string> LineSpacingOptions { get; } = new List<string> { "1.15 lines", "Exactly 18pt", "Exactly 20pt", "Single", "1.2 lines", "1.25 lines", "1.3 lines", "1.5 lines" };

	public List<string> PageNumberPositionOptions { get; } = new List<string> { "Header", "Footer" };

	public List<string> PageNumberAlignOptions { get; } = new List<string> { "Center", "Right" };

	private List<RulePackOptionItem> _availableRulePacks = new List<RulePackOptionItem>();

	/// <summary>Các quy chuẩn trong cấu hình chung (có sẵn và tự tạo), dùng cho ô «Quy chuẩn thể thức áp dụng» của từng mẫu.</summary>
	public List<RulePackOptionItem> AvailableRulePacks
	{
		get
		{
			return _availableRulePacks;
		}
		private set
		{
			_availableRulePacks = value;
			OnPropertyChanged("AvailableRulePacks");
		}
	}

	private RulePackOptionItem RulePackOption(string id, RulePackType type)
	{
		RulePackOptionItem found = AvailableRulePacks.FirstOrDefault((RulePackOptionItem o) => string.Equals(o.Id, id, StringComparison.OrdinalIgnoreCase));
		if (found == null && type == (SelectedRulePackConfig?.BaseType ?? RulePackType.ND30_2020))          // mẫu chưa ghi mã: đi theo quy chuẩn đang dùng
		{
			found = AvailableRulePacks.FirstOrDefault((RulePackOptionItem o) => string.Equals(o.Id, SelectedRulePackConfig?.Id, StringComparison.OrdinalIgnoreCase));
		}
		return found ?? AvailableRulePacks.FirstOrDefault((RulePackOptionItem o) => o.Type == type) ?? AvailableRulePacks.FirstOrDefault();
	}

	/// <summary>Lấy lại danh sách quy chuẩn (kể cả sửa chưa lưu) và ghi mã quy chuẩn cho mọi mẫu.</summary>
	private void RefreshRulePackOptions()
	{
		List<RulePackConfig> configs = RulePackConfigs?.ToList() ?? new List<RulePackConfig>();
		try
		{
			configs = RulePacksFromEditor?.Invoke().Key ?? configs;
		}
		catch
		{
		}
		AvailableRulePacks = configs.Select((RulePackConfig c) => new RulePackOptionItem { Id = c.Id, Type = c.BaseType, Name = c.Name, IsBuiltIn = c.IsBuiltIn }).ToList();
		if (AvailableRulePacks.Count == 0)
		{
			return;
		}
		foreach (AgencyProfile a in Agencies ?? Enumerable.Empty<AgencyProfile>())
		{
			RulePackOptionItem o = RulePackOption(a.RulePackId, a.RulePack);
			a.RulePackLabel = o.IsBuiltIn ? null : o.Name;
			a.RulePack = o.Type;
			a.RulePackId = string.Empty;          // để nhãn trong danh sách vẽ lại cả khi chỉ đổi tên
			a.RulePackId = o.Id;
		}
		foreach (DocTitleProfile d in DocTitles ?? Enumerable.Empty<DocTitleProfile>())
		{
			RulePackOptionItem o = RulePackOption(d.RulePackId, d.RulePack);
			d.RulePack = o.Type;
			d.RulePackId = o.Id;
		}
		foreach (SignerProfile s in Signers ?? Enumerable.Empty<SignerProfile>())
		{
			RulePackOptionItem o = RulePackOption(s.RulePackId, s.RulePack);
			s.RulePack = o.Type;
			s.RulePackId = o.Id;
		}
		foreach (SpecialMarkProfile m in SpecialMarks ?? Enumerable.Empty<SpecialMarkProfile>())
		{
			RulePackOptionItem o = RulePackOption(m.RulePackId, m.RulePack);
			m.RulePack = o.Type;
			m.RulePackId = o.Id;
		}
		OnPropertyChanged("AgencyRulePackId");
		OnPropertyChanged("DocTitleRulePackId");
		OnPropertyChanged("SignerRulePackId");
		OnPropertyChanged("SpecialMarkRulePackId");
	}

	/// <summary>Quy chuẩn cho một mẫu mới thêm: quy chuẩn đang chọn ở phần «Cấu hình quy chuẩn».</summary>
	private RulePackOptionItem CurrentRulePackOption()
	{
		string id = SelectedRulePackConfig?.Id;
		try
		{
			id = RulePacksFromEditor?.Invoke().Value ?? id;
		}
		catch
		{
		}
		return RulePackOption(id, SelectedRulePackConfig?.BaseType ?? RulePackType.ND30_2020);
	}

	public List<StringOptionItem> RightHeaderLineOptions { get; } = new List<StringOptionItem>
	{
		new StringOptionItem
		{
			Value = "FullWidth",
			Label = "Nét gạch liền bằng độ dài chữ (Chuẩn)"
		},
		new StringOptionItem
		{
			Value = "HalfWidth",
			Label = "Nét gạch liền (1/3 - 1/2 độ dài chữ)"
		},
		new StringOptionItem
		{
			Value = "Asterisk",
			Label = "Một dấu sao (*)"
		},
		new StringOptionItem
		{
			Value = "ThreeAsterisks",
			Label = "Ba dấu sao (***)"
		},
		new StringOptionItem
		{
			Value = "None",
			Label = "Không kẻ đường gạch dưới"
		}
	};

	public List<StringOptionItem> AgencySeparatorOptions { get; } = new List<StringOptionItem>
	{
		new StringOptionItem
		{
			Value = "SolidLine",
			Label = "Nét gạch liền (1/3 - 1/2 độ dài chữ)"
		},
		new StringOptionItem
		{
			Value = "FullLine",
			Label = "Nét gạch liền bằng độ dài chữ"
		},
		new StringOptionItem
		{
			Value = "Asterisk",
			Label = "Một dấu sao (*) - Văn bản Đảng"
		},
		new StringOptionItem
		{
			Value = "ThreeAsterisks",
			Label = "Ba dấu sao (***) - Văn bản Đoàn"
		},
		new StringOptionItem
		{
			Value = "None",
			Label = "Không có nét gạch / dấu *"
		}
	};

	public List<StringOptionItem> SubjectSeparatorOptions { get; } = new List<StringOptionItem>
	{
		new StringOptionItem
		{
			Value = "SolidLine",
			Label = "Nét gạch liền (1/3 - 1/2 độ dài chữ)"
		},
		new StringOptionItem
		{
			Value = "FiveDashes",
			Label = "5 nét gạch rời (-----) - Văn bản Đảng"
		},
		new StringOptionItem
		{
			Value = "Asterisk",
			Label = "Một dấu sao (*)"
		},
		new StringOptionItem
		{
			Value = "ThreeAsterisks",
			Label = "Ba dấu sao (***)"
		},
		new StringOptionItem
		{
			Value = "None",
			Label = "Không kẻ đường gạch dưới"
		}
	};

	public List<StringOptionItem> RecipientPunctuationOptions { get; } = new List<StringOptionItem>
	{
		new StringOptionItem
		{
			Value = ";",
			Label = "Chấm phẩy (;) - Kết thúc bằng dấu chấm (.)"
		},
		new StringOptionItem
		{
			Value = ",",
			Label = "Dấu phẩy (,) - Kết thúc bằng dấu chấm (.)"
		},
		new StringOptionItem
		{
			Value = ".",
			Label = "Dấu chấm (.) ở tất cả các dòng"
		}
	};

	public ICommand AddRulePackCommand { get; }

	public ICommand DeleteRulePackCommand { get; }

	public ICommand ResetRulePackDefaultsCommand { get; }

	public ICommand DuplicateRulePackCommand { get; }

	public ICommand SanitizeRulePackComplianceCommand { get; }

	public ICommand RestoreAllBuiltInRulePacksCommand { get; }

	public ObservableCollection<AgencyProfile> Agencies
	{
		get
		{
			return _agencies;
		}
		set
		{
			SetProperty(ref _agencies, value, "Agencies");
		}
	}

	public AgencyProfile SelectedAgency
	{
		get
		{
			return _selectedAgency;
		}
		set
		{
			if (SetProperty(ref _selectedAgency, value, "SelectedAgency"))
			{
				OnPropertyChanged("AgencyAlias");
				OnPropertyChanged("ParentAgency");
				OnPropertyChanged("AgencyName");
				OnPropertyChanged("ExtraAgencyLine");
				OnPropertyChanged("ExtraAgencyLine2");
				OnPropertyChanged("AgencyUseThreeLines");
				OnPropertyChanged("AgencyUseFourLines");
				OnPropertyChanged("AgencyShowThreeLineStyleOptions");
				OnPropertyChanged("AgencyShowFourLineStyleOptions");
				NotifyAgencyBoldStyleChanged();
				OnPropertyChanged("Location");
				OnPropertyChanged("CodePrefix");
				OnPropertyChanged("IsSelectedAgencyDefault");
				OnPropertyChanged("AgencyRulePackId");
			}
		}
	}

	public string AgencyRulePackId
	{
		get
		{
			return _selectedAgency?.RulePackId;
		}
		set
		{
			RulePackOptionItem o = AvailableRulePacks.FirstOrDefault((RulePackOptionItem x) => x.Id == value);          // null: ô chọn đang nạp lại danh sách
			if (_selectedAgency != null && o != null && _selectedAgency.RulePackId != o.Id)
			{
				_selectedAgency.RulePackLabel = o.IsBuiltIn ? null : o.Name;
				_selectedAgency.RulePack = o.Type;
				_selectedAgency.RulePackId = o.Id;
				OnPropertyChanged("AgencyRulePackId");
			}
		}
	}

	public string AgencyAlias
	{
		get
		{
			return _selectedAgency?.Alias ?? string.Empty;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.Alias != value)
			{
				_selectedAgency.Alias = value;
				OnPropertyChanged("AgencyAlias");
			}
		}
	}

	public string ParentAgency
	{
		get
		{
			return _selectedAgency?.ParentAgency ?? string.Empty;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.ParentAgency != value)
			{
				_selectedAgency.ParentAgency = value;
				OnPropertyChanged("ParentAgency");
			}
		}
	}

	public string AgencyName
	{
		get
		{
			return _selectedAgency?.AgencyName ?? string.Empty;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.AgencyName != value)
			{
				_selectedAgency.AgencyName = value;
				OnPropertyChanged("AgencyName");
			}
		}
	}

	public string ExtraAgencyLine
	{
		get
		{
			return _selectedAgency?.ExtraAgencyLine ?? string.Empty;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.ExtraAgencyLine != value)
			{
				_selectedAgency.ExtraAgencyLine = value;
				OnPropertyChanged("ExtraAgencyLine");
				OnPropertyChanged("AgencyUseThreeLines");
				OnPropertyChanged("AgencyShowThreeLineStyleOptions");
				OnPropertyChanged("AgencyShowFourLineStyleOptions");
			}
		}
	}

	public string ExtraAgencyLine2
	{
		get
		{
			return _selectedAgency?.ExtraAgencyLine2 ?? string.Empty;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.ExtraAgencyLine2 != value)
			{
				_selectedAgency.ExtraAgencyLine2 = value;
				OnPropertyChanged("ExtraAgencyLine2");
				OnPropertyChanged("AgencyUseThreeLines");
				OnPropertyChanged("AgencyUseFourLines");
				OnPropertyChanged("AgencyShowThreeLineStyleOptions");
				OnPropertyChanged("AgencyShowFourLineStyleOptions");
			}
		}
	}

	public bool AgencyUseThreeLines
	{
		get
		{
			return _selectedAgency?.UseThreeLines ?? false;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.UseThreeLines != value)
			{
				_selectedAgency.UseThreeLines = value;
				OnPropertyChanged("AgencyUseThreeLines");
				OnPropertyChanged("AgencyUseFourLines");
				OnPropertyChanged("AgencyShowThreeLineStyleOptions");
				OnPropertyChanged("AgencyShowFourLineStyleOptions");
			}
		}
	}

	public bool AgencyUseFourLines
	{
		get
		{
			return _selectedAgency?.UseFourLines ?? false;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.UseFourLines != value)
			{
				_selectedAgency.UseFourLines = value;
				OnPropertyChanged("AgencyUseFourLines");
				OnPropertyChanged("AgencyUseThreeLines");
				OnPropertyChanged("AgencyShowThreeLineStyleOptions");
				OnPropertyChanged("AgencyShowFourLineStyleOptions");
				NotifyAgencyBoldStyleChanged();
			}
		}
	}

	public bool AgencyShowThreeLineStyleOptions => _selectedAgency?.ShowThreeLineStyleOptions ?? false;

	public bool AgencyShowFourLineStyleOptions => _selectedAgency?.ShowFourLineStyleOptions ?? false;

	public bool AgencyMiddleLineBold
	{
		get
		{
			return _selectedAgency?.MiddleLineBold ?? true;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.MiddleLineBold != value)
			{
				_selectedAgency.MiddleLineBold = value;
				NotifyAgencyBoldStyleChanged();
			}
		}
	}

	public bool AgencyMiddleLineNormal
	{
		get
		{
			return _selectedAgency?.MiddleLineNormal ?? false;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.MiddleLineNormal != value)
			{
				_selectedAgency.MiddleLineNormal = value;
				NotifyAgencyBoldStyleChanged();
			}
		}
	}

	public bool AgencyThirdLineBold
	{
		get
		{
			return _selectedAgency?.ThirdLineBold ?? true;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.ThirdLineBold != value)
			{
				_selectedAgency.ThirdLineBold = value;
				NotifyAgencyBoldStyleChanged();
			}
		}
	}

	public bool AgencyFourLineTwoSupTwoIss
	{
		get
		{
			return _selectedAgency?.FourLineTwoSupTwoIss ?? false;
		}
		set
		{
			if (_selectedAgency != null && value)
			{
				_selectedAgency.FourLineTwoSupTwoIss = true;
				NotifyAgencyBoldStyleChanged();
			}
		}
	}

	public bool AgencyFourLineOneSupThreeIss
	{
		get
		{
			return _selectedAgency?.FourLineOneSupThreeIss ?? true;
		}
		set
		{
			if (_selectedAgency != null && value)
			{
				_selectedAgency.FourLineOneSupThreeIss = true;
				NotifyAgencyBoldStyleChanged();
			}
		}
	}

	public bool AgencyFourLineThreeSupOneIss
	{
		get
		{
			return _selectedAgency?.FourLineThreeSupOneIss ?? false;
		}
		set
		{
			if (_selectedAgency != null && value)
			{
				_selectedAgency.FourLineThreeSupOneIss = true;
				NotifyAgencyBoldStyleChanged();
			}
		}
	}

	public string Location
	{
		get
		{
			return _selectedAgency?.Location ?? string.Empty;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.Location != value)
			{
				_selectedAgency.Location = value;
				OnPropertyChanged("Location");
			}
		}
	}

	public string CodePrefix
	{
		get
		{
			return _selectedAgency?.CodePrefix ?? string.Empty;
		}
		set
		{
			if (_selectedAgency != null && _selectedAgency.CodePrefix != value)
			{
				_selectedAgency.CodePrefix = value;
				OnPropertyChanged("CodePrefix");
			}
		}
	}

	public bool IsSelectedAgencyDefault
	{
		get
		{
			if (_selectedAgency != null)
			{
				return _selectedAgency.Id == _personalization?.SelectedAgencyId;
			}
			return false;
		}
		set
		{
			if (value && _selectedAgency != null && _personalization != null)
			{
				_personalization.SelectedAgencyId = _selectedAgency.Id;
				UseCustomAgency = true;
				OnPropertyChanged("IsSelectedAgencyDefault");
				StatusMessage = "Đã đặt '" + _selectedAgency.Alias + "' làm cơ quan ban hành mặc định.";
			}
		}
	}

	public bool UseCustomAgency
	{
		get
		{
			return _useCustomAgency;
		}
		set
		{
			if (SetProperty(ref _useCustomAgency, value, "UseCustomAgency"))
			{
				OnPropertyChanged("AgencyBadgeText");
			}
		}
	}

	public ICommand AddAgencyCommand { get; }

	public ICommand DeleteAgencyCommand { get; }

	public ObservableCollection<DocTitleProfile> DocTitles
	{
		get
		{
			return _docTitles;
		}
		set
		{
			SetProperty(ref _docTitles, value, "DocTitles");
		}
	}

	public DocTitleProfile SelectedDocTitle
	{
		get
		{
			return _selectedDocTitle;
		}
		set
		{
			if (SetProperty(ref _selectedDocTitle, value, "SelectedDocTitle"))
			{
				OnPropertyChanged("DocTitleAlias");
				OnPropertyChanged("DocTitleType");
				OnPropertyChanged("DocTitleSubject");
				OnPropertyChanged("DocTitleRulePackId");
			}
		}
	}

	public string DocTitleRulePackId
	{
		get
		{
			return _selectedDocTitle?.RulePackId;
		}
		set
		{
			RulePackOptionItem o = AvailableRulePacks.FirstOrDefault((RulePackOptionItem x) => x.Id == value);          // null: ô chọn đang nạp lại danh sách
			if (_selectedDocTitle != null && o != null && _selectedDocTitle.RulePackId != o.Id)
			{
				_selectedDocTitle.RulePack = o.Type;
				_selectedDocTitle.RulePackId = o.Id;
				OnPropertyChanged("DocTitleRulePackId");
			}
		}
	}

	public string DocTitleAlias
	{
		get
		{
			return _selectedDocTitle?.Alias ?? string.Empty;
		}
		set
		{
			if (_selectedDocTitle != null && _selectedDocTitle.Alias != value)
			{
				_selectedDocTitle.Alias = value;
				OnPropertyChanged("DocTitleAlias");
			}
		}
	}

	public string DocTitleType
	{
		get
		{
			return _selectedDocTitle?.DocType ?? string.Empty;
		}
		set
		{
			if (_selectedDocTitle != null && _selectedDocTitle.DocType != value)
			{
				_selectedDocTitle.DocType = value;
				OnPropertyChanged("DocTitleType");
			}
		}
	}

	public string DocTitleSubject
	{
		get
		{
			return _selectedDocTitle?.Subject ?? string.Empty;
		}
		set
		{
			if (_selectedDocTitle != null && _selectedDocTitle.Subject != value)
			{
				_selectedDocTitle.Subject = value;
				OnPropertyChanged("DocTitleSubject");
			}
		}
	}

	public ICommand AddDocTitleCommand { get; }

	public ICommand DeleteDocTitleCommand { get; }

	public ObservableCollection<SignerProfile> Signers
	{
		get
		{
			return _signers;
		}
		set
		{
			SetProperty(ref _signers, value, "Signers");
		}
	}

	public SignerProfile SelectedSigner
	{
		get
		{
			return _selectedSigner;
		}
		set
		{
			if (SetProperty(ref _selectedSigner, value, "SelectedSigner"))
			{
				OnPropertyChanged("SignerAlias");
				OnPropertyChanged("AuthorityTitle");
				OnPropertyChanged("Position");
				OnPropertyChanged("MilitaryRank");
				OnPropertyChanged("FullName");
				OnPropertyChanged("SignerRecipientList");
				OnPropertyChanged("SignerStorage");
				OnPropertyChanged("IsSelectedSignerDefault");
				OnPropertyChanged("SignerRulePackId");
			}
		}
	}

	public string SignerRulePackId
	{
		get
		{
			return _selectedSigner?.RulePackId;
		}
		set
		{
			RulePackOptionItem o = AvailableRulePacks.FirstOrDefault((RulePackOptionItem x) => x.Id == value);          // null: ô chọn đang nạp lại danh sách
			if (_selectedSigner != null && o != null && _selectedSigner.RulePackId != o.Id)
			{
				_selectedSigner.RulePack = o.Type;
				_selectedSigner.RulePackId = o.Id;
				OnPropertyChanged("SignerRulePackId");
			}
		}
	}

	public string SignerAlias
	{
		get
		{
			return _selectedSigner?.Alias ?? string.Empty;
		}
		set
		{
			if (_selectedSigner != null && _selectedSigner.Alias != value)
			{
				_selectedSigner.Alias = value;
				OnPropertyChanged("SignerAlias");
			}
		}
	}

	public string AuthorityTitle
	{
		get
		{
			return _selectedSigner?.AuthorityTitle ?? string.Empty;
		}
		set
		{
			if (_selectedSigner != null && _selectedSigner.AuthorityTitle != value)
			{
				_selectedSigner.AuthorityTitle = value;
				OnPropertyChanged("AuthorityTitle");
			}
		}
	}

	public string Position
	{
		get
		{
			return _selectedSigner?.Position ?? string.Empty;
		}
		set
		{
			if (_selectedSigner != null && _selectedSigner.Position != value)
			{
				_selectedSigner.Position = value;
				OnPropertyChanged("Position");
			}
		}
	}

	public string MilitaryRank
	{
		get
		{
			return _selectedSigner?.MilitaryRank ?? string.Empty;
		}
		set
		{
			if (_selectedSigner != null && _selectedSigner.MilitaryRank != value)
			{
				_selectedSigner.MilitaryRank = value;
				OnPropertyChanged("MilitaryRank");
			}
		}
	}

	public string FullName
	{
		get
		{
			return _selectedSigner?.FullName ?? string.Empty;
		}
		set
		{
			if (_selectedSigner != null && _selectedSigner.FullName != value)
			{
				_selectedSigner.FullName = value;
				OnPropertyChanged("FullName");
			}
		}
	}

	public string SignerRecipientList
	{
		get
		{
			return _selectedSigner?.RecipientList ?? string.Empty;
		}
		set
		{
			if (_selectedSigner != null && _selectedSigner.RecipientList != value)
			{
				_selectedSigner.RecipientList = value;
				OnPropertyChanged("SignerRecipientList");
			}
		}
	}

	public string SignerStorage
	{
		get
		{
			return _selectedSigner?.Storage ?? string.Empty;
		}
		set
		{
			if (_selectedSigner != null && _selectedSigner.Storage != value)
			{
				_selectedSigner.Storage = value;
				OnPropertyChanged("SignerStorage");
			}
		}
	}

	public bool IsSelectedSignerDefault
	{
		get
		{
			if (_selectedSigner != null)
			{
				return _selectedSigner.Id == _personalization?.SelectedSignerId;
			}
			return false;
		}
		set
		{
			if (value && _selectedSigner != null && _personalization != null)
			{
				_personalization.SelectedSignerId = _selectedSigner.Id;
				UseCustomSigner = true;
				OnPropertyChanged("IsSelectedSignerDefault");
				StatusMessage = "Đã đặt người ký '" + _selectedSigner.Alias + "' làm mặc định.";
			}
		}
	}

	public bool UseCustomSigner
	{
		get
		{
			return _useCustomSigner;
		}
		set
		{
			if (SetProperty(ref _useCustomSigner, value, "UseCustomSigner"))
			{
				OnPropertyChanged("SignerBadgeText");
			}
		}
	}

	public ICommand AddSignerCommand { get; }

	public ICommand DeleteSignerCommand { get; }

	public ObservableCollection<RecipientProfile> Recipients
	{
		get
		{
			return _recipients;
		}
		set
		{
			SetProperty(ref _recipients, value, "Recipients");
		}
	}

	public RecipientProfile SelectedRecipient
	{
		get
		{
			return _selectedRecipient;
		}
		set
		{
			if (SetProperty(ref _selectedRecipient, value, "SelectedRecipient"))
			{
				OnPropertyChanged("RecipientTitle");
				OnPropertyChanged("RecipientContent");
				OnPropertyChanged("IsSelectedRecipientDefault");
			}
		}
	}

	public string RecipientTitle
	{
		get
		{
			return _selectedRecipient?.Title ?? string.Empty;
		}
		set
		{
			if (_selectedRecipient != null && _selectedRecipient.Title != value)
			{
				_selectedRecipient.Title = value;
				OnPropertyChanged("RecipientTitle");
			}
		}
	}

	public string RecipientContent
	{
		get
		{
			return _selectedRecipient?.Content ?? string.Empty;
		}
		set
		{
			if (_selectedRecipient != null && _selectedRecipient.Content != value)
			{
				_selectedRecipient.Content = value;
				OnPropertyChanged("RecipientContent");
			}
		}
	}

	public bool IsSelectedRecipientDefault
	{
		get
		{
			if (_selectedRecipient != null)
			{
				return _selectedRecipient.Id == _personalization?.SelectedRecipientId;
			}
			return false;
		}
		set
		{
			if (value && _selectedRecipient != null && _personalization != null)
			{
				_personalization.SelectedRecipientId = _selectedRecipient.Id;
				OnPropertyChanged("IsSelectedRecipientDefault");
				StatusMessage = "Đã đặt nơi nhận '" + _selectedRecipient.Title + "' làm mặc định.";
			}
		}
	}

	public ICommand AddRecipientCommand { get; }

	public ICommand DeleteRecipientCommand { get; }

	public ObservableCollection<SpecialMarkProfile> SpecialMarks
	{
		get
		{
			return _specialMarks;
		}
		set
		{
			SetProperty(ref _specialMarks, value, "SpecialMarks");
		}
	}

	public SpecialMarkProfile SelectedSpecialMark
	{
		get
		{
			return _selectedSpecialMark;
		}
		set
		{
			if (SetProperty(ref _selectedSpecialMark, value, "SelectedSpecialMark"))
			{
				OnPropertyChanged("SpecialMarkAlias");
				OnPropertyChanged("SpecialMarkText");
				OnPropertyChanged("IsSpecialMarkRed");
				OnPropertyChanged("SpecialMarkRulePackId");
			}
		}
	}

	public string SpecialMarkRulePackId
	{
		get
		{
			return _selectedSpecialMark?.RulePackId;
		}
		set
		{
			RulePackOptionItem o = AvailableRulePacks.FirstOrDefault((RulePackOptionItem x) => x.Id == value);          // null: ô chọn đang nạp lại danh sách
			if (_selectedSpecialMark != null && o != null && _selectedSpecialMark.RulePackId != o.Id)
			{
				_selectedSpecialMark.RulePack = o.Type;
				_selectedSpecialMark.RulePackId = o.Id;
				OnPropertyChanged("SpecialMarkRulePackId");
			}
		}
	}

	public string SpecialMarkAlias
	{
		get
		{
			return _selectedSpecialMark?.Alias ?? string.Empty;
		}
		set
		{
			if (_selectedSpecialMark != null && _selectedSpecialMark.Alias != value)
			{
				_selectedSpecialMark.Alias = value;
				OnPropertyChanged("SpecialMarkAlias");
			}
		}
	}

	public string SpecialMarkText
	{
		get
		{
			return _selectedSpecialMark?.MarkText ?? string.Empty;
		}
		set
		{
			if (_selectedSpecialMark != null && _selectedSpecialMark.MarkText != value)
			{
				_selectedSpecialMark.MarkText = value;
				OnPropertyChanged("SpecialMarkText");
			}
		}
	}

	public bool IsSpecialMarkRed
	{
		get
		{
			return _selectedSpecialMark?.IsRed ?? true;
		}
		set
		{
			if (_selectedSpecialMark != null && _selectedSpecialMark.IsRed != value)
			{
				_selectedSpecialMark.IsRed = value;
				OnPropertyChanged("IsSpecialMarkRed");
			}
		}
	}

	public ICommand AddSpecialMarkCommand { get; }

	public ICommand DeleteSpecialMarkCommand { get; }

	public bool UseCustomMargins
	{
		get
		{
			return _useCustomMargins;
		}
		set
		{
			if (SetProperty(ref _useCustomMargins, value, "UseCustomMargins"))
			{
				OnPropertyChanged("MarginBadgeText");
			}
		}
	}

	public bool UseCustomParagraph
	{
		get
		{
			return _useCustomParagraph;
		}
		set
		{
			SetProperty(ref _useCustomParagraph, value, "UseCustomParagraph");
		}
	}

	public bool UseCustomTypography
	{
		get
		{
			return _useCustomTypography;
		}
		set
		{
			SetProperty(ref _useCustomTypography, value, "UseCustomTypography");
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
			SetProperty(ref _marginTopMm, value, "MarginTopMm");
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
			SetProperty(ref _marginBottomMm, value, "MarginBottomMm");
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
			SetProperty(ref _marginLeftMm, value, "MarginLeftMm");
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
			SetProperty(ref _marginRightMm, value, "MarginRightMm");
		}
	}

	public float FirstLineIndentCm
	{
		get
		{
			return _firstLineIndentCm;
		}
		set
		{
			SetProperty(ref _firstLineIndentCm, value, "FirstLineIndentCm");
		}
	}

	public string FirstLineIndentCmText
	{
		get
		{
			return _firstLineIndentCmText;
		}
		set
		{
			if (SetProperty(ref _firstLineIndentCmText, value, "FirstLineIndentCmText") && float.TryParse(value?.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var result))
			{
				FirstLineIndentCm = result;
			}
		}
	}

	public float SpacingAfterPt
	{
		get
		{
			return _spacingAfterPt;
		}
		set
		{
			SetProperty(ref _spacingAfterPt, value, "SpacingAfterPt");
		}
	}

	public string SpacingAfterPtText
	{
		get
		{
			return _spacingAfterPtText;
		}
		set
		{
			if (SetProperty(ref _spacingAfterPtText, value, "SpacingAfterPtText") && float.TryParse(value?.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var result))
			{
				SpacingAfterPt = result;
			}
		}
	}

	public string LineSpacingRule
	{
		get
		{
			return _lineSpacingRule;
		}
		set
		{
			SetProperty(ref _lineSpacingRule, value, "LineSpacingRule");
		}
	}

	public float SizeQuocHieu
	{
		get
		{
			return _sizeQuocHieu;
		}
		set
		{
			SetProperty(ref _sizeQuocHieu, value, "SizeQuocHieu");
		}
	}

	public float SizeTieuNgu
	{
		get
		{
			return _sizeTieuNgu;
		}
		set
		{
			SetProperty(ref _sizeTieuNgu, value, "SizeTieuNgu");
		}
	}

	public float SizeCoQuan
	{
		get
		{
			return _sizeCoQuan;
		}
		set
		{
			SetProperty(ref _sizeCoQuan, value, "SizeCoQuan");
		}
	}

	public float SizeSoKyHieu
	{
		get
		{
			return _sizeSoKyHieu;
		}
		set
		{
			SetProperty(ref _sizeSoKyHieu, value, "SizeSoKyHieu");
		}
	}

	public float SizeDiaDanh
	{
		get
		{
			return _sizeDiaDanh;
		}
		set
		{
			SetProperty(ref _sizeDiaDanh, value, "SizeDiaDanh");
		}
	}

	public float SizeTenLoai
	{
		get
		{
			return _sizeTenLoai;
		}
		set
		{
			SetProperty(ref _sizeTenLoai, value, "SizeTenLoai");
		}
	}

	public float SizeTrichYeu
	{
		get
		{
			return _sizeTrichYeu;
		}
		set
		{
			SetProperty(ref _sizeTrichYeu, value, "SizeTrichYeu");
		}
	}

	public float SizeThanBai
	{
		get
		{
			return _sizeThanBai;
		}
		set
		{
			SetProperty(ref _sizeThanBai, value, "SizeThanBai");
		}
	}

	public float SizeNoiNhan
	{
		get
		{
			return _sizeNoiNhan;
		}
		set
		{
			SetProperty(ref _sizeNoiNhan, value, "SizeNoiNhan");
		}
	}

	public float SizeChuKy
	{
		get
		{
			return _sizeChuKy;
		}
		set
		{
			SetProperty(ref _sizeChuKy, value, "SizeChuKy");
		}
	}

	public ICommand ResetCurrentMarginStandardCommand { get; }

	public ICommand ResetCurrentTypographyStandardCommand { get; }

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

	public bool IsSaved
	{
		get
		{
			return _isSaved;
		}
		set
		{
			SetProperty(ref _isSaved, value, "IsSaved");
		}
	}

	public ICommand SaveCommand { get; }

	public ICommand ResetCommand { get; }

	public ICommand CloseCommand { get; }

	public ICommand ExportSettingsCommand { get; }

	public ICommand ImportSettingsCommand { get; }

	public bool HealthReminderEnabled
	{
		get
		{
			return _healthReminderEnabled;
		}
		set
		{
			if (SetProperty(ref _healthReminderEnabled, value, "HealthReminderEnabled"))
			{
				OnPropertyChanged("HealthReminderBadgeText");
				IsSaved = false;
			}
		}
	}

	public int HealthReminderIntervalMinutes
	{
		get
		{
			return _healthReminderIntervalMinutes;
		}
		set
		{
			if (SetProperty(ref _healthReminderIntervalMinutes, value, "HealthReminderIntervalMinutes"))
			{
				OnPropertyChanged("HealthReminderBadgeText");
				IsSaved = false;
			}
		}
	}

	public int HealthReminderSnoozeMinutes
	{
		get
		{
			return _healthReminderSnoozeMinutes;
		}
		set
		{
			if (SetProperty(ref _healthReminderSnoozeMinutes, value, "HealthReminderSnoozeMinutes"))
			{
				IsSaved = false;
			}
		}
	}

	public int HealthReminderMaxPerShift
	{
		get
		{
			return _healthReminderMaxPerShift;
		}
		set
		{
			if (SetProperty(ref _healthReminderMaxPerShift, value, "HealthReminderMaxPerShift"))
			{
				IsSaved = false;
			}
		}
	}

	public ICommand PreviewHealthReminderCommand { get; }

	public ICommand OpenWordShortcutsCommand { get; }

	private void OnSelectedRulePackConfigPropertyChanged(object sender, PropertyChangedEventArgs e)
	{
		if (_isUpdatingRulePackConfig || _selectedRulePackConfig == null)
		{
			return;
		}
		if (e != null && string.Equals(e.PropertyName, "BaseType", StringComparison.Ordinal))
		{
			_isUpdatingRulePackConfig = true;
			try
			{
				_selectedRulePackConfig.ApplyDefaultsForBaseType(_selectedRulePackConfig.BaseType);
			}
			finally
			{
				_isUpdatingRulePackConfig = false;
			}
		}
		RefreshComplianceStatus();
	}

	private void RefreshComplianceStatus()
	{
		if (_selectedRulePackConfig == null)
		{
			SelectedRulePackLegalGuide = RulePackComplianceValidator.GetLegalGuidanceSummary(RulePackType.ND30_2020);
			IsSelectedRulePackCompliant = true;
			SelectedRulePackComplianceStatus = "✓ Hợp chuẩn quy định thể thức hiện hành";
		}
		else
		{
			SelectedRulePackLegalGuide = RulePackComplianceValidator.GetLegalGuidanceSummary(_selectedRulePackConfig.BaseType);
			ComplianceCheckResult complianceCheckResult = RulePackComplianceValidator.ValidateAndSanitize(_selectedRulePackConfig, applyFix: false);
			IsSelectedRulePackCompliant = complianceCheckResult.IsCompliant;
			SelectedRulePackComplianceStatus = complianceCheckResult.Summary;
		}
	}

	private void ExecuteAddRulePack()
	{
		int num = (RulePackConfigs?.Count ?? 0) + 1;
		RulePackType rulePackType = SelectedRulePackConfig?.BaseType ?? RulePackType.ND30_2020;
		RulePackConfig rulePackConfig = new RulePackConfig
		{
			Id = "custom_rule_" + Guid.NewGuid().ToString("N").Substring(0, 8),
			Name = $"Quy chuẩn tùy biến {num}",
			Description = "Quy chuẩn tùy biến tuân thủ quy định hiện hành",
			IsBuiltIn = false,
			BaseType = rulePackType
		};
		rulePackConfig.ApplyDefaultsForBaseType(rulePackType);
		RulePackConfigs.Add(rulePackConfig);
		SelectedRulePackConfig = rulePackConfig;
		OnPropertyChanged("RulePackBadgeText");
		OnPropertyChanged("CanDeleteSelectedRulePack");
		StatusMessage = "Đã thêm quy chuẩn mới: '" + rulePackConfig.Name + "'. Hãy tùy chỉnh thông số hợp chuẩn và bấm Lưu cài đặt.";
	}

	private void ExecuteDuplicateRulePack()
	{
		if (SelectedRulePackConfig != null)
		{
			RulePackConfig rulePackConfig = SelectedRulePackConfig.Clone();
			rulePackConfig.Id = "custom_rule_" + Guid.NewGuid().ToString("N").Substring(0, 8);
			rulePackConfig.Name = SelectedRulePackConfig.Name + " (Tùy chỉnh)";
			rulePackConfig.IsBuiltIn = false;
			RulePackComplianceValidator.SanitizeSafeBounds(rulePackConfig);
			RulePackConfigs.Add(rulePackConfig);
			SelectedRulePackConfig = rulePackConfig;
			OnPropertyChanged("RulePackBadgeText");
			OnPropertyChanged("CanDeleteSelectedRulePack");
			StatusMessage = "Đã nhân bản sang '" + rulePackConfig.Name + "'. Hãy chỉnh sửa thông số theo nhu cầu và bấm Lưu cài đặt.";
		}
	}

	private void ExecuteSanitizeRulePackCompliance()
	{
		if (SelectedRulePackConfig != null)
		{
			_isUpdatingRulePackConfig = true;
			try
			{
				ComplianceCheckResult complianceCheckResult = RulePackComplianceValidator.ValidateAndSanitize(SelectedRulePackConfig);
				StatusMessage = (complianceCheckResult.IsCompliant ? ("Quy chuẩn '" + SelectedRulePackConfig.Name + "' đã hoàn toàn hợp chuẩn quy định!") : string.Format("Đã tự động điều chỉnh {0} mục về đúng quy định: {1}", complianceCheckResult.Adjustments.Count, string.Join("; ", complianceCheckResult.Adjustments)));
			}
			finally
			{
				_isUpdatingRulePackConfig = false;
			}
			RefreshComplianceStatus();
		}
	}

	private void ExecuteRestoreAllBuiltInRulePacks()
	{
		if (_personalization == null)
		{
			_personalization = UserPersonalization.CreateDefault();
		}
		_personalization.RulePackConfigs = RulePackConfigs?.Select((RulePackConfig r) => r.Clone()).ToList() ?? new List<RulePackConfig>();
		_personalization.EnsureAllBuiltInRulePacks();
		RulePackConfigs = new ObservableCollection<RulePackConfig>(_personalization.RulePackConfigs.Select((RulePackConfig r) => r.Clone()));
		if (SelectedRulePackConfig != null)
		{
			SelectedRulePackConfig = RulePackConfigs.FirstOrDefault((RulePackConfig r) => string.Equals(r.Id, SelectedRulePackConfig.Id, StringComparison.OrdinalIgnoreCase)) ?? RulePackConfigs.FirstOrDefault();
		}
		else
		{
			SelectedRulePackConfig = RulePackConfigs.FirstOrDefault();
		}
		OnPropertyChanged("RulePackBadgeText");
		OnPropertyChanged("CanDeleteSelectedRulePack");
		StatusMessage = "Đã nạp đầy đủ các bộ quy chuẩn của Agribank, Nhà nước, Đảng, CAND, Quân đội, Đoàn và Công đoàn.";
	}

	private void ExecuteDeleteRulePack()
	{
		if (SelectedRulePackConfig != null)
		{
			if (RulePackConfigs == null || RulePackConfigs.Count <= 1)
			{
				StatusMessage = "Hệ thống cần duy trì ít nhất một quy chuẩn văn bản.";
				return;
			}
			string name = SelectedRulePackConfig.Name;
			int num = RulePackConfigs.IndexOf(SelectedRulePackConfig);
			RulePackConfigs.Remove(SelectedRulePackConfig);
			SelectedRulePackConfig = RulePackConfigs.ElementAtOrDefault(Math.Max(0, num - 1)) ?? RulePackConfigs.FirstOrDefault();
			OnPropertyChanged("RulePackBadgeText");
			OnPropertyChanged("CanDeleteSelectedRulePack");
			StatusMessage = "Đã xóa quy chuẩn '" + name + "'. Hãy bấm 'Lưu cài đặt' để áp dụng.";
		}
	}

	private void ExecuteResetRulePackDefaults()
	{
		if (SelectedRulePackConfig != null)
		{
			_isUpdatingRulePackConfig = true;
			try
			{
				SelectedRulePackConfig.ApplyDefaultsForBaseType(SelectedRulePackConfig.BaseType);
			}
			finally
			{
				_isUpdatingRulePackConfig = false;
			}
			RefreshComplianceStatus();
			StatusMessage = "Đã khôi phục thiết lập chuẩn cho quy chuẩn '" + SelectedRulePackConfig.Name + "'.";
		}
	}

	private void NotifyAgencyBoldStyleChanged()
	{
		OnPropertyChanged("AgencyMiddleLineBold");
		OnPropertyChanged("AgencyMiddleLineNormal");
		OnPropertyChanged("AgencyThirdLineBold");
		OnPropertyChanged("AgencyFourLineTwoSupTwoIss");
		OnPropertyChanged("AgencyFourLineOneSupThreeIss");
		OnPropertyChanged("AgencyFourLineThreeSupOneIss");
	}

	private void ExecuteAddAgency()
	{
		int num = (Agencies?.Count ?? 0) + 1;
		AgencyProfile agencyProfile = new AgencyProfile("agency_custom_" + Guid.NewGuid().ToString("N").Substring(0, 8), $"Khối cơ quan mới {num}", "NGÂN HÀNG NÔNG NGHIỆP\r\nVÀ PHÁT TRIỂN NÔNG THÔN VIỆT NAM", "CHI NHÁNH ...", "...", "NHNo.[chi nhánh]-[phòng]");
		agencyProfile.RulePackId = CurrentRulePackOption()?.Id;
		Agencies.Add(agencyProfile);
		RefreshRulePackOptions();
		SelectedAgency = agencyProfile;
		OnPropertyChanged("AgencyBadgeText");
		StatusMessage = "Đã thêm khối cơ quan mới: '" + agencyProfile.Alias + "'. Hãy tùy chỉnh thông tin và nhấn Lưu.";
	}

	private void ExecuteDeleteAgency()
	{
		if (SelectedAgency != null)
		{
			if (Agencies.Count <= 1)
			{
				StatusMessage = "Cần giữ lại ít nhất 1 khối cơ quan trong danh mục.";
				return;
			}
			string alias = SelectedAgency.Alias;
			int num = Agencies.IndexOf(SelectedAgency);
			Agencies.Remove(SelectedAgency);
			SelectedAgency = Agencies.ElementAtOrDefault(Math.Max(0, num - 1)) ?? Agencies.FirstOrDefault();
			OnPropertyChanged("AgencyBadgeText");
			StatusMessage = "Đã xóa khối cơ quan '" + alias + "'.";
		}
	}

	private void ExecuteAddDocTitle()
	{
		int num = (DocTitles?.Count ?? 0) + 1;
		DocTitleProfile docTitleProfile = new DocTitleProfile("doctitle_" + Guid.NewGuid().ToString("N").Substring(0, 8), $"Khối tiêu đề {num}", "CÔNG VĂN", "V/v ... / Kính gửi: ...");
		docTitleProfile.RulePackId = CurrentRulePackOption()?.Id;
		DocTitles.Add(docTitleProfile);
		RefreshRulePackOptions();
		SelectedDocTitle = docTitleProfile;
		OnPropertyChanged("DocTitleBadgeText");
		StatusMessage = "Đã thêm khối tên loại văn bản mới: '" + docTitleProfile.Alias + "'.";
	}

	private void ExecuteDeleteDocTitle()
	{
		if (SelectedDocTitle != null)
		{
			if (DocTitles.Count <= 1)
			{
				StatusMessage = "Cần giữ lại ít nhất 1 khối tên loại văn bản trong danh mục.";
				return;
			}
			string alias = SelectedDocTitle.Alias;
			int num = DocTitles.IndexOf(SelectedDocTitle);
			DocTitles.Remove(SelectedDocTitle);
			SelectedDocTitle = DocTitles.ElementAtOrDefault(Math.Max(0, num - 1)) ?? DocTitles.FirstOrDefault();
			OnPropertyChanged("DocTitleBadgeText");
			StatusMessage = "Đã xóa khối tên loại văn bản '" + alias + "'.";
		}
	}

	private void ExecuteAddSigner()
	{
		int num = (Signers?.Count ?? 0) + 1;
		SignerProfile signerProfile = new SignerProfile("signer_custom_" + Guid.NewGuid().ToString("N").Substring(0, 8), $"Mẫu chữ ký {num}", "KT. GIÁM ĐỐC", "PHÓ GIÁM ĐỐC", "...", "Ký thay Giám đốc", "", RulePackType.ND30_2020, "- Như Điều ...;\n- Lưu: VT, TH.", "- Lưu: VT, TH.");
		signerProfile.RulePackId = CurrentRulePackOption()?.Id;
		Signers.Add(signerProfile);
		RefreshRulePackOptions();
		SelectedSigner = signerProfile;
		OnPropertyChanged("SignerBadgeText");
		StatusMessage = "Đã thêm mẫu chữ ký & nơi nhận mới: '" + signerProfile.Alias + "'.";
	}

	private void ExecuteDeleteSigner()
	{
		if (SelectedSigner != null)
		{
			if (Signers.Count <= 1)
			{
				StatusMessage = "Cần giữ lại ít nhất 1 mẫu chữ ký & nơi nhận trong danh mục.";
				return;
			}
			string alias = SelectedSigner.Alias;
			int num = Signers.IndexOf(SelectedSigner);
			Signers.Remove(SelectedSigner);
			SelectedSigner = Signers.ElementAtOrDefault(Math.Max(0, num - 1)) ?? Signers.FirstOrDefault();
			OnPropertyChanged("SignerBadgeText");
			StatusMessage = "Đã xóa mẫu chữ ký & nơi nhận '" + alias + "'.";
		}
	}

	private void ExecuteAddRecipient()
	{
		int num = (Recipients?.Count ?? 0) + 1;
		RecipientProfile recipientProfile = new RecipientProfile("rec_custom_" + Guid.NewGuid().ToString("N").Substring(0, 8), $"Khối nơi nhận {num}", "- Như kính gửi;\n- Các đơn vị trực thuộc;\n- Lưu: VT, TH.");
		Recipients.Add(recipientProfile);
		SelectedRecipient = recipientProfile;
		OnPropertyChanged("RecipientBadgeText");
		StatusMessage = "Đã thêm khối nơi nhận mới: '" + recipientProfile.Title + "'.";
	}

	private void ExecuteDeleteRecipient()
	{
		if (SelectedRecipient != null)
		{
			if (Recipients.Count <= 1)
			{
				StatusMessage = "Cần giữ lại ít nhất 1 khối nơi nhận trong danh mục.";
				return;
			}
			string title = SelectedRecipient.Title;
			int num = Recipients.IndexOf(SelectedRecipient);
			Recipients.Remove(SelectedRecipient);
			SelectedRecipient = Recipients.ElementAtOrDefault(Math.Max(0, num - 1)) ?? Recipients.FirstOrDefault();
			OnPropertyChanged("RecipientBadgeText");
			StatusMessage = "Đã xóa khối nơi nhận '" + title + "'.";
		}
	}

	private void ExecuteAddSpecialMark()
	{
		int num = (SpecialMarks?.Count ?? 0) + 1;
		SpecialMarkProfile specialMarkProfile = new SpecialMarkProfile("sm_custom_" + Guid.NewGuid().ToString("N").Substring(0, 8), $"Ký hiệu mới {num}", "KHẨN");
		specialMarkProfile.RulePackId = CurrentRulePackOption()?.Id;
		SpecialMarks.Add(specialMarkProfile);
		RefreshRulePackOptions();
		SelectedSpecialMark = specialMarkProfile;
		OnPropertyChanged("SpecialMarkBadgeText");
		StatusMessage = "Đã thêm ký hiệu mới: '" + specialMarkProfile.Alias + "'.";
	}

	private void ExecuteDeleteSpecialMark()
	{
		if (SelectedSpecialMark != null)
		{
			if (SpecialMarks.Count <= 1)
			{
				StatusMessage = "Cần giữ lại ít nhất 1 ký hiệu trong danh mục.";
				return;
			}
			string alias = SelectedSpecialMark.Alias;
			int num = SpecialMarks.IndexOf(SelectedSpecialMark);
			SpecialMarks.Remove(SelectedSpecialMark);
			SelectedSpecialMark = SpecialMarks.ElementAtOrDefault(Math.Max(0, num - 1)) ?? SpecialMarks.FirstOrDefault();
			OnPropertyChanged("SpecialMarkBadgeText");
			StatusMessage = "Đã xóa ký hiệu '" + alias + "'.";
		}
	}

	public void NormalizeIndentText()
	{
		if (float.TryParse(FirstLineIndentCmText?.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var result))
		{
			FirstLineIndentCm = result;
			FirstLineIndentCmText = result.ToString("0.##", CultureInfo.InvariantCulture);
		}
	}

	public void NormalizeSpacingAfterText()
	{
		if (float.TryParse(SpacingAfterPtText?.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var result))
		{
			SpacingAfterPt = result;
			SpacingAfterPtText = result.ToString("0.##", CultureInfo.InvariantCulture);
		}
	}

	private void ExecuteResetMargins()
	{
		MarginTopMm = 20f;
		MarginBottomMm = 20f;
		MarginLeftMm = 30f;
		MarginRightMm = 15f;
		FirstLineIndentCm = 1f;
		FirstLineIndentCmText = "1";
		SpacingAfterPt = 6f;
		SpacingAfterPtText = "6";
		LineSpacingRule = "1.15 lines";
		StatusMessage = "Đã đưa thông số căn lề về chuẩn Nghị định 30/2020/NĐ-CP (20-20-30-15 mm).";
	}

	private void ExecuteResetTypography()
	{
		SizeQuocHieu = 13f;
		SizeTieuNgu = 14f;
		SizeCoQuan = 13f;
		SizeSoKyHieu = 14f;
		SizeDiaDanh = 14f;
		SizeTenLoai = 14f;
		SizeTrichYeu = 14f;
		SizeThanBai = 14f;
		SizeNoiNhan = 11f;
		SizeChuKy = 14f;
		StatusMessage = "Đã đưa kích thước cỡ chữ về quy chuẩn Nghị định 30/2020/NĐ-CP.";
	}

	private UserPersonalization BuildPersonalizationFromUiState(out int advisoryCount)
	{
		BeforeSaveAction?.Invoke();
		PullRulePacksFromEditor();
		advisoryCount = 0;
		if (_personalization == null)
		{
			_personalization = UserPersonalization.CreateDefault();
		}
		try
		{
			UserPersonalization userPersonalization = _repo.LoadPersonalization();
			if (userPersonalization != null && !string.IsNullOrWhiteSpace(userPersonalization.ChinhtaScanMode))
			{
				_personalization.ChinhtaScanMode = userPersonalization.ChinhtaScanMode;
			}
		}
		catch
		{
		}
		if (RulePackConfigs != null)
		{
			_isUpdatingRulePackConfig = true;
			try
			{
				foreach (RulePackConfig rulePackConfig in RulePackConfigs)
				{
					RulePackComplianceValidator.SanitizeSafeBounds(rulePackConfig);
					ComplianceCheckResult complianceCheckResult = RulePackComplianceValidator.ValidateAndSanitize(rulePackConfig, applyFix: false);
					if (complianceCheckResult != null && complianceCheckResult.Adjustments != null)
					{
						advisoryCount += complianceCheckResult.Adjustments.Count;
					}
				}
			}
			finally
			{
				_isUpdatingRulePackConfig = false;
			}
			RefreshComplianceStatus();
		}
		_personalization.RulePackConfigs = RulePackConfigs?.Select((RulePackConfig r) => r.Clone()).ToList() ?? new List<RulePackConfig>();
		if (SelectedRulePackConfig != null)
		{
			_personalization.ActiveRulePackId = SelectedRulePackConfig.Id;
			_personalization.ActiveRulePack = SelectedRulePackConfig.BaseType;
			if (_personalization.MarginsCustom == null)
			{
				_personalization.MarginsCustom = new MarginProfile();
			}
			_personalization.MarginsCustom.MarginTopMm = SelectedRulePackConfig.MarginTopMm;
			_personalization.MarginsCustom.MarginBottomMm = SelectedRulePackConfig.MarginBottomMm;
			_personalization.MarginsCustom.MarginLeftMm = SelectedRulePackConfig.MarginLeftMm;
			_personalization.MarginsCustom.MarginRightMm = SelectedRulePackConfig.MarginRightMm;
			_personalization.MarginsCustom.FirstLineIndentCm = SelectedRulePackConfig.FirstLineIndentCm;
			_personalization.MarginsCustom.SpacingAfterPt = SelectedRulePackConfig.SpacingAfterPt;
			_personalization.MarginsCustom.LineSpacingRule = SelectedRulePackConfig.LineSpacing;
		}
		List<AgencyProfile> list = Agencies?.Select((AgencyProfile a) => a.Clone()).ToList() ?? new List<AgencyProfile>();
		_personalization.AgenciesCustom = list;
		_personalization.AgenciesAdmin = list.Select((AgencyProfile a) => a.Clone()).ToList();
		_personalization.AgenciesParty = list.Select((AgencyProfile a) => a.Clone()).ToList();
		_personalization.AgenciesMilitary = list.Select((AgencyProfile a) => a.Clone()).ToList();
		_personalization.AgenciesYouth = list.Select((AgencyProfile a) => a.Clone()).ToList();
		_personalization.UseCustomAgency = true;
		if (SelectedAgency != null)
		{
			_personalization.SelectedAgencyId = SelectedAgency.Id;
		}
		else if (list.Count > 0)
		{
			_personalization.SelectedAgencyId = list[0].Id;
		}
		_personalization.DocTitles = DocTitles?.Select((DocTitleProfile d) => d.Clone()).ToList() ?? new List<DocTitleProfile>();
		List<SignerProfile> list2 = Signers?.Select((SignerProfile s) => s.Clone()).ToList() ?? new List<SignerProfile>();
		_personalization.SignersCustom = list2;
		_personalization.Signers = list2.Select((SignerProfile s) => s.Clone()).ToList();
		_personalization.SignersAdmin = list2.Select((SignerProfile s) => s.Clone()).ToList();
		_personalization.SignersParty = list2.Select((SignerProfile s) => s.Clone()).ToList();
		_personalization.SignersMilitary = list2.Select((SignerProfile s) => s.Clone()).ToList();
		_personalization.SignersYouth = list2.Select((SignerProfile s) => s.Clone()).ToList();
		_personalization.UseCustomSigner = true;
		if (SelectedSigner != null)
		{
			_personalization.SelectedSignerId = SelectedSigner.Id;
		}
		else if (list2.Count > 0)
		{
			_personalization.SelectedSignerId = list2[0].Id;
		}
		_personalization.Recipients = list2.Select((SignerProfile s) => new RecipientProfile(s.Id + "_rec", s.Alias ?? "Nơi nhận", (!string.IsNullOrEmpty(s.RecipientList)) ? s.RecipientList : "- Như trên;\n- Lưu: VT.", s.RulePack)).ToList();
		if (SelectedSigner != null)
		{
			_personalization.SelectedRecipientId = SelectedSigner.Id + "_rec";
		}
		else if (_personalization.Recipients.Count > 0)
		{
			_personalization.SelectedRecipientId = _personalization.Recipients[0].Id;
		}
		_personalization.SpecialMarks = SpecialMarks?.Select((SpecialMarkProfile m) => m.Clone()).ToList() ?? new List<SpecialMarkProfile>();
		NormalizeIndentText();
		NormalizeSpacingAfterText();
		_personalization.UseCustomMargins = true;
		_personalization.UseCustomParagraph = true;
		_personalization.UseCustomTypography = true;
		if (_personalization.MarginsCustom == null)
		{
			_personalization.MarginsCustom = MarginProfile.CreateND30Default();
		}
		if (_personalization.TypographyCustom == null)
		{
			_personalization.TypographyCustom = TypographyProfile.CreateND30Default();
		}
		if (SelectedRulePackConfig != null)
		{
			_personalization.MarginsCustom.MarginTopMm = SelectedRulePackConfig.MarginTopMm;
			_personalization.MarginsCustom.MarginBottomMm = SelectedRulePackConfig.MarginBottomMm;
			_personalization.MarginsCustom.MarginLeftMm = SelectedRulePackConfig.MarginLeftMm;
			_personalization.MarginsCustom.MarginRightMm = SelectedRulePackConfig.MarginRightMm;
			_personalization.MarginsCustom.FirstLineIndentCm = SelectedRulePackConfig.FirstLineIndentCm;
			_personalization.MarginsCustom.SpacingAfterPt = SelectedRulePackConfig.SpacingAfterPt;
			_personalization.MarginsCustom.LineSpacingRule = SelectedRulePackConfig.LineSpacing;
			_personalization.TypographyCustom.SizeQuocHieu = SelectedRulePackConfig.SizeQuocHieu;
			_personalization.TypographyCustom.SizeTieuNgu = SelectedRulePackConfig.SizeTieuNgu;
			_personalization.TypographyCustom.SizeCoQuan = SelectedRulePackConfig.SizeCoQuan;
			_personalization.TypographyCustom.SizeSoKyHieu = SelectedRulePackConfig.SizeSoKyHieu;
			_personalization.TypographyCustom.SizeDiaDanh = SelectedRulePackConfig.SizeDiaDanh;
			_personalization.TypographyCustom.SizeTenLoai = SelectedRulePackConfig.SizeTenLoai;
			_personalization.TypographyCustom.SizeTrichYeu = SelectedRulePackConfig.SizeTrichYeu;
			_personalization.TypographyCustom.SizeThanBai = SelectedRulePackConfig.FontSize;
			_personalization.TypographyCustom.SizeNoiNhan = SelectedRulePackConfig.SizeNoiNhan;
			_personalization.TypographyCustom.SizeChuKy = SelectedRulePackConfig.SizeChuKy;
		}
		else
		{
			_personalization.MarginsCustom.MarginTopMm = MarginTopMm;
			_personalization.MarginsCustom.MarginBottomMm = MarginBottomMm;
			_personalization.MarginsCustom.MarginLeftMm = MarginLeftMm;
			_personalization.MarginsCustom.MarginRightMm = MarginRightMm;
			_personalization.MarginsCustom.FirstLineIndentCm = FirstLineIndentCm;
			_personalization.MarginsCustom.SpacingAfterPt = SpacingAfterPt;
			_personalization.MarginsCustom.LineSpacingRule = LineSpacingRule;
			_personalization.TypographyCustom.SizeQuocHieu = SizeQuocHieu;
			_personalization.TypographyCustom.SizeTieuNgu = SizeTieuNgu;
			_personalization.TypographyCustom.SizeCoQuan = SizeCoQuan;
			_personalization.TypographyCustom.SizeSoKyHieu = SizeSoKyHieu;
			_personalization.TypographyCustom.SizeDiaDanh = SizeDiaDanh;
			_personalization.TypographyCustom.SizeTenLoai = SizeTenLoai;
			_personalization.TypographyCustom.SizeTrichYeu = SizeTrichYeu;
			_personalization.TypographyCustom.SizeThanBai = SizeThanBai;
			_personalization.TypographyCustom.SizeNoiNhan = SizeNoiNhan;
			_personalization.TypographyCustom.SizeChuKy = SizeChuKy;
		}
		_personalization.HealthReminderEnabled = HealthReminderEnabled;
		_personalization.HealthReminderIntervalMinutes = HealthReminderIntervalMinutes;
		_personalization.HealthReminderSnoozeMinutes = HealthReminderSnoozeMinutes;
		_personalization.HealthReminderMaxPerShift = HealthReminderMaxPerShift;
		return _personalization;
	}

	private void NotifyHostAfterSettingsChanged()
	{
		try
		{
			Type type = Type.GetType("HnaVB.Addin.Connect, HnaVB.Addin");
			if (!(type != null))
			{
				return;
			}
			object obj = type.GetProperty("Instance", BindingFlags.Static | BindingFlags.Public)?.GetValue(null, null);
			if (obj != null)
			{
				MethodInfo method = type.GetMethod("RefreshPersonalizationState", BindingFlags.Instance | BindingFlags.Public);
				if (method != null)
				{
					method.Invoke(obj, null);
				}
				else
				{
					type.GetMethod("InvalidateRibbon", BindingFlags.Instance | BindingFlags.Public)?.Invoke(obj, null);
				}
			}
		}
		catch
		{
		}
	}

	private void ExecuteSave()
	{
		try
		{
			SaveRulePacksAction?.Invoke();
			int advisoryCount;
			UserPersonalization userPersonalization = BuildPersonalizationFromUiState(out advisoryCount);
			KieuBridge.Remember(userPersonalization);
			try
			{
				HealthReminderService.Instance.ConfigureFromPersonalization(userPersonalization);
			}
			catch
			{
			}
			_repo.SavePersonalization(userPersonalization);
			IsSaved = true;
			StatusMessage = ((advisoryCount > 0) ? $"Đã lưu toàn bộ tùy chỉnh thành công! (Lưu ý: có {advisoryCount} thông số ngoài ngưỡng chuẩn — bấm 'Chuẩn hóa hợp chuẩn' nếu muốn đưa về chuẩn)." : "Đã lưu toàn bộ cấu hình quy chuẩn và mẫu thể thức thành công!");
			NotifyHostAfterSettingsChanged();
		}
		catch (Exception ex)
		{
			IsSaved = false;
			StatusMessage = "Lỗi khi lưu mẫu thể thức: " + ex.Message;
		}
	}

	public bool ExportSettingsToFile(string filePath, out string message)
	{
		try
		{
			int advisoryCount;
			UserPersonalization userPersonalization = BuildPersonalizationFromUiState(out advisoryCount);
			string correctWordsFilePath = null;
			string incorrectWordsFilePath = null;
			try
			{
				correctWordsFilePath = ChinhtaAISpellCheckHelper.GetCorrectWordsFilePath();
				incorrectWordsFilePath = ChinhtaAISpellCheckHelper.GetIncorrectWordsFilePath();
			}
			catch
			{
			}
			_repo.ExportSettingsBundle(userPersonalization, filePath, correctWordsFilePath, incorrectWordsFilePath);
			int num = userPersonalization.RulePackConfigs?.Count ?? 0;
			int num2 = userPersonalization.AgenciesCustom?.Count ?? 0;
			int num3 = userPersonalization.SignersCustom?.Count ?? 0;
			message = $"Đã xuất toàn bộ cài đặt ({num} quy chuẩn, {num2} mẫu cơ quan, {num3} mẫu chữ ký & từ điển chính tả) ra tệp:\n{filePath}";
			StatusMessage = "Đã xuất gói cài đặt thành công: " + Path.GetFileName(filePath);
			return true;
		}
		catch (Exception ex)
		{
			message = "Lỗi khi xuất cài đặt: " + ex.Message;
			StatusMessage = message;
			return false;
		}
	}

	public bool ImportSettingsFromFile(string filePath, out string summary)
	{
		string correctWordsFilePath = null;
		string incorrectWordsFilePath = null;
		try
		{
			correctWordsFilePath = ChinhtaAISpellCheckHelper.GetCorrectWordsFilePath();
			incorrectWordsFilePath = ChinhtaAISpellCheckHelper.GetIncorrectWordsFilePath();
		}
		catch
		{
		}
		if (!_repo.ImportSettingsBundle(filePath, out var imported, out summary, correctWordsFilePath, incorrectWordsFilePath))
		{
			StatusMessage = summary;
			return false;
		}
		LoadData();
		RulePacksReloadedAction?.Invoke(false);
		try
		{
			HealthReminderService.Instance.ConfigureFromPersonalization(imported);
		}
		catch
		{
		}
		try
		{
			ChinhtaWorkerClient.Instance.ReloadDictionaries();
		}
		catch
		{
		}
		IsSaved = true;
		StatusMessage = summary;
		NotifyHostAfterSettingsChanged();
		return true;
	}

	private void ExecuteExportSettings()
	{
		try
		{
			SaveFileDialog saveFileDialog = new SaveFileDialog
			{
				Title = "Xuất toàn bộ cài đặt & mẫu thể thức HNA Văn bản",
				Filter = "Gói cài đặt HNA Văn bản (*.json)|*.json",
				DefaultExt = ".json",
				FileName = $"HnaVB_CaiDat_{DateTime.Now:yyyyMMdd}.json",
				OverwritePrompt = true
			};
			if (saveFileDialog.ShowDialog() == true)
			{
				if (ExportSettingsToFile(saveFileDialog.FileName, out var message))
				{
					ModernMessageDialog.ShowSuccess(message, "Xuất cài đặt thành công");
				}
				else
				{
					ModernMessageDialog.ShowError(message, "Xuất cài đặt thất bại");
				}
			}
		}
		catch (Exception ex)
		{
			StatusMessage = "Lỗi khi xuất cài đặt: " + ex.Message;
			ModernMessageDialog.ShowError(StatusMessage, "Xuất cài đặt thất bại");
		}
	}

	private void ExecuteImportSettings()
	{
		try
		{
			OpenFileDialog openFileDialog = new OpenFileDialog
			{
				Title = "Nhập gói cài đặt & mẫu thể thức HNA Văn bản",
				Filter = "Gói cài đặt HNA Văn bản (*.json)|*.json|Tất cả tệp (*.*)|*.*",
				CheckFileExists = true
			};
			if (openFileDialog.ShowDialog() == true)
			{
				if (ImportSettingsFromFile(openFileDialog.FileName, out var summary))
				{
					ModernMessageDialog.ShowSuccess(summary + "\n\nBản sao lưu cấu hình cũ đã được tự động lưu (.bak) trong thư mục cấu hình HNA Văn bản.", "Nhập cài đặt thành công");
				}
				else
				{
					ModernMessageDialog.ShowError(summary, "Không thể nhập tệp cài đặt");
				}
			}
		}
		catch (Exception ex)
		{
			StatusMessage = "Lỗi khi nhập cài đặt: " + ex.Message;
			ModernMessageDialog.ShowError(StatusMessage, "Nhập cài đặt thất bại");
		}
	}

	private void ExecuteReset()
	{
		LoadData(UserPersonalization.CreateDefault());
		RulePacksReloadedAction?.Invoke(true);
		StatusMessage = "Đã nạp lại giá trị mặc định ban đầu (quy chuẩn tự tạo giữ nguyên). Bấm «Lưu cài đặt» để áp dụng.";
	}

	private void ExecuteClose()
	{
		CloseAction?.Invoke();
	}

	private void ExecutePreviewHealthReminder()
	{
		try
		{
			HealthReminderService.Instance.Configure(HealthReminderEnabled, HealthReminderIntervalMinutes, HealthReminderSnoozeMinutes, HealthReminderMaxPerShift);
			HealthReminderService.Instance.ShowPreview();
		}
		catch (Exception ex)
		{
			StatusMessage = "Không thể hiển thị thông báo thử: " + ex.Message;
		}
	}

	public PersonalizationViewModel()
		: this(null)
	{
	}

	public PersonalizationViewModel(string customConfigPath)
	{
		_repo = new JsonProfileRepository(customConfigPath);
		AddRulePackCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteAddRulePack();
		}, (Predicate<object>)null);
		DeleteRulePackCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteDeleteRulePack();
		}, (Predicate<object>)null);
		ResetRulePackDefaultsCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteResetRulePackDefaults();
		}, (Predicate<object>)null);
		DuplicateRulePackCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteDuplicateRulePack();
		}, (Predicate<object>)null);
		SanitizeRulePackComplianceCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteSanitizeRulePackCompliance();
		}, (Predicate<object>)null);
		RestoreAllBuiltInRulePacksCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteRestoreAllBuiltInRulePacks();
		}, (Predicate<object>)null);
		AddAgencyCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteAddAgency();
		}, (Predicate<object>)null);
		DeleteAgencyCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteDeleteAgency();
		}, (Predicate<object>)null);
		AddDocTitleCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteAddDocTitle();
		}, (Predicate<object>)null);
		DeleteDocTitleCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteDeleteDocTitle();
		}, (Predicate<object>)null);
		AddSignerCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteAddSigner();
		}, (Predicate<object>)null);
		DeleteSignerCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteDeleteSigner();
		}, (Predicate<object>)null);
		AddRecipientCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteAddRecipient();
		}, (Predicate<object>)null);
		DeleteRecipientCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteDeleteRecipient();
		}, (Predicate<object>)null);
		AddSpecialMarkCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteAddSpecialMark();
		}, (Predicate<object>)null);
		DeleteSpecialMarkCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteDeleteSpecialMark();
		}, (Predicate<object>)null);
		PreviewHealthReminderCommand = new RelayCommand((Action<object>)delegate
		{
			ExecutePreviewHealthReminder();
		}, (Predicate<object>)null);
		OpenWordShortcutsCommand = new RelayCommand((Action<object>)delegate
		{
			WordShortcutsDialog.ShowShortcuts((IntPtr)0);
		}, (Predicate<object>)null);
		ResetCurrentMarginStandardCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteResetMargins();
		}, (Predicate<object>)null);
		ResetCurrentTypographyStandardCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteResetTypography();
		}, (Predicate<object>)null);
		SaveCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteSave();
		}, (Predicate<object>)null);
		ResetCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteReset();
		}, (Predicate<object>)null);
		CloseCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteClose();
		}, (Predicate<object>)null);
		ExportSettingsCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteExportSettings();
		}, (Predicate<object>)null);
		ImportSettingsCommand = new RelayCommand((Action<object>)delegate
		{
			ExecuteImportSettings();
		}, (Predicate<object>)null);
		LoadData();
	}

	private void LoadData(UserPersonalization initial = null)
	{
		try
		{
			_personalization = initial ?? _repo.LoadPersonalization() ?? UserPersonalization.CreateDefault();
			_personalization.EnsureDefaultRulePacks();
			RulePackConfigs = new ObservableCollection<RulePackConfig>(_personalization.RulePackConfigs.Select((RulePackConfig r) => r.Clone()));
			SelectedRulePackConfig = null;
			if (!string.IsNullOrEmpty(_personalization.ActiveRulePackId))
			{
				SelectedRulePackConfig = RulePackConfigs.FirstOrDefault((RulePackConfig r) => string.Equals(r.Id, _personalization.ActiveRulePackId, StringComparison.OrdinalIgnoreCase)) ?? RulePackConfigs.FirstOrDefault();
			}
			else
			{
				SelectedRulePackConfig = RulePackConfigs.FirstOrDefault();
			}
			RefreshComplianceStatus();
			List<AgencyProfile> source = ((_personalization.AgenciesCustom != null && _personalization.AgenciesCustom.Count > 0) ? _personalization.AgenciesCustom : ((_personalization.AgenciesAdmin != null && _personalization.AgenciesAdmin.Count > 0) ? _personalization.AgenciesAdmin : new List<AgencyProfile>()));
			Agencies = new ObservableCollection<AgencyProfile>(source.Select((AgencyProfile a) => a.Clone()));
			if (!string.IsNullOrEmpty(_personalization.SelectedAgencyId))
			{
				SelectedAgency = Agencies.FirstOrDefault((AgencyProfile a) => a.Id == _personalization.SelectedAgencyId) ?? Agencies.FirstOrDefault();
			}
			else
			{
				SelectedAgency = Agencies.FirstOrDefault();
			}
			UseCustomAgency = _personalization.UseCustomAgency;
			List<DocTitleProfile> source2 = ((_personalization.DocTitles != null && _personalization.DocTitles.Count > 0) ? _personalization.DocTitles : UserPersonalization.CreateDefault().DocTitles);
			DocTitles = new ObservableCollection<DocTitleProfile>(source2.Select((DocTitleProfile d) => d.Clone()));
			SelectedDocTitle = DocTitles.FirstOrDefault();
			List<SignerProfile> source3 = ((_personalization.SignersCustom != null && _personalization.SignersCustom.Count > 0) ? _personalization.SignersCustom : ((_personalization.SignersAdmin != null && _personalization.SignersAdmin.Count > 0) ? _personalization.SignersAdmin : new List<SignerProfile>()));
			Signers = new ObservableCollection<SignerProfile>(source3.Select((SignerProfile s) => s.Clone()));
			foreach (SignerProfile signer in Signers)
			{
				if (string.IsNullOrWhiteSpace(signer.RecipientList))
				{
					signer.RecipientList = "- Như Điều ...;\n- Lưu: VT, TH.";
				}
			}
			if (!string.IsNullOrEmpty(_personalization.SelectedSignerId))
			{
				SelectedSigner = Signers.FirstOrDefault((SignerProfile s) => s.Id == _personalization.SelectedSignerId) ?? Signers.FirstOrDefault();
			}
			else
			{
				SelectedSigner = Signers.FirstOrDefault();
			}
			UseCustomSigner = _personalization.UseCustomSigner;
			List<RecipientProfile> source4 = ((_personalization.Recipients != null && _personalization.Recipients.Count > 0) ? _personalization.Recipients : UserPersonalization.CreateDefault().Recipients);
			Recipients = new ObservableCollection<RecipientProfile>(source4.Select((RecipientProfile r) => r.Clone()));
			if (!string.IsNullOrEmpty(_personalization.SelectedRecipientId))
			{
				SelectedRecipient = Recipients.FirstOrDefault((RecipientProfile r) => r.Id == _personalization.SelectedRecipientId) ?? Recipients.FirstOrDefault();
			}
			else
			{
				SelectedRecipient = Recipients.FirstOrDefault();
			}
			List<SpecialMarkProfile> source5 = ((_personalization.SpecialMarks != null && _personalization.SpecialMarks.Count > 0) ? _personalization.SpecialMarks : UserPersonalization.CreateDefault().SpecialMarks);
			SpecialMarks = new ObservableCollection<SpecialMarkProfile>(source5.Select((SpecialMarkProfile m) => m.Clone()));
			SelectedSpecialMark = SpecialMarks.FirstOrDefault();
			RefreshRulePackOptions();
			UseCustomMargins = _personalization.UseCustomMargins;
			UseCustomParagraph = _personalization.UseCustomParagraph;
			UseCustomTypography = _personalization.UseCustomTypography;
			MarginProfile marginProfile = _personalization.MarginsCustom ?? _personalization.MarginsAdmin ?? MarginProfile.CreateND30Default();
			MarginTopMm = marginProfile.MarginTopMm;
			MarginBottomMm = marginProfile.MarginBottomMm;
			MarginLeftMm = marginProfile.MarginLeftMm;
			MarginRightMm = marginProfile.MarginRightMm;
			FirstLineIndentCm = marginProfile.FirstLineIndentCm;
			FirstLineIndentCmText = marginProfile.FirstLineIndentCm.ToString("0.##", CultureInfo.InvariantCulture);
			SpacingAfterPt = marginProfile.SpacingAfterPt;
			SpacingAfterPtText = marginProfile.SpacingAfterPt.ToString("0.##", CultureInfo.InvariantCulture);
			LineSpacingRule = marginProfile.LineSpacingRule ?? "1.15 lines";
			TypographyProfile typographyProfile = _personalization.TypographyCustom ?? _personalization.TypographyAdmin ?? TypographyProfile.CreateND30Default();
			SizeQuocHieu = typographyProfile.SizeQuocHieu;
			SizeTieuNgu = typographyProfile.SizeTieuNgu;
			SizeCoQuan = typographyProfile.SizeCoQuan;
			SizeSoKyHieu = typographyProfile.SizeSoKyHieu;
			SizeDiaDanh = typographyProfile.SizeDiaDanh;
			SizeTenLoai = typographyProfile.SizeTenLoai;
			SizeTrichYeu = typographyProfile.SizeTrichYeu;
			SizeThanBai = typographyProfile.SizeThanBai;
			SizeNoiNhan = typographyProfile.SizeNoiNhan;
			SizeChuKy = typographyProfile.SizeChuKy;
			HealthReminderEnabled = _personalization.HealthReminderEnabled;
			HealthReminderIntervalMinutes = ((_personalization.HealthReminderIntervalMinutes > 0) ? _personalization.HealthReminderIntervalMinutes : 60);
			HealthReminderSnoozeMinutes = ((_personalization.HealthReminderSnoozeMinutes > 0) ? _personalization.HealthReminderSnoozeMinutes : 30);
			HealthReminderMaxPerShift = ((_personalization.HealthReminderMaxPerShift > 0) ? _personalization.HealthReminderMaxPerShift : 2);
			OnPropertyChanged("HealthReminderBadgeText");
			OnPropertyChanged("AgencyBadgeText");
			OnPropertyChanged("DocTitleBadgeText");
			OnPropertyChanged("SignerBadgeText");
			OnPropertyChanged("RecipientBadgeText");
			OnPropertyChanged("SpecialMarkBadgeText");
			OnPropertyChanged("MarginBadgeText");
			StatusMessage = "Sẵn sàng quản lý và tùy biến mẫu thể thức.";
		}
		catch (Exception ex)
		{
			StatusMessage = "Lỗi khi nạp cấu hình: " + ex.Message;
		}
	}
}
