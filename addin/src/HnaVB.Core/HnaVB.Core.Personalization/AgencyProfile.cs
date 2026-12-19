using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using HnaVB.Core.Enums;

namespace HnaVB.Core.Personalization
{
	public class AgencyProfile : INotifyPropertyChanged
	{
		private string _id;

		private string _alias;

		private string _parentAgency;

		private string _agencyName;

		private string _extraAgencyLine;

		private string _extraAgencyLine2;

		private bool _useThreeLines;

		private bool _useFourLines;

		private bool _middleLineBold = true;

		private bool _thirdLineBold = true;

		private string _location;

		private string _codePrefix;

		private RulePackType _rulePack;

		public string Id
		{
			get
			{
				return _id;
			}
			set
			{
				if (_id != value)
				{
					_id = value;
					OnPropertyChanged("Id");
				}
			}
		}

		public string Alias
		{
			get
			{
				return _alias;
			}
			set
			{
				if (_alias != value)
				{
					_alias = value;
					OnPropertyChanged("Alias");
				}
			}
		}

		public string ParentAgency
		{
			get
			{
				return _parentAgency;
			}
			set
			{
				if (_parentAgency != value)
				{
					_parentAgency = value;
					OnPropertyChanged("ParentAgency");
					NotifyPreviewChanged();
				}
			}
		}

		public string AgencyName
		{
			get
			{
				return _agencyName;
			}
			set
			{
				if (_agencyName != value)
				{
					_agencyName = value;
					OnPropertyChanged("AgencyName");
					NotifyPreviewChanged();
				}
			}
		}

		public string ExtraAgencyLine
		{
			get
			{
				return _extraAgencyLine;
			}
			set
			{
				if (_extraAgencyLine != value)
				{
					_extraAgencyLine = value;
					OnPropertyChanged("ExtraAgencyLine");
					if (!string.IsNullOrWhiteSpace(value) && !_useThreeLines)
					{
						_useThreeLines = true;
						OnPropertyChanged("UseThreeLines");
						NotifyLineModeChanged();
					}
					NotifyPreviewChanged();
				}
			}
		}

		public string ExtraAgencyLine2
		{
			get
			{
				return _extraAgencyLine2;
			}
			set
			{
				if (!(_extraAgencyLine2 != value))
				{
					return;
				}
				_extraAgencyLine2 = value;
				OnPropertyChanged("ExtraAgencyLine2");
				if (!string.IsNullOrWhiteSpace(value))
				{
					bool flag = false;
					if (!_useThreeLines)
					{
						_useThreeLines = true;
						OnPropertyChanged("UseThreeLines");
						flag = true;
					}
					if (!_useFourLines)
					{
						_useFourLines = true;
						OnPropertyChanged("UseFourLines");
						flag = true;
					}
					if (flag)
					{
						NotifyLineModeChanged();
					}
				}
				NotifyPreviewChanged();
			}
		}

		public bool UseThreeLines
		{
			get
			{
				return _useThreeLines;
			}
			set
			{
				if (_useThreeLines != value)
				{
					_useThreeLines = value;
					if (!_useThreeLines && _useFourLines)
					{
						_useFourLines = false;
						OnPropertyChanged("UseFourLines");
					}
					OnPropertyChanged("UseThreeLines");
					NotifyLineModeChanged();
					NotifyPreviewChanged();
				}
			}
		}

		public bool UseFourLines
		{
			get
			{
				return _useFourLines;
			}
			set
			{
				if (_useFourLines != value)
				{
					_useFourLines = value;
					if (_useFourLines && !_useThreeLines)
					{
						_useThreeLines = true;
						OnPropertyChanged("UseThreeLines");
					}
					OnPropertyChanged("UseFourLines");
					NotifyLineModeChanged();
					NotifyPreviewChanged();
				}
			}
		}

		public bool ShowThreeLineStyleOptions
		{
			get
			{
				if (_useThreeLines)
				{
					return !_useFourLines;
				}
				return false;
			}
		}

		public bool ShowFourLineStyleOptions
		{
			get
			{
				if (_useThreeLines)
				{
					return _useFourLines;
				}
				return false;
			}
		}

		public bool MiddleLineBold
		{
			get
			{
				return _middleLineBold;
			}
			set
			{
				if (_middleLineBold != value)
				{
					_middleLineBold = value;
					NotifyBoldStyleChanged();
					NotifyPreviewChanged();
				}
			}
		}

		public bool MiddleLineNormal
		{
			get
			{
				return !_middleLineBold;
			}
			set
			{
				MiddleLineBold = !value;
			}
		}

		public bool ThirdLineBold
		{
			get
			{
				return _thirdLineBold;
			}
			set
			{
				if (_thirdLineBold != value)
				{
					_thirdLineBold = value;
					NotifyBoldStyleChanged();
					NotifyPreviewChanged();
				}
			}
		}

		public bool FourLineTwoSupTwoIss
		{
			get
			{
				if (!_middleLineBold)
				{
					return _thirdLineBold;
				}
				return false;
			}
			set
			{
				if (value)
				{
					SetBoldFlags(middleBold: false, thirdBold: true);
				}
			}
		}

		public bool FourLineOneSupThreeIss
		{
			get
			{
				return _middleLineBold;
			}
			set
			{
				if (value)
				{
					SetBoldFlags(middleBold: true, thirdBold: true);
				}
			}
		}

		public bool FourLineThreeSupOneIss
		{
			get
			{
				if (!_middleLineBold)
				{
					return !_thirdLineBold;
				}
				return false;
			}
			set
			{
				if (value)
				{
					SetBoldFlags(middleBold: false, thirdBold: false);
				}
			}
		}

		public string Location
		{
			get
			{
				return _location;
			}
			set
			{
				if (_location != value)
				{
					_location = value;
					OnPropertyChanged("Location");
				}
			}
		}

		public string CodePrefix
		{
			get
			{
				return _codePrefix;
			}
			set
			{
				if (_codePrefix != value)
				{
					_codePrefix = value;
					OnPropertyChanged("CodePrefix");
				}
			}
		}

		private string _rulePackId = string.Empty;

		/// <summary>Mã quy chuẩn thể thức đã chọn cho mẫu này (AGRIBANK, ND30_2020, mã tự tạo); trống: theo quy chuẩn đang dùng.</summary>
		public string RulePackId
		{
			get
			{
				return _rulePackId;
			}
			set
			{
				if (_rulePackId != (value ?? string.Empty))
				{
					_rulePackId = value ?? string.Empty;
					OnPropertyChanged("RulePackId");
					OnPropertyChanged("RulePackDisplayBadge");
				}
			}
		}

		public RulePackType RulePack
		{
			get
			{
				return _rulePack;
			}
			set
			{
				if (_rulePack != value)
				{
					_rulePack = value;
					OnPropertyChanged("RulePack");
					NotifyPreviewChanged();
				}
			}
		}

		public string PreviewLine1
		{
			get
			{
				int issuingStartIndex;
				List<string> resolvedHeaderLines = GetResolvedHeaderLines(out issuingStartIndex);
				if (resolvedHeaderLines.Count < 1)
				{
					return "(TÊN CƠ QUAN)";
				}
				return resolvedHeaderLines[0].ToUpperInvariant();
			}
		}

		public string PreviewLine2
		{
			get
			{
				int issuingStartIndex;
				List<string> resolvedHeaderLines = GetResolvedHeaderLines(out issuingStartIndex);
				if (resolvedHeaderLines.Count < 2)
				{
					return string.Empty;
				}
				return resolvedHeaderLines[1].ToUpperInvariant();
			}
		}

		public string PreviewLine3
		{
			get
			{
				int issuingStartIndex;
				List<string> resolvedHeaderLines = GetResolvedHeaderLines(out issuingStartIndex);
				if (resolvedHeaderLines.Count < 3)
				{
					return string.Empty;
				}
				return resolvedHeaderLines[2].ToUpperInvariant();
			}
		}

		public string PreviewLine4
		{
			get
			{
				int issuingStartIndex;
				List<string> resolvedHeaderLines = GetResolvedHeaderLines(out issuingStartIndex);
				if (resolvedHeaderLines.Count < 4)
				{
					return string.Empty;
				}
				return resolvedHeaderLines[3].ToUpperInvariant();
			}
		}

		public bool HasPreviewLine2 => !string.IsNullOrEmpty(PreviewLine2);

		public bool HasPreviewLine3 => !string.IsNullOrEmpty(PreviewLine3);

		public bool HasPreviewLine4 => !string.IsNullOrEmpty(PreviewLine4);

		public bool IsPreviewLine1Bold
		{
			get
			{
				if (GetResolvedHeaderLines(out var issuingStartIndex).Count > 0)
				{
					return 0 >= issuingStartIndex;
				}
				return false;
			}
		}

		public bool IsPreviewLine2Bold
		{
			get
			{
				if (GetResolvedHeaderLines(out var issuingStartIndex).Count >= 2)
				{
					return 1 >= issuingStartIndex;
				}
				return false;
			}
		}

		public bool IsPreviewLine3Bold
		{
			get
			{
				if (GetResolvedHeaderLines(out var issuingStartIndex).Count >= 3)
				{
					return 2 >= issuingStartIndex;
				}
				return false;
			}
		}

		public bool IsPreviewLine4Bold
		{
			get
			{
				if (GetResolvedHeaderLines(out var issuingStartIndex).Count >= 4)
				{
					return 3 >= issuingStartIndex;
				}
				return false;
			}
		}

		public string PreviewRightHeader
		{
			get
			{
				switch (RulePack)
				{
				case RulePackType.HD05_VPTW:
					return "ĐẢNG CỘNG SẢN VIỆT NAM";
				case RulePackType.HD29_TWDTN:
					return "ĐOÀN TNCS HỒ CHÍ MINH";
				default:
					return "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
				}
			}
		}

		public bool PreviewHasMotto
		{
			get
			{
				if (RulePack != RulePackType.HD05_VPTW)
				{
					return RulePack != RulePackType.HD29_TWDTN;
				}
				return false;
			}
		}

		public string PreviewMotto
		{
			get
			{
				if (!PreviewHasMotto)
				{
					return string.Empty;
				}
				return "Độc lập - Tự do - Hạnh phúc";
			}
		}

		public string PreviewAgencySeparator
		{
			get
			{
				switch (RulePack)
				{
				case RulePackType.HD05_VPTW:
					return "*";
				case RulePackType.HD29_TWDTN:
					return "* * *";
				default:
					return "──────────";
				}
			}
		}

		/// <summary>Tên quy chuẩn tự tạo, để ghi trên nhãn; không lưu ra tệp.</summary>
		public string RulePackLabel { get; set; }

		public string RulePackDisplayBadge
		{
			get
			{
				if (!string.IsNullOrEmpty(RulePackLabel))
				{
					return RulePackLabel.Length > 14 ? RulePackLabel.Substring(0, 13).TrimEnd() + "…" : RulePackLabel;          // nhãn dài che mất tên mẫu
				}
				if (string.Equals(RulePackId, "AGRIBANK", StringComparison.OrdinalIgnoreCase))
				{
					return "Agribank (979)";
				}
				switch (RulePack)
				{
				case RulePackType.HD05_VPTW:
					return "Đảng (HĐ 05)";
				case RulePackType.HD29_TWDTN:
					return "Đoàn (HĐ 29)";
				case RulePackType.TT68_2023_BQP:
					return "Quân đội (TT 68)";
				case RulePackType.CAND_TT26_BCA:
					return "CAND (TT 26)";
				case RulePackType.CONGDOAN_QD933_TLD:
					return "Công đoàn (QĐ 933)";
				default:
					return "Hành chính (NĐ 30)";
				}
			}
		}

		public event PropertyChangedEventHandler PropertyChanged;

		protected void OnPropertyChanged([CallerMemberName] string propertyName = null)
		{
			this.PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
		}

		private void NotifyBoldStyleChanged()
		{
			OnPropertyChanged("MiddleLineBold");
			OnPropertyChanged("MiddleLineNormal");
			OnPropertyChanged("ThirdLineBold");
			OnPropertyChanged("FourLineTwoSupTwoIss");
			OnPropertyChanged("FourLineOneSupThreeIss");
			OnPropertyChanged("FourLineThreeSupOneIss");
		}

		private void NotifyLineModeChanged()
		{
			OnPropertyChanged("ShowThreeLineStyleOptions");
			OnPropertyChanged("ShowFourLineStyleOptions");
		}

		private void NotifyPreviewChanged()
		{
			OnPropertyChanged("PreviewLine1");
			OnPropertyChanged("PreviewLine2");
			OnPropertyChanged("PreviewLine3");
			OnPropertyChanged("PreviewLine4");
			OnPropertyChanged("HasPreviewLine2");
			OnPropertyChanged("HasPreviewLine3");
			OnPropertyChanged("HasPreviewLine4");
			OnPropertyChanged("IsPreviewLine1Bold");
			OnPropertyChanged("IsPreviewLine2Bold");
			OnPropertyChanged("IsPreviewLine3Bold");
			OnPropertyChanged("IsPreviewLine4Bold");
			OnPropertyChanged("PreviewRightHeader");
			OnPropertyChanged("PreviewMotto");
			OnPropertyChanged("PreviewHasMotto");
			OnPropertyChanged("PreviewAgencySeparator");
			OnPropertyChanged("RulePackDisplayBadge");
		}

		private void SetBoldFlags(bool middleBold, bool thirdBold)
		{
			if (_middleLineBold != middleBold || _thirdLineBold != thirdBold)
			{
				_middleLineBold = middleBold;
				_thirdLineBold = thirdBold;
				NotifyBoldStyleChanged();
				NotifyPreviewChanged();
			}
		}

		public List<string> GetResolvedHeaderLines(out int issuingStartIndex)
		{
			List<string> list = SplitLines(ParentAgency);
			List<string> collection = SplitLines(AgencyName);
			List<string> collection2 = (UseThreeLines ? SplitLines(ExtraAgencyLine) : new List<string>());
			List<string> collection3 = ((UseThreeLines && UseFourLines) ? SplitLines(ExtraAgencyLine2) : new List<string>());
			List<string> list2 = new List<string>();
			list2.AddRange(list);
			list2.AddRange(collection);
			list2.AddRange(collection2);
			list2.AddRange(collection3);
			if (list2.Count > 4)
			{
				list2 = list2.GetRange(0, 4);
			}
			if (list2.Count <= 1)
			{
				issuingStartIndex = 0;
				return list2;
			}
			if (list2.Count == 2)
			{
				issuingStartIndex = ((list.Count > 0) ? Math.Min(list.Count, 1) : 0);
				return list2;
			}
			if (list2.Count == 3)
			{
				if (list.Count >= 2)
				{
					issuingStartIndex = Math.Min(list.Count, list2.Count - 1);
				}
				else if (list.Count == 0)
				{
					issuingStartIndex = 0;
				}
				else
				{
					issuingStartIndex = (MiddleLineBold ? 1 : 2);
				}
				return list2;
			}
			if (list.Count >= 2)
			{
				issuingStartIndex = Math.Min(list.Count, list2.Count - 1);
			}
			else if (list.Count == 0)
			{
				issuingStartIndex = 0;
			}
			else if (MiddleLineBold)
			{
				issuingStartIndex = 1;
			}
			else if (ThirdLineBold)
			{
				issuingStartIndex = 2;
			}
			else
			{
				issuingStartIndex = 3;
			}
			return list2;
		}

		private static List<string> SplitLines(string raw)
		{
			List<string> list = new List<string>();
			if (string.IsNullOrWhiteSpace(raw))
			{
				return list;
			}
			string[] array = raw.Split(new string[4] { "\r\n", "\n", "\r", "\v" }, StringSplitOptions.RemoveEmptyEntries);
			for (int i = 0; i < array.Length; i++)
			{
				string text = array[i].Trim();
				if (!string.IsNullOrEmpty(text))
				{
					list.Add(text);
				}
			}
			return list;
		}

		public AgencyProfile()
		{
			Id = Guid.NewGuid().ToString("N");
			Alias = "Mẫu cơ quan mới";
			ParentAgency = string.Empty;
			AgencyName = string.Empty;
			_extraAgencyLine = string.Empty;
			_extraAgencyLine2 = string.Empty;
			_useThreeLines = false;
			_useFourLines = false;
			_middleLineBold = true;
			_thirdLineBold = true;
			Location = string.Empty;
			CodePrefix = string.Empty;
			RulePack = RulePackType.ND30_2020;
		}

		public AgencyProfile(string id, string alias, string parentAgency, string agencyName, string location, string codePrefix, RulePackType rulePack = RulePackType.ND30_2020, string extraAgencyLine = "", bool useThreeLines = false, bool middleLineBold = true, string extraAgencyLine2 = "", bool useFourLines = false, bool thirdLineBold = true)
		{
			Id = id;
			Alias = alias;
			ParentAgency = parentAgency;
			AgencyName = agencyName;
			_extraAgencyLine = extraAgencyLine ?? string.Empty;
			_extraAgencyLine2 = extraAgencyLine2 ?? string.Empty;
			_useFourLines = useFourLines || !string.IsNullOrWhiteSpace(_extraAgencyLine2);
			_useThreeLines = useThreeLines || _useFourLines || !string.IsNullOrWhiteSpace(_extraAgencyLine);
			_middleLineBold = middleLineBold;
			_thirdLineBold = thirdLineBold;
			Location = location;
			CodePrefix = codePrefix;
			RulePack = rulePack;
		}

		public AgencyProfile Clone()
		{
			return new AgencyProfile(Id, Alias, ParentAgency, AgencyName, Location, CodePrefix, RulePack, ExtraAgencyLine, UseThreeLines, MiddleLineBold, ExtraAgencyLine2, UseFourLines, ThirdLineBold)
			{
				RulePackId = RulePackId,
				RulePackLabel = RulePackLabel
			};
		}
	}
}
