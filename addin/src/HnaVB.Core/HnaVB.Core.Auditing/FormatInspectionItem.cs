using System.ComponentModel;
using System.Runtime.CompilerServices;

namespace HnaVB.Core.Auditing
{
	public class FormatInspectionItem : INotifyPropertyChanged
	{
		private bool _isSelected;

		public string Id { get; set; }

		public FormatCheckGroupType GroupType { get; set; }

		public string GroupName { get; set; }

		public string Title { get; set; }

		public string Description { get; set; }

		public FormatCheckStatus Status { get; set; }

		public string CurrentValue { get; set; }

		public string StandardValue { get; set; }

		public string RecommendedAction { get; set; }

		public bool HasIssue => Status != FormatCheckStatus.Passed;

		public bool IsSelected
		{
			get
			{
				return _isSelected;
			}
			set
			{
				if (_isSelected != value)
				{
					_isSelected = value;
					OnPropertyChanged("IsSelected");
				}
			}
		}

		public string StatusBadgeText
		{
			get
			{
				switch (Status)
				{
				case FormatCheckStatus.NeedsFix:
					return "Cần sửa";
				case FormatCheckStatus.Warning:
					return "Khuyến nghị";
				default:
					return "Đạt chuẩn";
				}
			}
		}

		public string StatusIconGlyph
		{
			get
			{
				switch (Status)
				{
				case FormatCheckStatus.NeedsFix:
					return "✕";
				case FormatCheckStatus.Warning:
					return "⚠";
				default:
					return "✓";
				}
			}
		}

		public string BadgeBgColor
		{
			get
			{
				switch (Status)
				{
				case FormatCheckStatus.NeedsFix:
					return "#FEE2E2";
				case FormatCheckStatus.Warning:
					return "#FEF3C7";
				default:
					return "#DCFCE7";
				}
			}
		}

		public string BadgeFgColor
		{
			get
			{
				switch (Status)
				{
				case FormatCheckStatus.NeedsFix:
					return "#DC2626";
				case FormatCheckStatus.Warning:
					return "#D97706";
				default:
					return "#16A34A";
				}
			}
		}

		public event PropertyChangedEventHandler PropertyChanged;

		protected void OnPropertyChanged([CallerMemberName] string prop = null)
		{
			this.PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
		}
	}
}
