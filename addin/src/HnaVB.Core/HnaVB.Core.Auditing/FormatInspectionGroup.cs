using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Runtime.CompilerServices;

namespace HnaVB.Core.Auditing
{
	public class FormatInspectionGroup : INotifyPropertyChanged
	{
		private bool _isExpanded = true;

		public FormatCheckGroupType GroupType { get; set; }

		public string GroupName { get; set; }

		public string IconGlyph { get; set; }

		public List<FormatInspectionItem> Items { get; set; } = new List<FormatInspectionItem>();

		public int TotalCount => Items?.Count ?? 0;

		public int IssuesCount => Items?.Count((FormatInspectionItem i) => i.HasIssue) ?? 0;

		public int PassedCount => Items?.Count((FormatInspectionItem i) => !i.HasIssue) ?? 0;

		public bool HasIssues => IssuesCount > 0;

		public string SummaryBadgeText
		{
			get
			{
				if (!HasIssues)
				{
					return "Tất cả đạt chuẩn";
				}
				return $"{IssuesCount} mục cần sửa";
			}
		}

		public string SummaryBadgeBg
		{
			get
			{
				if (!HasIssues)
				{
					return "#DCFCE7";
				}
				return "#FEE2E2";
			}
		}

		public string SummaryBadgeFg
		{
			get
			{
				if (!HasIssues)
				{
					return "#16A34A";
				}
				return "#DC2626";
			}
		}

		public bool IsExpanded
		{
			get
			{
				return _isExpanded;
			}
			set
			{
				if (_isExpanded != value)
				{
					_isExpanded = value;
					OnPropertyChanged("IsExpanded");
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
