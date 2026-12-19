using System;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using HnaVB.Core.Enums;

namespace HnaVB.Core.Personalization
{
	public class SpecialMarkProfile : INotifyPropertyChanged
	{
		private string _id;

		private string _alias;

		private string _markText;

		private bool _isRed;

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

		public string MarkText
		{
			get
			{
				return _markText;
			}
			set
			{
				if (_markText != value)
				{
					_markText = value;
					OnPropertyChanged("MarkText");
				}
			}
		}

		public bool IsRed
		{
			get
			{
				return _isRed;
			}
			set
			{
				if (_isRed != value)
				{
					_isRed = value;
					OnPropertyChanged("IsRed");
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
				}
			}
		}

		public event PropertyChangedEventHandler PropertyChanged;

		protected void OnPropertyChanged([CallerMemberName] string propertyName = null)
		{
			this.PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
		}

		public SpecialMarkProfile()
		{
			Id = Guid.NewGuid().ToString("N");
			Alias = "Khối ký hiệu mới";
			MarkText = "KHẨN";
			IsRed = true;
		}

		public SpecialMarkProfile(string id, string alias, string markText, bool isRed = true, RulePackType rulePack = RulePackType.ND30_2020)
		{
			Id = id ?? Guid.NewGuid().ToString("N");
			Alias = alias ?? string.Empty;
			MarkText = markText ?? string.Empty;
			IsRed = isRed;
			RulePack = rulePack;
		}

		public SpecialMarkProfile Clone()
		{
			return new SpecialMarkProfile
			{
				Id = Id,
				Alias = Alias,
				MarkText = MarkText,
				IsRed = IsRed,
				RulePack = RulePack,
				RulePackId = RulePackId
			};
		}
	}
}
