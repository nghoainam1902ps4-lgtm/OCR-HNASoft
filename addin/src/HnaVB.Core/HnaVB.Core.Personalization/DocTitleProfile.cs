using System;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using HnaVB.Core.Enums;

namespace HnaVB.Core.Personalization
{
	public class DocTitleProfile : INotifyPropertyChanged
	{
		private string _id;

		private string _alias;

		private string _docType;

		private string _subject;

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

		public string DocType
		{
			get
			{
				return _docType;
			}
			set
			{
				if (_docType != value)
				{
					_docType = value;
					OnPropertyChanged("DocType");
				}
			}
		}

		public string Subject
		{
			get
			{
				return _subject;
			}
			set
			{
				if (_subject != value)
				{
					_subject = value;
					OnPropertyChanged("Subject");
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

		public DocTitleProfile()
		{
			Id = Guid.NewGuid().ToString("N");
			Alias = "Khối tiêu đề mới";
			DocType = "CÔNG VĂN";
			Subject = "V/v ...";
			RulePack = RulePackType.ND30_2020;
		}

		public DocTitleProfile(string id, string alias, string docType, string subject, RulePackType rulePack = RulePackType.ND30_2020)
		{
			Id = id ?? Guid.NewGuid().ToString("N");
			Alias = alias ?? string.Empty;
			DocType = docType ?? string.Empty;
			Subject = subject ?? string.Empty;
			RulePack = rulePack;
		}

		public DocTitleProfile Clone()
		{
			return new DocTitleProfile
			{
				Id = Id,
				Alias = Alias,
				DocType = DocType,
				Subject = Subject,
				RulePack = RulePack,
				RulePackId = RulePackId
			};
		}
	}
}
