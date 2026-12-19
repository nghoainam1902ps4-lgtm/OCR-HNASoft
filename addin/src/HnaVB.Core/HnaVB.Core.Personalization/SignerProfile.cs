using System;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using HnaVB.Core.Enums;

namespace HnaVB.Core.Personalization
{
	public class SignerProfile : INotifyPropertyChanged
	{
		private string _id;

		private string _alias;

		private string _authorityTitle;

		private string _position;

		private string _fullName;

		private string _militaryRank;

		private string _signerType;

		private RulePackType _rulePack;

		private string _recipientList;

		private string _storage;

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

		public string AuthorityTitle
		{
			get
			{
				return _authorityTitle;
			}
			set
			{
				if (_authorityTitle != value)
				{
					_authorityTitle = value;
					OnPropertyChanged("AuthorityTitle");
				}
			}
		}

		public string Position
		{
			get
			{
				return _position;
			}
			set
			{
				if (_position != value)
				{
					_position = value;
					OnPropertyChanged("Position");
				}
			}
		}

		public string FullName
		{
			get
			{
				return _fullName;
			}
			set
			{
				if (_fullName != value)
				{
					_fullName = value;
					OnPropertyChanged("FullName");
					OnPropertyChanged("DisplaySignerName");
				}
			}
		}

		public string MilitaryRank
		{
			get
			{
				return _militaryRank;
			}
			set
			{
				if (_militaryRank != value)
				{
					_militaryRank = value;
					OnPropertyChanged("MilitaryRank");
					OnPropertyChanged("DisplaySignerName");
				}
			}
		}

		public string SignerType
		{
			get
			{
				return _signerType;
			}
			set
			{
				if (_signerType != value)
				{
					_signerType = value;
					OnPropertyChanged("SignerType");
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

		public string RecipientList
		{
			get
			{
				return _recipientList;
			}
			set
			{
				if (_recipientList != value)
				{
					_recipientList = value;
					OnPropertyChanged("RecipientList");
				}
			}
		}

		public string Storage
		{
			get
			{
				return _storage;
			}
			set
			{
				if (_storage != value)
				{
					_storage = value;
					OnPropertyChanged("Storage");
				}
			}
		}

		public string DisplaySignerName
		{
			get
			{
				if (!string.IsNullOrEmpty(MilitaryRank))
				{
					return MilitaryRank.Trim() + " " + (FullName?.Trim() ?? string.Empty);
				}
				return FullName ?? string.Empty;
			}
		}

		public event PropertyChangedEventHandler PropertyChanged;

		protected void OnPropertyChanged([CallerMemberName] string propertyName = null)
		{
			this.PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
		}

		public SignerProfile()
		{
			Id = Guid.NewGuid().ToString("N");
			Alias = "Mẫu người ký mới";
			AuthorityTitle = string.Empty;
			Position = string.Empty;
			FullName = string.Empty;
			MilitaryRank = string.Empty;
			SignerType = string.Empty;
			RulePack = RulePackType.ND30_2020;
			RecipientList = string.Empty;
			Storage = string.Empty;
		}

		public SignerProfile(string id, string alias, string authorityTitle, string position, string fullName, string signerType, string militaryRank = "", RulePackType rulePack = RulePackType.ND30_2020, string recipientList = "", string storage = "")
		{
			Id = id;
			Alias = alias;
			AuthorityTitle = authorityTitle;
			Position = position;
			FullName = fullName;
			SignerType = signerType;
			MilitaryRank = militaryRank;
			RulePack = rulePack;
			RecipientList = recipientList ?? string.Empty;
			Storage = storage ?? string.Empty;
		}

		public SignerProfile Clone()
		{
			return new SignerProfile
			{
				Id = Id,
				Alias = Alias,
				AuthorityTitle = AuthorityTitle,
				Position = Position,
				FullName = FullName,
				MilitaryRank = MilitaryRank,
				SignerType = SignerType,
				RulePack = RulePack,
				RulePackId = RulePackId,
				RecipientList = RecipientList,
				Storage = Storage
			};
		}
	}
}
