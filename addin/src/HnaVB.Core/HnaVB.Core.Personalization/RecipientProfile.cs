using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using HnaVB.Core.Enums;

namespace HnaVB.Core.Personalization
{
	public class RecipientProfile : INotifyPropertyChanged
	{
		private string _id;

		private string _title;

		private string _content;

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

		public string Title
		{
			get
			{
				return _title;
			}
			set
			{
				if (_title != value)
				{
					_title = value;
					OnPropertyChanged("Title");
				}
			}
		}

		public string Content
		{
			get
			{
				return _content;
			}
			set
			{
				if (_content != value)
				{
					_content = value;
					OnPropertyChanged("Content");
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

		public RecipientProfile()
		{
			Id = Guid.NewGuid().ToString("N");
			Title = "Mẫu nơi nhận mới";
			Content = string.Empty;
			RulePack = RulePackType.ND30_2020;
		}

		public RecipientProfile(string id, string title, string content, RulePackType rulePack = RulePackType.ND30_2020)
		{
			Id = id;
			Title = title;
			Content = content;
			RulePack = rulePack;
		}

		public List<string> GetFormattedItems()
		{
			List<string> list = new List<string>();
			if (string.IsNullOrEmpty(Content))
			{
				return list;
			}
			string[] array = Content.Split(new char[2] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
			for (int i = 0; i < array.Length; i++)
			{
				string text = array[i].Trim();
				if (!string.IsNullOrEmpty(text))
				{
					if (!text.StartsWith("-"))
					{
						text = "- " + text;
					}
					list.Add(text);
				}
			}
			return list;
		}

		public RecipientProfile Clone()
		{
			return new RecipientProfile
			{
				Id = Id,
				Title = Title,
				Content = Content,
				RulePack = RulePack
			};
		}
	}
}
