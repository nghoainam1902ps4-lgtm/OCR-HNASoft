using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.CompilerServices;

namespace HnaVB.UI.Common;

public class ShortcutItem : INotifyPropertyChanged
{
	private bool _isHighlighted;

	public List<string> Keys { get; set; } = new List<string>();

	public string ActionText { get; set; } = string.Empty;

	public string KeyComboCode { get; set; } = string.Empty;

	public bool IsHighlighted
	{
		get
		{
			return _isHighlighted;
		}
		set
		{
			if (_isHighlighted != value)
			{
				_isHighlighted = value;
				OnPropertyChanged("IsHighlighted");
			}
		}
	}

	public List<KeycapPart> KeyParts
	{
		get
		{
			List<KeycapPart> list = new List<KeycapPart>();
			if (Keys == null)
			{
				return list;
			}
			for (int i = 0; i < Keys.Count; i++)
			{
				list.Add(new KeycapPart
				{
					KeyText = Keys[i],
					HasNext = (i < Keys.Count - 1)
				});
			}
			return list;
		}
	}

	public string KeyComboText => string.Join(" + ", Keys);

	public event PropertyChangedEventHandler PropertyChanged;

	private void OnPropertyChanged([CallerMemberName] string propName = null)
	{
		this.PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propName));
	}
}
