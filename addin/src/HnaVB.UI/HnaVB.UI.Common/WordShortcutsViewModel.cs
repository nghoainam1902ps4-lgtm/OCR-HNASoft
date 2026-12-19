using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows.Input;

namespace HnaVB.UI.Common;

public class WordShortcutsViewModel : INotifyPropertyChanged
{
	private string _statusMessage = "Mẹo: Bấm thử một phím trên bàn phím để tra cứu nhanh vị trí";

	private bool _isStatusHighlighted;

	public ObservableCollection<ShortcutItem> Column1 { get; } = new ObservableCollection<ShortcutItem>();

	public ObservableCollection<ShortcutItem> Column2 { get; } = new ObservableCollection<ShortcutItem>();

	public List<ShortcutItem> AllItems { get; } = new List<ShortcutItem>();

	public string StatusMessage
	{
		get
		{
			return _statusMessage;
		}
		set
		{
			if (_statusMessage != value)
			{
				_statusMessage = value;
				OnPropertyChanged("StatusMessage");
			}
		}
	}

	public bool IsStatusHighlighted
	{
		get
		{
			return _isStatusHighlighted;
		}
		set
		{
			if (_isStatusHighlighted != value)
			{
				_isStatusHighlighted = value;
				OnPropertyChanged("IsStatusHighlighted");
			}
		}
	}

	public event PropertyChangedEventHandler PropertyChanged;

	public WordShortcutsViewModel()
	{
		LoadAllShortcuts();
	}

	private void LoadAllShortcuts()
	{
		Column1.Clear();
		Column2.Clear();
		AllItems.Clear();
		AddCol1("Ctrl", "O", "Mở tài liệu mới", "Ctrl+O");
		AddCol1("Ctrl", "A", "Chọn tất cả", "Ctrl+A");
		AddCol1("Ctrl", "B", "In đậm văn bản", "Ctrl+B");
		AddCol1("F12", "", "Lưu thành (Save As)", "F12");
		AddCol1("Ctrl", "P", "In tài liệu", "Ctrl+P");
		AddCol1("Ctrl", "W", "Đóng tài liệu", "Ctrl+W");
		AddCol1("Ctrl", "Z", "Hoàn tác", "Ctrl+Z");
		AddCol1("Ctrl", "Y", "Làm lại", "Ctrl+Y");
		AddCol1("Ctrl", "C", "Sao chép", "Ctrl+C");
		AddCol1("Ctrl", "X", "Cắt", "Ctrl+X");
		AddCol1("Ctrl", "V", "Dán", "Ctrl+V");
		AddCol1("Ctrl", "L", "Căn lề trái", "Ctrl+L");
		AddCol1("Ctrl", "U", "Gạch chân", "Ctrl+U");
		AddCol1("Ctrl", "T", "Thụt lề treo (Hanging indent)", "Ctrl+T");
		AddCol1("Ctrl", "N", "Tạo tài liệu mới", "Ctrl+N");
		AddCol1("Ctrl", "I", "In nghiêng", "Ctrl+I");
		AddCol2("Ctrl", "S", "Lưu tài liệu", "Ctrl+S");
		AddCol2("Ctrl", "K", "Chèn siêu liên kết (Hyperlink)", "Ctrl+K");
		AddCol2("Ctrl", "Q", "Căn lề trái và xóa thụt đầu dòng", "Ctrl+Q");
		AddCol2("Ctrl", "E", "Căn giữa", "Ctrl+E");
		AddCol2("Ctrl", "R", "Căn lề phải", "Ctrl+R");
		AddCol2("Ctrl", "J", "Căn đều hai bên", "Ctrl+J");
		AddCol2("Ctrl", "1", "Giãn dòng đơn (1.0)", "Ctrl+1");
		AddCol2("Ctrl", "2", "Giãn dòng kép (2.0)", "Ctrl+2");
		AddCol2("Ctrl", "5", "Giãn dòng 1.5", "Ctrl+5");
		AddCol2("Ctrl", "M", "Tăng thụt đầu dòng", "Ctrl+M");
		AddCol2("Ctrl", "Shift", "M", "Giảm thụt đầu dòng", "Ctrl+Shift+M");
		AddCol2("Ctrl", "D", "Thay đổi cỡ chữ (Font size)", "Ctrl+D");
		AddCol2("Ctrl", "Shift", ">", "Tăng cỡ chữ", "Ctrl+Shift+>");
		AddCol2("Ctrl", "Shift", "<", "Giảm cỡ chữ", "Ctrl+Shift+<");
		AddCol2("Ctrl", "Home", "Về đầu tài liệu", "Ctrl+Home");
		AddCol2("Ctrl", "End", "Về cuối tài liệu", "Ctrl+End");
	}

	private void AddCol1(string k1, string k2, string action, string code)
	{
		List<string> list = new List<string>();
		if (!string.IsNullOrEmpty(k1))
		{
			list.Add(k1);
		}
		if (!string.IsNullOrEmpty(k2))
		{
			list.Add(k2);
		}
		ShortcutItem item = new ShortcutItem
		{
			Keys = list,
			ActionText = action,
			KeyComboCode = code
		};
		Column1.Add(item);
		AllItems.Add(item);
	}

	private void AddCol2(string k1, string k2, string action, string code)
	{
		List<string> list = new List<string>();
		if (!string.IsNullOrEmpty(k1))
		{
			list.Add(k1);
		}
		if (!string.IsNullOrEmpty(k2))
		{
			list.Add(k2);
		}
		ShortcutItem item = new ShortcutItem
		{
			Keys = list,
			ActionText = action,
			KeyComboCode = code
		};
		Column2.Add(item);
		AllItems.Add(item);
	}

	private void AddCol2(string k1, string k2, string k3, string action, string code)
	{
		List<string> list = new List<string>();
		if (!string.IsNullOrEmpty(k1))
		{
			list.Add(k1);
		}
		if (!string.IsNullOrEmpty(k2))
		{
			list.Add(k2);
		}
		if (!string.IsNullOrEmpty(k3))
		{
			list.Add(k3);
		}
		ShortcutItem item = new ShortcutItem
		{
			Keys = list,
			ActionText = action,
			KeyComboCode = code
		};
		Column2.Add(item);
		AllItems.Add(item);
	}

	public ShortcutItem HighlightMatchedKey(Key key, ModifierKeys modifiers)
	{
		bool flag = (modifiers & ModifierKeys.Control) != 0;
		bool flag2 = (modifiers & ModifierKeys.Shift) != 0;
		ShortcutItem shortcutItem = null;
		foreach (ShortcutItem allItem in AllItems)
		{
			bool flag3 = false;
			if (key == Key.F12 && allItem.KeyComboCode == "F12")
			{
				flag3 = true;
			}
			else if (flag && key == Key.O && allItem.KeyComboCode == "Ctrl+O")
			{
				flag3 = true;
			}
			else if (flag && key == Key.A && allItem.KeyComboCode == "Ctrl+A")
			{
				flag3 = true;
			}
			else if (flag && key == Key.B && allItem.KeyComboCode == "Ctrl+B")
			{
				flag3 = true;
			}
			else if (flag && key == Key.P && allItem.KeyComboCode == "Ctrl+P")
			{
				flag3 = true;
			}
			else if (flag && key == Key.W && allItem.KeyComboCode == "Ctrl+W")
			{
				flag3 = true;
			}
			else if (flag && key == Key.Z && allItem.KeyComboCode == "Ctrl+Z")
			{
				flag3 = true;
			}
			else if (flag && key == Key.Y && allItem.KeyComboCode == "Ctrl+Y")
			{
				flag3 = true;
			}
			else if (flag && key == Key.C && allItem.KeyComboCode == "Ctrl+C")
			{
				flag3 = true;
			}
			else if (flag && key == Key.X && allItem.KeyComboCode == "Ctrl+X")
			{
				flag3 = true;
			}
			else if (flag && key == Key.V && allItem.KeyComboCode == "Ctrl+V")
			{
				flag3 = true;
			}
			else if (flag && key == Key.L && allItem.KeyComboCode == "Ctrl+L")
			{
				flag3 = true;
			}
			else if (flag && key == Key.U && allItem.KeyComboCode == "Ctrl+U")
			{
				flag3 = true;
			}
			else if (flag && !flag2 && key == Key.T && allItem.KeyComboCode == "Ctrl+T")
			{
				flag3 = true;
			}
			else if (flag && key == Key.N && allItem.KeyComboCode == "Ctrl+N")
			{
				flag3 = true;
			}
			else if (flag && key == Key.I && allItem.KeyComboCode == "Ctrl+I")
			{
				flag3 = true;
			}
			else if (flag && key == Key.S && allItem.KeyComboCode == "Ctrl+S")
			{
				flag3 = true;
			}
			else if (flag && key == Key.K && allItem.KeyComboCode == "Ctrl+K")
			{
				flag3 = true;
			}
			else if (flag && key == Key.Q && allItem.KeyComboCode == "Ctrl+Q")
			{
				flag3 = true;
			}
			else if (flag && key == Key.E && allItem.KeyComboCode == "Ctrl+E")
			{
				flag3 = true;
			}
			else if (flag && key == Key.R && allItem.KeyComboCode == "Ctrl+R")
			{
				flag3 = true;
			}
			else if (flag && key == Key.J && allItem.KeyComboCode == "Ctrl+J")
			{
				flag3 = true;
			}
			else if (flag && key == Key.D1 && allItem.KeyComboCode == "Ctrl+1")
			{
				flag3 = true;
			}
			else if (flag && key == Key.D2 && allItem.KeyComboCode == "Ctrl+2")
			{
				flag3 = true;
			}
			else if (flag && key == Key.D5 && allItem.KeyComboCode == "Ctrl+5")
			{
				flag3 = true;
			}
			else if (flag && !flag2 && key == Key.M && allItem.KeyComboCode == "Ctrl+M")
			{
				flag3 = true;
			}
			else if (flag && flag2 && key == Key.M && allItem.KeyComboCode == "Ctrl+Shift+M")
			{
				flag3 = true;
			}
			else if (flag && key == Key.D && allItem.KeyComboCode == "Ctrl+D")
			{
				flag3 = true;
			}
			else if (flag && flag2 && (key == Key.OemPeriod || key == Key.Oem6) && allItem.KeyComboCode == "Ctrl+Shift+>")
			{
				flag3 = true;
			}
			else if (flag && flag2 && (key == Key.OemComma || key == Key.Oem4) && allItem.KeyComboCode == "Ctrl+Shift+<")
			{
				flag3 = true;
			}
			else if (flag && key == Key.Home && allItem.KeyComboCode == "Ctrl+Home")
			{
				flag3 = true;
			}
			else if (flag && key == Key.End && allItem.KeyComboCode == "Ctrl+End")
			{
				flag3 = true;
			}
			allItem.IsHighlighted = flag3;
			if (flag3)
			{
				shortcutItem = allItem;
			}
		}
		if (shortcutItem != null)
		{
			StatusMessage = "Phím vừa bấm: " + shortcutItem.KeyComboText + " • " + shortcutItem.ActionText;
			IsStatusHighlighted = true;
		}
		return shortcutItem;
	}

	private void OnPropertyChanged([CallerMemberName] string propName = null)
	{
		this.PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propName));
	}
}
