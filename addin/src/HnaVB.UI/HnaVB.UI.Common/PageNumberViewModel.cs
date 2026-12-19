using HnaVB.Core.Enums;
using HnaVB.Core.Models;

namespace HnaVB.UI.Common;

public class PageNumberViewModel : ViewModelBase
{
	private bool _isFromStart = true;

	private bool _hideFirstPage = true;

	private int _customStartPage = 2;

	private int _customStartNumber = 1;

	private bool _continuousNumbering;

	private PageNumberPosition _position = PageNumberPosition.TopCenter;

	public bool IsFromStart
	{
		get
		{
			return _isFromStart;
		}
		set
		{
			if (SetProperty(ref _isFromStart, value, "IsFromStart"))
			{
				OnPropertyChanged("IsCustomStart");
				OnPropertyChanged("FromStart");
			}
		}
	}

	public bool IsCustomStart
	{
		get
		{
			return !_isFromStart;
		}
		set
		{
			if (SetProperty(ref _isFromStart, !value, "IsFromStart"))
			{
				OnPropertyChanged("IsCustomStart");
				OnPropertyChanged("FromStart");
			}
		}
	}

	public bool HideFirstPage
	{
		get
		{
			return _hideFirstPage;
		}
		set
		{
			SetProperty(ref _hideFirstPage, value, "HideFirstPage");
		}
	}

	public int CustomStartPage
	{
		get
		{
			return _customStartPage;
		}
		set
		{
			int value2 = ((value < 1) ? 1 : value);
			if (SetProperty(ref _customStartPage, value2, "CustomStartPage") && _continuousNumbering)
			{
				SetProperty(ref _customStartNumber, value2, "CustomStartNumber");
			}
		}
	}

	public int CustomStartNumber
	{
		get
		{
			return _customStartNumber;
		}
		set
		{
			int num = ((value < 1) ? 1 : value);
			if (SetProperty(ref _customStartNumber, num, "CustomStartNumber") && _continuousNumbering && num != _customStartPage)
			{
				SetProperty(ref _continuousNumbering, value: false, "ContinuousNumbering");
			}
		}
	}

	public bool ContinuousNumbering
	{
		get
		{
			return _continuousNumbering;
		}
		set
		{
			if (SetProperty(ref _continuousNumbering, value, "ContinuousNumbering") && value)
			{
				SetProperty(ref _customStartNumber, _customStartPage, "CustomStartNumber");
			}
		}
	}

	public PageNumberPosition Position
	{
		get
		{
			return _position;
		}
		set
		{
			if (SetProperty(ref _position, value, "Position"))
			{
				OnPropertyChanged("IsTopCenter");
				OnPropertyChanged("IsBottomCenter");
				OnPropertyChanged("IsBottomRight");
			}
		}
	}

	public bool IsTopCenter
	{
		get
		{
			return _position == PageNumberPosition.TopCenter;
		}
		set
		{
			if (value)
			{
				Position = PageNumberPosition.TopCenter;
			}
		}
	}

	public bool IsBottomCenter
	{
		get
		{
			return _position == PageNumberPosition.BottomCenter;
		}
		set
		{
			if (value)
			{
				Position = PageNumberPosition.BottomCenter;
			}
		}
	}

	public bool IsBottomRight
	{
		get
		{
			return _position == PageNumberPosition.BottomRight;
		}
		set
		{
			if (value)
			{
				Position = PageNumberPosition.BottomRight;
			}
		}
	}

	public bool FromStart
	{
		get
		{
			return IsFromStart;
		}
		set
		{
			IsFromStart = value;
		}
	}

	public int StartPage
	{
		get
		{
			return CustomStartPage;
		}
		set
		{
			CustomStartPage = value;
		}
	}

	public int StartNumber
	{
		get
		{
			return CustomStartNumber;
		}
		set
		{
			CustomStartNumber = value;
		}
	}

	public bool IsHeader
	{
		get
		{
			return IsTopCenter;
		}
		set
		{
			IsTopCenter = value;
		}
	}

	public PageNumberPreset ToPreset()
	{
		return new PageNumberPreset
		{
			SizePt = 14f,
			Position = Position,
			DistanceFromTopMm = 10f,
			HideFirstPage = HideFirstPage
		};
	}
}
