using System;
using System.Collections.ObjectModel;
using System.Windows;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;

namespace HnaVB.UI.Common;

public class PageMarginViewModel : ViewModelBase
{
	private int _selectedRegulationIndex;

	private float _topMarginMm = 20f;

	private float _bottomMarginMm = 20f;

	private float _leftMarginMm = 30f;

	private float _rightMarginMm = 20f;

	private float _gutterMm;

	private int _gutterPosition;

	private float _headerDistanceMm = 10f;

	private float _footerDistanceMm = 10f;

	private int _selectedPaperSizeIndex;

	private float _paperWidthMm = 210f;

	private float _paperHeightMm = 297f;

	private bool _isPortrait = true;

	private bool _mirrorMargins;

	private int _applyToScope;

	public ObservableCollection<string> Regulations { get; set; }

	public ObservableCollection<string> PaperSizes { get; set; }

	public ObservableCollection<string> GutterPositions { get; set; }

	public ObservableCollection<string> ApplyToScopes { get; set; }

	public int SelectedRegulationIndex
	{
		get
		{
			return _selectedRegulationIndex;
		}
		set
		{
			if (SetProperty(ref _selectedRegulationIndex, value, "SelectedRegulationIndex"))
			{
				OnRegulationChanged();
				UpdatePreview();
			}
		}
	}

	public float TopMarginMm
	{
		get
		{
			return _topMarginMm;
		}
		set
		{
			if (SetProperty(ref _topMarginMm, value, "TopMarginMm"))
			{
				UpdatePreview();
			}
		}
	}

	public float BottomMarginMm
	{
		get
		{
			return _bottomMarginMm;
		}
		set
		{
			if (SetProperty(ref _bottomMarginMm, value, "BottomMarginMm"))
			{
				UpdatePreview();
			}
		}
	}

	public float LeftMarginMm
	{
		get
		{
			return _leftMarginMm;
		}
		set
		{
			if (SetProperty(ref _leftMarginMm, value, "LeftMarginMm"))
			{
				UpdatePreview();
			}
		}
	}

	public float RightMarginMm
	{
		get
		{
			return _rightMarginMm;
		}
		set
		{
			if (SetProperty(ref _rightMarginMm, value, "RightMarginMm"))
			{
				UpdatePreview();
			}
		}
	}

	public float GutterMm
	{
		get
		{
			return _gutterMm;
		}
		set
		{
			if (SetProperty(ref _gutterMm, value, "GutterMm"))
			{
				UpdatePreview();
			}
		}
	}

	public int GutterPosition
	{
		get
		{
			return _gutterPosition;
		}
		set
		{
			if (SetProperty(ref _gutterPosition, value, "GutterPosition"))
			{
				UpdatePreview();
			}
		}
	}

	public float HeaderDistanceMm
	{
		get
		{
			return _headerDistanceMm;
		}
		set
		{
			SetProperty(ref _headerDistanceMm, value, "HeaderDistanceMm");
		}
	}

	public float FooterDistanceMm
	{
		get
		{
			return _footerDistanceMm;
		}
		set
		{
			SetProperty(ref _footerDistanceMm, value, "FooterDistanceMm");
		}
	}

	public int SelectedPaperSizeIndex
	{
		get
		{
			return _selectedPaperSizeIndex;
		}
		set
		{
			if (SetProperty(ref _selectedPaperSizeIndex, value, "SelectedPaperSizeIndex"))
			{
				OnPaperSizeChanged();
				OnPropertyChanged("IsCustomPaperSize");
				UpdatePreview();
			}
		}
	}

	public bool IsCustomPaperSize => _selectedPaperSizeIndex == 4;

	public float PaperWidthMm
	{
		get
		{
			return _paperWidthMm;
		}
		set
		{
			if (SetProperty(ref _paperWidthMm, value, "PaperWidthMm"))
			{
				UpdatePreview();
			}
		}
	}

	public float PaperHeightMm
	{
		get
		{
			return _paperHeightMm;
		}
		set
		{
			if (SetProperty(ref _paperHeightMm, value, "PaperHeightMm"))
			{
				UpdatePreview();
			}
		}
	}

	public bool IsPortrait
	{
		get
		{
			return _isPortrait;
		}
		set
		{
			if (SetProperty(ref _isPortrait, value, "IsPortrait"))
			{
				OnPropertyChanged("IsLandscape");
				UpdatePreview();
			}
		}
	}

	public bool IsLandscape
	{
		get
		{
			return !_isPortrait;
		}
		set
		{
			if (value)
			{
				IsPortrait = false;
			}
			else
			{
				IsPortrait = true;
			}
		}
	}

	public bool MirrorMargins
	{
		get
		{
			return _mirrorMargins;
		}
		set
		{
			if (SetProperty(ref _mirrorMargins, value, "MirrorMargins"))
			{
				UpdatePreview();
			}
		}
	}

	public int ApplyToScope
	{
		get
		{
			return _applyToScope;
		}
		set
		{
			if (SetProperty(ref _applyToScope, value, "ApplyToScope"))
			{
				OnPropertyChanged("IsWholeDocument");
				OnPropertyChanged("CurrentSectionOnly");
			}
		}
	}

	public bool IsWholeDocument
	{
		get
		{
			return _applyToScope == 0;
		}
		set
		{
			if (value)
			{
				ApplyToScope = 0;
			}
		}
	}

	public bool CurrentSectionOnly
	{
		get
		{
			return _applyToScope == 1;
		}
		set
		{
			if (value)
			{
				ApplyToScope = 1;
			}
		}
	}

	public RulePackType SelectedRulePack
	{
		get
		{
			if (_selectedRegulationIndex != 1)
			{
				return RulePackType.ND30_2020;
			}
			return RulePackType.HD05_VPTW;
		}
		set
		{
			if (value == RulePackType.HD05_VPTW)
			{
				SelectedRegulationIndex = 1;
			}
			else
			{
				SelectedRegulationIndex = 0;
			}
		}
	}

	public string SelectedPaperSizeName => _selectedPaperSizeIndex switch
	{
		1 => "A3", 
		2 => "Letter", 
		3 => "B5", 
		4 => "Custom", 
		_ => "A4", 
	};

	public float TopMargin
	{
		get
		{
			return TopMarginMm;
		}
		set
		{
			TopMarginMm = value;
		}
	}

	public float BottomMargin
	{
		get
		{
			return BottomMarginMm;
		}
		set
		{
			BottomMarginMm = value;
		}
	}

	public float LeftMargin
	{
		get
		{
			return LeftMarginMm;
		}
		set
		{
			LeftMarginMm = value;
		}
	}

	public float RightMargin
	{
		get
		{
			return RightMarginMm;
		}
		set
		{
			RightMarginMm = value;
		}
	}

	public float HeaderDistance
	{
		get
		{
			return HeaderDistanceMm;
		}
		set
		{
			HeaderDistanceMm = value;
		}
	}

	public float FooterDistance
	{
		get
		{
			return FooterDistanceMm;
		}
		set
		{
			FooterDistanceMm = value;
		}
	}

	public double PreviewPageWidth => IsPortrait ? 130 : 176;

	public double PreviewPageHeight => IsPortrait ? 176 : 130;

	public Thickness PreviewMarginThickness
	{
		get
		{
			double num = (IsPortrait ? 210.0 : 297.0);
			double num2 = (IsPortrait ? 297.0 : 210.0);
			double num3 = PreviewPageWidth / num;
			double num4 = PreviewPageHeight / num2;
			double val = (double)(LeftMarginMm + ((_gutterPosition == 0) ? GutterMm : 0f)) * num3;
			double val2 = (double)(TopMarginMm + ((_gutterPosition == 1) ? GutterMm : 0f)) * num4;
			double val3 = (double)RightMarginMm * num3;
			double val4 = (double)BottomMarginMm * num4;
			val = Math.Max(4.0, Math.Min(val, PreviewPageWidth * 0.45));
			val3 = Math.Max(4.0, Math.Min(val3, PreviewPageWidth * 0.45));
			val2 = Math.Max(4.0, Math.Min(val2, PreviewPageHeight * 0.45));
			val4 = Math.Max(4.0, Math.Min(val4, PreviewPageHeight * 0.45));
			return new Thickness(val, val2, val3, val4);
		}
	}

	public Thickness PreviewGutterThickness
	{
		get
		{
			if (GutterMm <= 0.1f)
			{
				return new Thickness(0.0);
			}
			double num = (IsPortrait ? PreviewPageWidth : PreviewPageHeight) / (IsPortrait ? 210.0 : 297.0);
			double num2 = Math.Max(2.0, Math.Min((double)GutterMm * num, 16.0));
			if (_gutterPosition != 1)
			{
				return new Thickness(num2, 0.0, 0.0, 0.0);
			}
			return new Thickness(0.0, num2, 0.0, 0.0);
		}
	}

	public string PreviewSummaryText
	{
		get
		{
			string text = (IsPortrait ? "Đứng" : "Ngang");
			string selectedPaperSizeName = SelectedPaperSizeName;
			string text2 = ((GutterMm > 0f) ? $" • Gáy {GutterMm}mm" : "");
			string text3 = (MirrorMargins ? " • In 2 mặt (Mirror)" : "");
			return $"{selectedPaperSizeName} {text} • {TopMarginMm}-{BottomMarginMm}-{LeftMarginMm}-{RightMarginMm} mm{text2}{text3}";
		}
	}

	public PageMarginViewModel()
	{
		Regulations = new ObservableCollection<string> { "1. Nghị định 30/2020/NĐ-CP (Hành chính Nhà nước)", "2. Hướng dẫn 05-HD/VPTW (Văn bản Đảng)" };
		PaperSizes = new ObservableCollection<string> { "A4 (210 × 297 mm) - Tiêu chuẩn", "A3 (297 × 420 mm) - Bảng vẽ/phụ lục", "Letter (215.9 × 279.4 mm)", "B5 (176 × 250 mm) - Sách nhỏ", "Tùy chỉnh (Chiều rộng × Chiều cao)" };
		GutterPositions = new ObservableCollection<string> { "Lề trái (Left) - Đóng gáy dọc", "Lề trên (Top) - Đóng gáy ngang" };
		ApplyToScopes = new ObservableCollection<string> { "Toàn bộ văn bản (Whole Document)", "Phân vùng hiện tại (This Section)", "Từ điểm này trở đi (This Point Forward)" };
		SelectedRegulationIndex = 0;
		SelectedPaperSizeIndex = 0;
		ApplyToScope = 0;
		GutterPosition = 0;
		UpdatePreview();
	}

	private void OnPaperSizeChanged()
	{
		switch (_selectedPaperSizeIndex)
		{
		case 1:
			PaperWidthMm = 297f;
			PaperHeightMm = 420f;
			break;
		case 2:
			PaperWidthMm = 215.9f;
			PaperHeightMm = 279.4f;
			break;
		case 3:
			PaperWidthMm = 176f;
			PaperHeightMm = 250f;
			break;
		default:
			PaperWidthMm = 210f;
			PaperHeightMm = 297f;
			break;
		case 4:
			break;
		}
	}

	private void OnRegulationChanged()
	{
		TopMarginMm = 20f;
		BottomMarginMm = 20f;
		LeftMarginMm = 30f;
		GutterMm = 0f;
		HeaderDistanceMm = 10f;
		FooterDistanceMm = 10f;
		if (_selectedRegulationIndex == 1)
		{
			RightMarginMm = 15f;
		}
		else
		{
			RightMarginMm = 20f;
		}
	}

	public void ResetToStandard()
	{
		OnRegulationChanged();
		SelectedPaperSizeIndex = 0;
		IsPortrait = true;
		MirrorMargins = false;
		ApplyToScope = 0;
		GutterPosition = 0;
		UpdatePreview();
	}

	public void ApplyPresetND30Min()
	{
		TopMarginMm = 20f;
		BottomMarginMm = 20f;
		LeftMarginMm = 30f;
		RightMarginMm = 15f;
		GutterMm = 0f;
		HeaderDistanceMm = 10f;
		FooterDistanceMm = 10f;
		SelectedPaperSizeIndex = 0;
		UpdatePreview();
	}

	public void ApplyPresetND30Standard()
	{
		TopMarginMm = 20f;
		BottomMarginMm = 20f;
		LeftMarginMm = 30f;
		RightMarginMm = 20f;
		GutterMm = 0f;
		HeaderDistanceMm = 10f;
		FooterDistanceMm = 10f;
		SelectedPaperSizeIndex = 0;
		UpdatePreview();
	}

	public void ApplyPresetND30Wide()
	{
		TopMarginMm = 25f;
		BottomMarginMm = 25f;
		LeftMarginMm = 35f;
		RightMarginMm = 20f;
		GutterMm = 0f;
		HeaderDistanceMm = 10f;
		FooterDistanceMm = 10f;
		SelectedPaperSizeIndex = 0;
		UpdatePreview();
	}

	public void ApplyPresetHD05()
	{
		TopMarginMm = 20f;
		BottomMarginMm = 20f;
		LeftMarginMm = 30f;
		RightMarginMm = 15f;
		GutterMm = 0f;
		HeaderDistanceMm = 10f;
		FooterDistanceMm = 10f;
		SelectedPaperSizeIndex = 0;
		SelectedRegulationIndex = 1;
		UpdatePreview();
	}

	public void UpdatePreview()
	{
		OnPropertyChanged("PreviewPageWidth");
		OnPropertyChanged("PreviewPageHeight");
		OnPropertyChanged("PreviewMarginThickness");
		OnPropertyChanged("PreviewGutterThickness");
		OnPropertyChanged("PreviewSummaryText");
	}

	public LayoutPreset ToLayoutPreset()
	{
		return new LayoutPreset
		{
			PaperSizeName = SelectedPaperSizeName,
			WidthMm = PaperWidthMm,
			HeightMm = PaperHeightMm,
			Orientation = (IsPortrait ? PaperOrientation.Portrait : PaperOrientation.Landscape),
			MarginTopMm = TopMarginMm,
			MarginBottomMm = BottomMarginMm,
			MarginLeftMm = LeftMarginMm,
			MarginRightMm = RightMarginMm,
			GutterMm = GutterMm,
			GutterPosition = GutterPosition,
			HeaderDistanceMm = HeaderDistanceMm,
			FooterDistanceMm = FooterDistanceMm,
			MirrorMargins = MirrorMargins
		};
	}
}
