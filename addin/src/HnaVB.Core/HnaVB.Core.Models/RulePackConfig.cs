using System;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using HnaVB.Core.Enums;

namespace HnaVB.Core.Models
{
	public class RulePackConfig : INotifyPropertyChanged
	{
		private string _id;

		private string _name;

		private string _description;

		private bool _isBuiltIn;

		private RulePackType _baseType = RulePackType.ND30_2020;

		private string _paperSize = "A4";

		private bool _isPortrait = true;

		private float _marginTopMm = 20f;

		private float _marginBottomMm = 20f;

		private float _marginLeftMm = 30f;

		private float _marginRightMm = 15f;

		private float _marginGutterMm;

		private int _gutterPosition;

		private bool _mirrorMargins;

		private string _rightHeaderTitle = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";

		private float _sizeQuocHieu = 13f;

		private bool _boldQuocHieu = true;

		private bool _italicQuocHieu;

		private bool _hasTieuNgu = true;

		private string _tieuNguText = "Độc lập - Tự do - Hạnh phúc";

		private float _sizeTieuNgu = 13f;

		private bool _boldTieuNgu = true;

		private bool _italicTieuNgu;

		private string _rightHeaderLineStyle = "FullWidth";

		private float _sizeCoQuanCapTren = 13f;

		private bool _boldCoQuanCapTren;

		private bool _italicCoQuanCapTren;

		private bool _uppercaseCoQuanCapTren = true;

		private float _sizeCoQuan = 13f;

		private bool _boldCoQuan = true;

		private bool _italicCoQuan;

		private bool _uppercaseCoQuan = true;

		private string _agencySeparatorStyle = "SolidLine";

		private float _sizeSoKyHieu = 14f;

		private bool _boldSoKyHieu;

		private bool _italicSoKyHieu;

		private float _sizeDiaDanh = 14f;

		private bool _boldDiaDanh;

		private bool _italicDiaDanh = true;

		private float _sizeTenLoai = 14f;

		private bool _boldTenLoai = true;

		private bool _italicTenLoai;

		private float _sizeTrichYeu = 14f;

		private bool _boldTrichYeu = true;

		private bool _italicTrichYeu;

		private float _sizeTrichYeuCongVan = 12f;

		private bool _boldTrichYeuCongVan;

		private bool _italicTrichYeuCongVan;

		private string _subjectSeparatorStyle = "SolidLine";

		private bool _underlineSubject = true;

		private string _fontName = "Times New Roman";

		private float _fontSize = 14f;

		private float _sizeFootnote = 10f;

		private bool _boldThanBai;

		private bool _italicThanBai;

		private string _lineSpacing = "1.15 lines";

		private float _spacingBeforePt;

		private float _spacingAfterPt = 6f;

		private float _firstLineIndentCm = 1f;

		private string _recipientHeaderText = "Nơi nhận:";

		private float _sizeTieuDeNoiNhan = 12f;

		private bool _boldTieuDeNoiNhan = true;

		private bool _italicTieuDeNoiNhan = true;

		private bool _underlineTieuDeNoiNhan;

		private float _sizeNoiNhan = 11f;

		private bool _boldNoiNhan;

		private bool _italicNoiNhan;

		private string _recipientBulletChar = "-";

		private string _recipientItemPunctuation = ";";

		private float _sizeQuyenHanKy = 14f;

		private bool _boldQuyenHanKy = true;

		private bool _italicQuyenHanKy;

		private bool _boldChucVuKy = true;

		private bool _italicChucVuKy;

		private float _sizeChuKy = 14f;

		private bool _boldChuKy = true;

		private bool _italicChuKy;

		private int _signatureBlankLines = 4;

		private string _pageNumberPosition = "Header";

		private string _pageNumberAlign = "Center";

		private bool _hideFirstPageNumber = true;

		private bool _tableCenter = true;

		private bool _repeatTableHeader = true;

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

		public string Name
		{
			get
			{
				return _name;
			}
			set
			{
				if (_name != value)
				{
					_name = value;
					OnPropertyChanged("Name");
				}
			}
		}

		public string Description
		{
			get
			{
				return _description;
			}
			set
			{
				if (_description != value)
				{
					_description = value;
					OnPropertyChanged("Description");
				}
			}
		}

		public bool IsBuiltIn
		{
			get
			{
				return _isBuiltIn;
			}
			set
			{
				if (_isBuiltIn != value)
				{
					_isBuiltIn = value;
					OnPropertyChanged("IsBuiltIn");
				}
			}
		}

		public RulePackType BaseType
		{
			get
			{
				return _baseType;
			}
			set
			{
				if (_baseType != value)
				{
					_baseType = value;
					OnPropertyChanged("BaseType");
				}
			}
		}

		public string PaperSize
		{
			get
			{
				return _paperSize;
			}
			set
			{
				if (_paperSize != value)
				{
					_paperSize = value;
					OnPropertyChanged("PaperSize");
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
				if (_isPortrait != value)
				{
					_isPortrait = value;
					OnPropertyChanged("IsPortrait");
					OnPropertyChanged("IsLandscape");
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
				if (_isPortrait == value)
				{
					_isPortrait = !value;
					OnPropertyChanged("IsLandscape");
					OnPropertyChanged("IsPortrait");
				}
			}
		}

		public float MarginTopMm
		{
			get
			{
				return _marginTopMm;
			}
			set
			{
				if (_marginTopMm != value)
				{
					_marginTopMm = value;
					OnPropertyChanged("MarginTopMm");
				}
			}
		}

		public float MarginBottomMm
		{
			get
			{
				return _marginBottomMm;
			}
			set
			{
				if (_marginBottomMm != value)
				{
					_marginBottomMm = value;
					OnPropertyChanged("MarginBottomMm");
				}
			}
		}

		public float MarginLeftMm
		{
			get
			{
				return _marginLeftMm;
			}
			set
			{
				if (_marginLeftMm != value)
				{
					_marginLeftMm = value;
					OnPropertyChanged("MarginLeftMm");
				}
			}
		}

		public float MarginRightMm
		{
			get
			{
				return _marginRightMm;
			}
			set
			{
				if (_marginRightMm != value)
				{
					_marginRightMm = value;
					OnPropertyChanged("MarginRightMm");
				}
			}
		}

		public float MarginGutterMm
		{
			get
			{
				return _marginGutterMm;
			}
			set
			{
				if (_marginGutterMm != value)
				{
					_marginGutterMm = value;
					OnPropertyChanged("MarginGutterMm");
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
				if (_gutterPosition != value)
				{
					_gutterPosition = value;
					OnPropertyChanged("GutterPosition");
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
				if (_mirrorMargins != value)
				{
					_mirrorMargins = value;
					OnPropertyChanged("MirrorMargins");
				}
			}
		}

		public string RightHeaderTitle
		{
			get
			{
				return _rightHeaderTitle;
			}
			set
			{
				if (_rightHeaderTitle != value)
				{
					_rightHeaderTitle = value;
					OnPropertyChanged("RightHeaderTitle");
				}
			}
		}

		public float SizeQuocHieu
		{
			get
			{
				return _sizeQuocHieu;
			}
			set
			{
				if (_sizeQuocHieu != value)
				{
					_sizeQuocHieu = value;
					OnPropertyChanged("SizeQuocHieu");
				}
			}
		}

		public bool BoldQuocHieu
		{
			get
			{
				return _boldQuocHieu;
			}
			set
			{
				if (_boldQuocHieu != value)
				{
					_boldQuocHieu = value;
					OnPropertyChanged("BoldQuocHieu");
				}
			}
		}

		public bool ItalicQuocHieu
		{
			get
			{
				return _italicQuocHieu;
			}
			set
			{
				if (_italicQuocHieu != value)
				{
					_italicQuocHieu = value;
					OnPropertyChanged("ItalicQuocHieu");
				}
			}
		}

		public bool HasTieuNgu
		{
			get
			{
				return _hasTieuNgu;
			}
			set
			{
				if (_hasTieuNgu != value)
				{
					_hasTieuNgu = value;
					OnPropertyChanged("HasTieuNgu");
				}
			}
		}

		public string TieuNguText
		{
			get
			{
				return _tieuNguText;
			}
			set
			{
				if (_tieuNguText != value)
				{
					_tieuNguText = value;
					OnPropertyChanged("TieuNguText");
				}
			}
		}

		public float SizeTieuNgu
		{
			get
			{
				return _sizeTieuNgu;
			}
			set
			{
				if (_sizeTieuNgu != value)
				{
					_sizeTieuNgu = value;
					OnPropertyChanged("SizeTieuNgu");
				}
			}
		}

		public bool BoldTieuNgu
		{
			get
			{
				return _boldTieuNgu;
			}
			set
			{
				if (_boldTieuNgu != value)
				{
					_boldTieuNgu = value;
					OnPropertyChanged("BoldTieuNgu");
				}
			}
		}

		public bool ItalicTieuNgu
		{
			get
			{
				return _italicTieuNgu;
			}
			set
			{
				if (_italicTieuNgu != value)
				{
					_italicTieuNgu = value;
					OnPropertyChanged("ItalicTieuNgu");
				}
			}
		}

		public string RightHeaderLineStyle
		{
			get
			{
				return _rightHeaderLineStyle;
			}
			set
			{
				if (_rightHeaderLineStyle != value)
				{
					_rightHeaderLineStyle = value;
					OnPropertyChanged("RightHeaderLineStyle");
				}
			}
		}

		public float SizeCoQuanCapTren
		{
			get
			{
				return _sizeCoQuanCapTren;
			}
			set
			{
				if (_sizeCoQuanCapTren != value)
				{
					_sizeCoQuanCapTren = value;
					OnPropertyChanged("SizeCoQuanCapTren");
				}
			}
		}

		public bool BoldCoQuanCapTren
		{
			get
			{
				return _boldCoQuanCapTren;
			}
			set
			{
				if (_boldCoQuanCapTren != value)
				{
					_boldCoQuanCapTren = value;
					OnPropertyChanged("BoldCoQuanCapTren");
				}
			}
		}

		public bool ItalicCoQuanCapTren
		{
			get
			{
				return _italicCoQuanCapTren;
			}
			set
			{
				if (_italicCoQuanCapTren != value)
				{
					_italicCoQuanCapTren = value;
					OnPropertyChanged("ItalicCoQuanCapTren");
				}
			}
		}

		public bool UppercaseCoQuanCapTren
		{
			get
			{
				return _uppercaseCoQuanCapTren;
			}
			set
			{
				if (_uppercaseCoQuanCapTren != value)
				{
					_uppercaseCoQuanCapTren = value;
					OnPropertyChanged("UppercaseCoQuanCapTren");
				}
			}
		}

		public float SizeCoQuan
		{
			get
			{
				return _sizeCoQuan;
			}
			set
			{
				if (_sizeCoQuan != value)
				{
					_sizeCoQuan = value;
					OnPropertyChanged("SizeCoQuan");
				}
			}
		}

		public bool BoldCoQuan
		{
			get
			{
				return _boldCoQuan;
			}
			set
			{
				if (_boldCoQuan != value)
				{
					_boldCoQuan = value;
					OnPropertyChanged("BoldCoQuan");
				}
			}
		}

		public bool ItalicCoQuan
		{
			get
			{
				return _italicCoQuan;
			}
			set
			{
				if (_italicCoQuan != value)
				{
					_italicCoQuan = value;
					OnPropertyChanged("ItalicCoQuan");
				}
			}
		}

		public bool UppercaseCoQuan
		{
			get
			{
				return _uppercaseCoQuan;
			}
			set
			{
				if (_uppercaseCoQuan != value)
				{
					_uppercaseCoQuan = value;
					OnPropertyChanged("UppercaseCoQuan");
				}
			}
		}

		public string AgencySeparatorStyle
		{
			get
			{
				return _agencySeparatorStyle;
			}
			set
			{
				if (_agencySeparatorStyle != value)
				{
					_agencySeparatorStyle = value;
					OnPropertyChanged("AgencySeparatorStyle");
				}
			}
		}

		public float SizeSoKyHieu
		{
			get
			{
				return _sizeSoKyHieu;
			}
			set
			{
				if (_sizeSoKyHieu != value)
				{
					_sizeSoKyHieu = value;
					OnPropertyChanged("SizeSoKyHieu");
				}
			}
		}

		public bool BoldSoKyHieu
		{
			get
			{
				return _boldSoKyHieu;
			}
			set
			{
				if (_boldSoKyHieu != value)
				{
					_boldSoKyHieu = value;
					OnPropertyChanged("BoldSoKyHieu");
				}
			}
		}

		public bool ItalicSoKyHieu
		{
			get
			{
				return _italicSoKyHieu;
			}
			set
			{
				if (_italicSoKyHieu != value)
				{
					_italicSoKyHieu = value;
					OnPropertyChanged("ItalicSoKyHieu");
				}
			}
		}

		public float SizeDiaDanh
		{
			get
			{
				return _sizeDiaDanh;
			}
			set
			{
				if (_sizeDiaDanh != value)
				{
					_sizeDiaDanh = value;
					OnPropertyChanged("SizeDiaDanh");
				}
			}
		}

		public bool BoldDiaDanh
		{
			get
			{
				return _boldDiaDanh;
			}
			set
			{
				if (_boldDiaDanh != value)
				{
					_boldDiaDanh = value;
					OnPropertyChanged("BoldDiaDanh");
				}
			}
		}

		public bool ItalicDiaDanh
		{
			get
			{
				return _italicDiaDanh;
			}
			set
			{
				if (_italicDiaDanh != value)
				{
					_italicDiaDanh = value;
					OnPropertyChanged("ItalicDiaDanh");
				}
			}
		}

		public float SizeTenLoai
		{
			get
			{
				return _sizeTenLoai;
			}
			set
			{
				if (_sizeTenLoai != value)
				{
					_sizeTenLoai = value;
					OnPropertyChanged("SizeTenLoai");
				}
			}
		}

		public bool BoldTenLoai
		{
			get
			{
				return _boldTenLoai;
			}
			set
			{
				if (_boldTenLoai != value)
				{
					_boldTenLoai = value;
					OnPropertyChanged("BoldTenLoai");
				}
			}
		}

		public bool ItalicTenLoai
		{
			get
			{
				return _italicTenLoai;
			}
			set
			{
				if (_italicTenLoai != value)
				{
					_italicTenLoai = value;
					OnPropertyChanged("ItalicTenLoai");
				}
			}
		}

		public float SizeTrichYeu
		{
			get
			{
				return _sizeTrichYeu;
			}
			set
			{
				if (_sizeTrichYeu != value)
				{
					_sizeTrichYeu = value;
					OnPropertyChanged("SizeTrichYeu");
				}
			}
		}

		public bool BoldTrichYeu
		{
			get
			{
				return _boldTrichYeu;
			}
			set
			{
				if (_boldTrichYeu != value)
				{
					_boldTrichYeu = value;
					OnPropertyChanged("BoldTrichYeu");
				}
			}
		}

		public bool ItalicTrichYeu
		{
			get
			{
				return _italicTrichYeu;
			}
			set
			{
				if (_italicTrichYeu != value)
				{
					_italicTrichYeu = value;
					OnPropertyChanged("ItalicTrichYeu");
				}
			}
		}

		public float SizeTrichYeuCongVan
		{
			get
			{
				return _sizeTrichYeuCongVan;
			}
			set
			{
				if (_sizeTrichYeuCongVan != value)
				{
					_sizeTrichYeuCongVan = value;
					OnPropertyChanged("SizeTrichYeuCongVan");
				}
			}
		}

		public bool BoldTrichYeuCongVan
		{
			get
			{
				return _boldTrichYeuCongVan;
			}
			set
			{
				if (_boldTrichYeuCongVan != value)
				{
					_boldTrichYeuCongVan = value;
					OnPropertyChanged("BoldTrichYeuCongVan");
				}
			}
		}

		public bool ItalicTrichYeuCongVan
		{
			get
			{
				return _italicTrichYeuCongVan;
			}
			set
			{
				if (_italicTrichYeuCongVan != value)
				{
					_italicTrichYeuCongVan = value;
					OnPropertyChanged("ItalicTrichYeuCongVan");
				}
			}
		}

		public string SubjectSeparatorStyle
		{
			get
			{
				return _subjectSeparatorStyle;
			}
			set
			{
				if (_subjectSeparatorStyle != value)
				{
					_subjectSeparatorStyle = value;
					_underlineSubject = !string.Equals(value, "None", StringComparison.OrdinalIgnoreCase);
					OnPropertyChanged("SubjectSeparatorStyle");
					OnPropertyChanged("UnderlineSubject");
				}
			}
		}

		public bool UnderlineSubject
		{
			get
			{
				return _underlineSubject;
			}
			set
			{
				if (_underlineSubject != value)
				{
					_underlineSubject = value;
					if (!value)
					{
						_subjectSeparatorStyle = "None";
					}
					else if (string.Equals(_subjectSeparatorStyle, "None", StringComparison.OrdinalIgnoreCase))
					{
						_subjectSeparatorStyle = ((_baseType == RulePackType.HD05_VPTW) ? "FiveDashes" : "SolidLine");
					}
					OnPropertyChanged("UnderlineSubject");
					OnPropertyChanged("SubjectSeparatorStyle");
				}
			}
		}

		public string FontName
		{
			get
			{
				return _fontName;
			}
			set
			{
				if (_fontName != value)
				{
					_fontName = value;
					OnPropertyChanged("FontName");
				}
			}
		}

		public float FontSize
		{
			get
			{
				return _fontSize;
			}
			set
			{
				if (_fontSize != value)
				{
					_fontSize = value;
					OnPropertyChanged("FontSize");
				}
			}
		}

		public float SizeFootnote
		{
			get
			{
				return _sizeFootnote;
			}
			set
			{
				if (_sizeFootnote != value)
				{
					_sizeFootnote = value;
					OnPropertyChanged("SizeFootnote");
				}
			}
		}

		public bool BoldThanBai
		{
			get
			{
				return _boldThanBai;
			}
			set
			{
				if (_boldThanBai != value)
				{
					_boldThanBai = value;
					OnPropertyChanged("BoldThanBai");
				}
			}
		}

		public bool ItalicThanBai
		{
			get
			{
				return _italicThanBai;
			}
			set
			{
				if (_italicThanBai != value)
				{
					_italicThanBai = value;
					OnPropertyChanged("ItalicThanBai");
				}
			}
		}

		public string LineSpacing
		{
			get
			{
				return _lineSpacing;
			}
			set
			{
				if (_lineSpacing != value)
				{
					_lineSpacing = value;
					OnPropertyChanged("LineSpacing");
				}
			}
		}

		public float SpacingBeforePt
		{
			get
			{
				return _spacingBeforePt;
			}
			set
			{
				if (_spacingBeforePt != value)
				{
					_spacingBeforePt = value;
					OnPropertyChanged("SpacingBeforePt");
				}
			}
		}

		public float SpacingAfterPt
		{
			get
			{
				return _spacingAfterPt;
			}
			set
			{
				if (_spacingAfterPt != value)
				{
					_spacingAfterPt = value;
					OnPropertyChanged("SpacingAfterPt");
				}
			}
		}

		public float FirstLineIndentCm
		{
			get
			{
				return _firstLineIndentCm;
			}
			set
			{
				if (_firstLineIndentCm != value)
				{
					_firstLineIndentCm = value;
					OnPropertyChanged("FirstLineIndentCm");
				}
			}
		}

		public string RecipientHeaderText
		{
			get
			{
				return _recipientHeaderText;
			}
			set
			{
				if (_recipientHeaderText != value)
				{
					_recipientHeaderText = value;
					OnPropertyChanged("RecipientHeaderText");
				}
			}
		}

		public float SizeTieuDeNoiNhan
		{
			get
			{
				return _sizeTieuDeNoiNhan;
			}
			set
			{
				if (_sizeTieuDeNoiNhan != value)
				{
					_sizeTieuDeNoiNhan = value;
					OnPropertyChanged("SizeTieuDeNoiNhan");
				}
			}
		}

		public bool BoldTieuDeNoiNhan
		{
			get
			{
				return _boldTieuDeNoiNhan;
			}
			set
			{
				if (_boldTieuDeNoiNhan != value)
				{
					_boldTieuDeNoiNhan = value;
					OnPropertyChanged("BoldTieuDeNoiNhan");
				}
			}
		}

		public bool ItalicTieuDeNoiNhan
		{
			get
			{
				return _italicTieuDeNoiNhan;
			}
			set
			{
				if (_italicTieuDeNoiNhan != value)
				{
					_italicTieuDeNoiNhan = value;
					OnPropertyChanged("ItalicTieuDeNoiNhan");
				}
			}
		}

		public bool UnderlineTieuDeNoiNhan
		{
			get
			{
				return _underlineTieuDeNoiNhan;
			}
			set
			{
				if (_underlineTieuDeNoiNhan != value)
				{
					_underlineTieuDeNoiNhan = value;
					OnPropertyChanged("UnderlineTieuDeNoiNhan");
				}
			}
		}

		public float SizeNoiNhan
		{
			get
			{
				return _sizeNoiNhan;
			}
			set
			{
				if (_sizeNoiNhan != value)
				{
					_sizeNoiNhan = value;
					OnPropertyChanged("SizeNoiNhan");
				}
			}
		}

		public bool BoldNoiNhan
		{
			get
			{
				return _boldNoiNhan;
			}
			set
			{
				if (_boldNoiNhan != value)
				{
					_boldNoiNhan = value;
					OnPropertyChanged("BoldNoiNhan");
				}
			}
		}

		public bool ItalicNoiNhan
		{
			get
			{
				return _italicNoiNhan;
			}
			set
			{
				if (_italicNoiNhan != value)
				{
					_italicNoiNhan = value;
					OnPropertyChanged("ItalicNoiNhan");
				}
			}
		}

		public string RecipientBulletChar
		{
			get
			{
				return _recipientBulletChar;
			}
			set
			{
				if (_recipientBulletChar != value)
				{
					_recipientBulletChar = value;
					OnPropertyChanged("RecipientBulletChar");
				}
			}
		}

		public string RecipientItemPunctuation
		{
			get
			{
				return _recipientItemPunctuation;
			}
			set
			{
				if (_recipientItemPunctuation != value)
				{
					_recipientItemPunctuation = value;
					OnPropertyChanged("RecipientItemPunctuation");
				}
			}
		}

		public float SizeQuyenHanKy
		{
			get
			{
				return _sizeQuyenHanKy;
			}
			set
			{
				if (_sizeQuyenHanKy != value)
				{
					_sizeQuyenHanKy = value;
					OnPropertyChanged("SizeQuyenHanKy");
				}
			}
		}

		public bool BoldQuyenHanKy
		{
			get
			{
				return _boldQuyenHanKy;
			}
			set
			{
				if (_boldQuyenHanKy != value)
				{
					_boldQuyenHanKy = value;
					OnPropertyChanged("BoldQuyenHanKy");
				}
			}
		}

		public bool ItalicQuyenHanKy
		{
			get
			{
				return _italicQuyenHanKy;
			}
			set
			{
				if (_italicQuyenHanKy != value)
				{
					_italicQuyenHanKy = value;
					OnPropertyChanged("ItalicQuyenHanKy");
				}
			}
		}

		public bool BoldChucVuKy
		{
			get
			{
				return _boldChucVuKy;
			}
			set
			{
				if (_boldChucVuKy != value)
				{
					_boldChucVuKy = value;
					OnPropertyChanged("BoldChucVuKy");
				}
			}
		}

		public bool ItalicChucVuKy
		{
			get
			{
				return _italicChucVuKy;
			}
			set
			{
				if (_italicChucVuKy != value)
				{
					_italicChucVuKy = value;
					OnPropertyChanged("ItalicChucVuKy");
				}
			}
		}

		public float SizeChuKy
		{
			get
			{
				return _sizeChuKy;
			}
			set
			{
				if (_sizeChuKy != value)
				{
					_sizeChuKy = value;
					OnPropertyChanged("SizeChuKy");
				}
			}
		}

		public bool BoldChuKy
		{
			get
			{
				return _boldChuKy;
			}
			set
			{
				if (_boldChuKy != value)
				{
					_boldChuKy = value;
					OnPropertyChanged("BoldChuKy");
				}
			}
		}

		public bool ItalicChuKy
		{
			get
			{
				return _italicChuKy;
			}
			set
			{
				if (_italicChuKy != value)
				{
					_italicChuKy = value;
					OnPropertyChanged("ItalicChuKy");
				}
			}
		}

		public int SignatureBlankLines
		{
			get
			{
				return _signatureBlankLines;
			}
			set
			{
				if (_signatureBlankLines != value)
				{
					_signatureBlankLines = Math.Max(1, Math.Min(10, value));
					OnPropertyChanged("SignatureBlankLines");
				}
			}
		}

		public string PageNumberPosition
		{
			get
			{
				return _pageNumberPosition;
			}
			set
			{
				if (_pageNumberPosition != value)
				{
					_pageNumberPosition = value;
					OnPropertyChanged("PageNumberPosition");
				}
			}
		}

		public string PageNumberAlign
		{
			get
			{
				return _pageNumberAlign;
			}
			set
			{
				if (_pageNumberAlign != value)
				{
					_pageNumberAlign = value;
					OnPropertyChanged("PageNumberAlign");
				}
			}
		}

		public bool HideFirstPageNumber
		{
			get
			{
				return _hideFirstPageNumber;
			}
			set
			{
				if (_hideFirstPageNumber != value)
				{
					_hideFirstPageNumber = value;
					OnPropertyChanged("HideFirstPageNumber");
				}
			}
		}

		public bool TableCenter
		{
			get
			{
				return _tableCenter;
			}
			set
			{
				if (_tableCenter != value)
				{
					_tableCenter = value;
					OnPropertyChanged("TableCenter");
				}
			}
		}

		public bool RepeatTableHeader
		{
			get
			{
				return _repeatTableHeader;
			}
			set
			{
				if (_repeatTableHeader != value)
				{
					_repeatTableHeader = value;
					OnPropertyChanged("RepeatTableHeader");
				}
			}
		}

		public event PropertyChangedEventHandler PropertyChanged;

		protected void OnPropertyChanged([CallerMemberName] string propertyName = null)
		{
			this.PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
		}

		/// <summary>Căn cứ ban hành in nghiêng.</summary>
		public bool ItalicCanCu { get; set; } = true;

		/// <summary>Độ rộng cột «Nơi nhận» của khối chữ ký (mm); 0: chưa có trong cấu hình cũ.</summary>
		public float RecipientColumnMm { get; set; }

		/// <summary>Mã quy chuẩn gốc trong cấu hình chung («agribank», «nd30»…); BaseType là loại hình tương ứng của engine.</summary>
		public string KindBase { get; set; }

		/// <summary>Tên cơ quan cấp trên viết thành các dòng, ngăn bằng dấu | (trống: giữ như trong văn bản).</summary>
		public string ParentAgencyLines { get; set; } = "";

		/// <summary>Các cụm từ để tự nhận biết quy chuẩn khi OCR, cách nhau bằng dấu phẩy.</summary>
		public string DetectKeywords { get; set; } = "";

		/// <summary>Nạp giá trị chuẩn của loại hình type (kieu_co_san.json); giữ mã, tên, mô tả, từ khóa.</summary>
		public void ApplyDefaultsForBaseType(RulePackType type)
		{
			RulePackConfig std = HnaVB.Core.Serialization.KieuBridge.Standard(type);
			foreach (System.Reflection.PropertyInfo p in typeof(RulePackConfig).GetProperties())
			{
				if (p.CanWrite && p.Name != "Id" && p.Name != "Name" && p.Name != "Description" && p.Name != "IsBuiltIn" && p.Name != "DetectKeywords")
				{
					p.SetValue(this, p.GetValue(std));
				}
			}
		}

		/// <summary>Giá trị chuẩn của bản add-in đầu tiên: chỉ để biết người dùng đã chỉnh gì khi chuyển sang cấu hình chung.</summary>
		internal void ApplyFirstReleaseDefaults(RulePackType type)
		{
			BaseType = type;
			PaperSize = "A4";
			IsPortrait = true;
			MarginTopMm = 20f;
			MarginBottomMm = 20f;
			MarginLeftMm = 30f;
			MarginRightMm = 15f;
			MarginGutterMm = 0f;
			GutterPosition = 0;
			MirrorMargins = false;
			FontName = "Times New Roman";
			FontSize = 14f;
			SizeFootnote = 10f;
			BoldThanBai = false;
			ItalicThanBai = false;
			LineSpacing = "1.15 lines";
			SpacingBeforePt = 0f;
			SpacingAfterPt = 6f;
			FirstLineIndentCm = 1f;
			PageNumberPosition = "Header";
			PageNumberAlign = "Center";
			HideFirstPageNumber = true;
			TableCenter = true;
			RepeatTableHeader = true;
			SignatureBlankLines = 4;
			switch (type)
			{
			case RulePackType.HD05_VPTW:
				RightHeaderTitle = "ĐẢNG CỘNG SẢN VIỆT NAM";
				SizeQuocHieu = 15f;
				BoldQuocHieu = true;
				ItalicQuocHieu = false;
				HasTieuNgu = false;
				TieuNguText = "";
				SizeTieuNgu = 14f;
				BoldTieuNgu = true;
				ItalicTieuNgu = false;
				RightHeaderLineStyle = "FullWidth";
				SizeCoQuanCapTren = 14f;
				BoldCoQuanCapTren = false;
				ItalicCoQuanCapTren = false;
				UppercaseCoQuanCapTren = true;
				SizeCoQuan = 14f;
				BoldCoQuan = true;
				ItalicCoQuan = false;
				UppercaseCoQuan = true;
				AgencySeparatorStyle = "Asterisk";
				SizeSoKyHieu = 14f;
				BoldSoKyHieu = false;
				ItalicSoKyHieu = false;
				SizeDiaDanh = 14f;
				BoldDiaDanh = false;
				ItalicDiaDanh = true;
				SizeTenLoai = 15f;
				BoldTenLoai = true;
				ItalicTenLoai = false;
				SizeTrichYeu = 14f;
				BoldTrichYeu = true;
				ItalicTrichYeu = false;
				SizeTrichYeuCongVan = 12f;
				BoldTrichYeuCongVan = false;
				ItalicTrichYeuCongVan = true;
				SubjectSeparatorStyle = "FiveDashes";
				UnderlineSubject = true;
				RecipientHeaderText = "Nơi nhận:";
				SizeTieuDeNoiNhan = 14f;
				BoldTieuDeNoiNhan = false;
				ItalicTieuDeNoiNhan = false;
				UnderlineTieuDeNoiNhan = true;
				SizeNoiNhan = 12f;
				BoldNoiNhan = false;
				ItalicNoiNhan = false;
				RecipientBulletChar = "-";
				RecipientItemPunctuation = ",";
				SizeQuyenHanKy = 14f;
				BoldQuyenHanKy = true;
				ItalicQuyenHanKy = false;
				BoldChucVuKy = false;
				ItalicChucVuKy = false;
				SizeChuKy = 14f;
				BoldChuKy = true;
				ItalicChuKy = false;
				break;
			case RulePackType.HD29_TWDTN:
				RightHeaderTitle = "ĐOÀN TNCS HỒ CHÍ MINH";
				SizeQuocHieu = 15f;
				BoldQuocHieu = true;
				ItalicQuocHieu = false;
				HasTieuNgu = false;
				TieuNguText = "";
				SizeTieuNgu = 14f;
				BoldTieuNgu = true;
				ItalicTieuNgu = false;
				RightHeaderLineStyle = "FullWidth";
				SizeCoQuanCapTren = 14f;
				BoldCoQuanCapTren = false;
				ItalicCoQuanCapTren = false;
				UppercaseCoQuanCapTren = true;
				SizeCoQuan = 14f;
				BoldCoQuan = true;
				ItalicCoQuan = false;
				UppercaseCoQuan = true;
				AgencySeparatorStyle = "ThreeAsterisks";
				SizeSoKyHieu = 14f;
				BoldSoKyHieu = false;
				ItalicSoKyHieu = false;
				SizeDiaDanh = 13f;
				BoldDiaDanh = false;
				ItalicDiaDanh = true;
				SizeTenLoai = 16f;
				BoldTenLoai = true;
				ItalicTenLoai = false;
				SizeTrichYeu = 14f;
				BoldTrichYeu = true;
				ItalicTrichYeu = false;
				SizeTrichYeuCongVan = 12f;
				BoldTrichYeuCongVan = false;
				ItalicTrichYeuCongVan = true;
				SubjectSeparatorStyle = "SolidLine";
				UnderlineSubject = true;
				RecipientHeaderText = "Nơi nhận:";
				SizeTieuDeNoiNhan = 13f;
				BoldTieuDeNoiNhan = true;
				ItalicTieuDeNoiNhan = false;
				UnderlineTieuDeNoiNhan = false;
				SizeNoiNhan = 11f;
				BoldNoiNhan = false;
				ItalicNoiNhan = false;
				RecipientBulletChar = "-";
				RecipientItemPunctuation = ";";
				SizeQuyenHanKy = 14f;
				BoldQuyenHanKy = true;
				ItalicQuyenHanKy = false;
				BoldChucVuKy = false;
				ItalicChucVuKy = false;
				SizeChuKy = 14f;
				BoldChuKy = true;
				ItalicChuKy = false;
				break;
			default:
				RightHeaderTitle = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
				SizeQuocHieu = 13f;
				BoldQuocHieu = true;
				ItalicQuocHieu = false;
				HasTieuNgu = true;
				TieuNguText = "Độc lập - Tự do - Hạnh phúc";
				SizeTieuNgu = 13f;
				BoldTieuNgu = true;
				ItalicTieuNgu = false;
				RightHeaderLineStyle = "FullWidth";
				SizeCoQuanCapTren = 13f;
				BoldCoQuanCapTren = false;
				ItalicCoQuanCapTren = false;
				UppercaseCoQuanCapTren = true;
				SizeCoQuan = 13f;
				BoldCoQuan = true;
				ItalicCoQuan = false;
				UppercaseCoQuan = true;
				AgencySeparatorStyle = "SolidLine";
				SizeSoKyHieu = ((type == RulePackType.TT68_2023_BQP) ? 13f : 14f);
				BoldSoKyHieu = false;
				ItalicSoKyHieu = false;
				SizeDiaDanh = ((type == RulePackType.TT68_2023_BQP) ? 13f : 14f);
				BoldDiaDanh = false;
				ItalicDiaDanh = true;
				SizeTenLoai = 14f;
				BoldTenLoai = true;
				ItalicTenLoai = false;
				SizeTrichYeu = 14f;
				BoldTrichYeu = true;
				ItalicTrichYeu = false;
				SizeTrichYeuCongVan = 12f;
				BoldTrichYeuCongVan = false;
				ItalicTrichYeuCongVan = false;
				SubjectSeparatorStyle = "SolidLine";
				UnderlineSubject = true;
				RecipientHeaderText = "Nơi nhận:";
				SizeTieuDeNoiNhan = 12f;
				BoldTieuDeNoiNhan = true;
				ItalicTieuDeNoiNhan = true;
				UnderlineTieuDeNoiNhan = false;
				SizeNoiNhan = 11f;
				BoldNoiNhan = false;
				ItalicNoiNhan = false;
				RecipientBulletChar = "-";
				RecipientItemPunctuation = ";";
				SizeQuyenHanKy = 14f;
				BoldQuyenHanKy = true;
				ItalicQuyenHanKy = false;
				BoldChucVuKy = true;
				ItalicChucVuKy = false;
				SizeChuKy = 14f;
				BoldChuKy = true;
				ItalicChuKy = false;
				break;
			}
		}

		public RulePackConfig Clone()
		{
			return (RulePackConfig)MemberwiseClone();
		}
	}
}
