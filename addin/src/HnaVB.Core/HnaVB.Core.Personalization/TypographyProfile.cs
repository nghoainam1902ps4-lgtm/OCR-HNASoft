using System;
using HnaVB.Core.Enums;
using HnaVB.Core.Rules;

namespace HnaVB.Core.Personalization
{
	public class TypographyProfile
	{
		private float _sizeQuocHieu = 13f;

		private float _sizeTieuNgu = 13f;

		private float _sizeCoQuan = 13f;

		private float _sizeSoKyHieu = 14f;

		private float _sizeDiaDanh = 14f;

		private float _sizeTenLoai = 14f;

		private float _sizeTrichYeu = 14f;

		private float _sizeTrichYeuCongVan = 12f;

		private float _sizeThanBai = 14f;

		private float _sizeNoiNhan = 11f;

		private float _sizeChuKy = 14f;

		public float SizeQuocHieu
		{
			get
			{
				return _sizeQuocHieu;
			}
			set
			{
				_sizeQuocHieu = (float)Math.Round(value);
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
				_sizeTieuNgu = (float)Math.Round(value);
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
				_sizeCoQuan = (float)Math.Round(value);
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
				_sizeSoKyHieu = (float)Math.Round(value);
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
				_sizeDiaDanh = (float)Math.Round(value);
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
				_sizeTenLoai = (float)Math.Round(value);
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
				_sizeTrichYeu = (float)Math.Round(value);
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
				_sizeTrichYeuCongVan = (float)Math.Round(value);
			}
		}

		public float SizeThanBai
		{
			get
			{
				return _sizeThanBai;
			}
			set
			{
				_sizeThanBai = (float)Math.Round(value);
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
				_sizeNoiNhan = (float)Math.Round(value);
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
				_sizeChuKy = (float)Math.Round(value);
			}
		}

		public bool BoldQuocHieu { get; set; }

		public bool ItalicQuocHieu { get; set; }

		public bool BoldTieuNgu { get; set; }

		public bool ItalicTieuNgu { get; set; }

		public bool BoldCoQuan { get; set; }

		public bool ItalicCoQuan { get; set; }

		public bool BoldSoKyHieu { get; set; }

		public bool ItalicSoKyHieu { get; set; }

		public bool BoldDiaDanh { get; set; }

		public bool ItalicDiaDanh { get; set; }

		public bool BoldTenLoai { get; set; }

		public bool ItalicTenLoai { get; set; }

		public bool BoldTrichYeu { get; set; }

		public bool ItalicTrichYeu { get; set; }

		public bool BoldTrichYeuCongVan { get; set; }

		public bool ItalicTrichYeuCongVan { get; set; }

		public bool BoldThanBai { get; set; }

		public bool ItalicThanBai { get; set; }

		public bool BoldNoiNhan { get; set; }

		public bool ItalicNoiNhan { get; set; }

		public bool BoldChuKy { get; set; }

		public bool ItalicChuKy { get; set; }

		public TypographyProfile()
		{
			SizeQuocHieu = 13f;
			SizeTieuNgu = 13f;
			SizeCoQuan = 13f;
			SizeSoKyHieu = 14f;
			SizeDiaDanh = 14f;
			SizeTenLoai = 14f;
			SizeTrichYeu = 14f;
			SizeTrichYeuCongVan = 12f;
			SizeThanBai = 14f;
			SizeNoiNhan = 11f;
			SizeChuKy = 14f;
			BoldQuocHieu = true;
			ItalicQuocHieu = false;
			BoldTieuNgu = true;
			ItalicTieuNgu = false;
			BoldCoQuan = true;
			ItalicCoQuan = false;
			BoldSoKyHieu = false;
			ItalicSoKyHieu = false;
			BoldDiaDanh = false;
			ItalicDiaDanh = true;
			BoldTenLoai = true;
			ItalicTenLoai = false;
			BoldTrichYeu = true;
			ItalicTrichYeu = false;
			BoldTrichYeuCongVan = false;
			ItalicTrichYeuCongVan = false;
			BoldThanBai = false;
			ItalicThanBai = false;
			BoldNoiNhan = false;
			ItalicNoiNhan = false;
			BoldChuKy = true;
			ItalicChuKy = false;
		}

		public TypographyProfile Clone()
		{
			return new TypographyProfile
			{
				SizeQuocHieu = SizeQuocHieu,
				SizeTieuNgu = SizeTieuNgu,
				SizeCoQuan = SizeCoQuan,
				SizeSoKyHieu = SizeSoKyHieu,
				SizeDiaDanh = SizeDiaDanh,
				SizeTenLoai = SizeTenLoai,
				SizeTrichYeu = SizeTrichYeu,
				SizeTrichYeuCongVan = SizeTrichYeuCongVan,
				SizeThanBai = SizeThanBai,
				SizeNoiNhan = SizeNoiNhan,
				SizeChuKy = SizeChuKy,
				BoldQuocHieu = BoldQuocHieu,
				ItalicQuocHieu = ItalicQuocHieu,
				BoldTieuNgu = BoldTieuNgu,
				ItalicTieuNgu = ItalicTieuNgu,
				BoldCoQuan = BoldCoQuan,
				ItalicCoQuan = ItalicCoQuan,
				BoldSoKyHieu = BoldSoKyHieu,
				ItalicSoKyHieu = ItalicSoKyHieu,
				BoldDiaDanh = BoldDiaDanh,
				ItalicDiaDanh = ItalicDiaDanh,
				BoldTenLoai = BoldTenLoai,
				ItalicTenLoai = ItalicTenLoai,
				BoldTrichYeu = BoldTrichYeu,
				ItalicTrichYeu = ItalicTrichYeu,
				BoldTrichYeuCongVan = BoldTrichYeuCongVan,
				ItalicTrichYeuCongVan = ItalicTrichYeuCongVan,
				BoldThanBai = BoldThanBai,
				ItalicThanBai = ItalicThanBai,
				BoldNoiNhan = BoldNoiNhan,
				ItalicNoiNhan = ItalicNoiNhan,
				BoldChuKy = BoldChuKy,
				ItalicChuKy = ItalicChuKy
			};
		}

		public void ValidateAndClamp(RulePackType rulePack)
		{
			if (rulePack == RulePackType.HD05_VPTW || rulePack == RulePackType.HD29_TWDTN)
			{
				SizeQuocHieu = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.PartyHeader, SizeQuocHieu);
			}
			else
			{
				SizeQuocHieu = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.NationalHeader, SizeQuocHieu);
				SizeTieuNgu = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.Motto, SizeTieuNgu);
			}
			SizeCoQuan = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.IssuingAgency, SizeCoQuan);
			SizeSoKyHieu = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.DocumentNumber, SizeSoKyHieu);
			SizeDiaDanh = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.DocumentDate, SizeDiaDanh);
			SizeTenLoai = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.DocumentType, SizeTenLoai);
			SizeTrichYeu = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.SubjectExcerpt, SizeTrichYeu);
			SizeTrichYeuCongVan = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.DispatchSubject, SizeTrichYeuCongVan);
			SizeThanBai = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.BodyText, SizeThanBai);
			SizeNoiNhan = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.RecipientItem, SizeNoiNhan);
			SizeChuKy = LegalFontSizeStandards.EnsureLegalInteger(rulePack, SemanticRole.SignerName, SizeChuKy);
		}

		public static TypographyProfile CreateND30Default()
		{
			return new TypographyProfile
			{
				SizeQuocHieu = 13f,
				SizeTieuNgu = 13f,
				SizeCoQuan = 13f,
				SizeSoKyHieu = 14f,
				SizeDiaDanh = 14f,
				SizeTenLoai = 14f,
				SizeTrichYeu = 14f,
				SizeTrichYeuCongVan = 12f,
				SizeThanBai = 14f,
				SizeNoiNhan = 11f,
				SizeChuKy = 14f,
				BoldQuocHieu = true,
				ItalicQuocHieu = false,
				BoldTieuNgu = true,
				ItalicTieuNgu = false,
				BoldCoQuan = true,
				ItalicCoQuan = false,
				BoldSoKyHieu = false,
				ItalicSoKyHieu = false,
				BoldDiaDanh = false,
				ItalicDiaDanh = true,
				BoldTenLoai = true,
				ItalicTenLoai = false,
				BoldTrichYeu = true,
				ItalicTrichYeu = false,
				BoldTrichYeuCongVan = false,
				ItalicTrichYeuCongVan = false,
				BoldThanBai = false,
				ItalicThanBai = false,
				BoldNoiNhan = false,
				ItalicNoiNhan = false,
				BoldChuKy = true,
				ItalicChuKy = false
			};
		}

		public static TypographyProfile CreateHD05Default()
		{
			return new TypographyProfile
			{
				SizeQuocHieu = 15f,
				SizeTieuNgu = 14f,
				SizeCoQuan = 14f,
				SizeSoKyHieu = 14f,
				SizeDiaDanh = 14f,
				SizeTenLoai = 15f,
				SizeTrichYeu = 14f,
				SizeTrichYeuCongVan = 12f,
				SizeThanBai = 14f,
				SizeNoiNhan = 12f,
				SizeChuKy = 14f,
				BoldQuocHieu = true,
				ItalicQuocHieu = false,
				BoldTieuNgu = true,
				ItalicTieuNgu = false,
				BoldCoQuan = true,
				ItalicCoQuan = false,
				BoldSoKyHieu = false,
				ItalicSoKyHieu = false,
				BoldDiaDanh = false,
				ItalicDiaDanh = true,
				BoldTenLoai = true,
				ItalicTenLoai = false,
				BoldTrichYeu = true,
				ItalicTrichYeu = false,
				BoldTrichYeuCongVan = false,
				ItalicTrichYeuCongVan = true,
				BoldThanBai = false,
				ItalicThanBai = false,
				BoldNoiNhan = false,
				ItalicNoiNhan = false,
				BoldChuKy = true,
				ItalicChuKy = false
			};
		}

		public static TypographyProfile CreateTT68Default()
		{
			return new TypographyProfile
			{
				SizeQuocHieu = 13f,
				SizeTieuNgu = 13f,
				SizeCoQuan = 13f,
				SizeSoKyHieu = 13f,
				SizeDiaDanh = 13f,
				SizeTenLoai = 14f,
				SizeTrichYeu = 14f,
				SizeTrichYeuCongVan = 12f,
				SizeThanBai = 14f,
				SizeNoiNhan = 11f,
				SizeChuKy = 14f,
				BoldQuocHieu = true,
				ItalicQuocHieu = false,
				BoldTieuNgu = true,
				ItalicTieuNgu = false,
				BoldCoQuan = true,
				ItalicCoQuan = false,
				BoldSoKyHieu = false,
				ItalicSoKyHieu = false,
				BoldDiaDanh = false,
				ItalicDiaDanh = true,
				BoldTenLoai = true,
				ItalicTenLoai = false,
				BoldTrichYeu = true,
				ItalicTrichYeu = false,
				BoldTrichYeuCongVan = false,
				ItalicTrichYeuCongVan = false,
				BoldThanBai = false,
				ItalicThanBai = false,
				BoldNoiNhan = false,
				ItalicNoiNhan = false,
				BoldChuKy = true,
				ItalicChuKy = false
			};
		}

		public static TypographyProfile CreateHD29Default()
		{
			return new TypographyProfile
			{
				SizeQuocHieu = 15f,
				SizeTieuNgu = 14f,
				SizeCoQuan = 14f,
				SizeSoKyHieu = 14f,
				SizeDiaDanh = 13f,
				SizeTenLoai = 16f,
				SizeTrichYeu = 14f,
				SizeTrichYeuCongVan = 12f,
				SizeThanBai = 14f,
				SizeNoiNhan = 11f,
				SizeChuKy = 14f,
				BoldQuocHieu = true,
				ItalicQuocHieu = false,
				BoldTieuNgu = true,
				ItalicTieuNgu = false,
				BoldCoQuan = true,
				ItalicCoQuan = false,
				BoldSoKyHieu = false,
				ItalicSoKyHieu = false,
				BoldDiaDanh = false,
				ItalicDiaDanh = true,
				BoldTenLoai = true,
				ItalicTenLoai = false,
				BoldTrichYeu = true,
				ItalicTrichYeu = false,
				BoldTrichYeuCongVan = false,
				ItalicTrichYeuCongVan = true,
				BoldThanBai = false,
				ItalicThanBai = false,
				BoldNoiNhan = false,
				ItalicNoiNhan = false,
				BoldChuKy = true,
				ItalicChuKy = false
			};
		}
	}
}
