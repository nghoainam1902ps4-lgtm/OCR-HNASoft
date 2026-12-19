using System.Collections.Generic;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;

namespace HnaVB.Core.Rules
{
	public static class CANDRules
	{
		public const string ProfileId = "PROFILE_CAND";

		public const string Name = "Văn bản Công an nhân dân";

		public const string Source = "Thông tư số 26/2019/TT-BCA, sửa đổi bởi Thông tư số 35/2021/TT-BCA (VBHN số 08/VBHN-BCA)";

		public const string Description = "Thể thức văn bản hành chính trong Công an nhân dân: trình bày theo Điều 8, 9 Nghị định 30/2020/NĐ-CP, Quyết định theo Mẫu 01, 02 Phụ lục II, ghi cấp bậc hàm trước họ tên người ký";

		public const string ShortName = "Công an nhân dân (CAND)";

		public const int MaxHonorificTitlesBeforeRank = 2;

		public const float MaxInitialSignatureScale = 1.5f;

		public static readonly string[] PoliceRanks = new string[15]
		{
			"Đại tướng", "Thượng tướng", "Trung tướng", "Thiếu tướng", "Đại tá", "Thượng tá", "Trung tá", "Thiếu tá", "Đại úy", "Thượng úy",
			"Trung úy", "Thiếu úy", "Thượng sĩ", "Trung sĩ", "Hạ sĩ"
		};

		public static readonly string[] CopyTypes = new string[3] { "SAO Y BẢN CHÍNH", "TRÍCH SAO", "SAO LỤC" };

		public static readonly string[] AgencyKeywordsUnsigned = new string[6] { "BO CONG AN", "CONG AN TINH", "CONG AN THANH PHO", "CONG AN XA", "CONG AN PHUONG", "CONG AN DAC KHU" };

		public static readonly string[] NumberSymbolHints = new string[7] { "-BCA", "-CAT", "/CAT", "-CAX", "/CAX", "-CAP", "/CAP" };

		public static ProfileModel CreateProfile()
		{
			ProfileModel profileModel = ND30Rules.CreateProfile();
			ProfileModel profileModel2 = new ProfileModel("PROFILE_CAND", RulePackType.CAND_TT26_BCA, "Văn bản Công an nhân dân", "Thông tư số 26/2019/TT-BCA, sửa đổi bởi Thông tư số 35/2021/TT-BCA (VBHN số 08/VBHN-BCA)", "Thể thức văn bản hành chính trong Công an nhân dân: trình bày theo Điều 8, 9 Nghị định 30/2020/NĐ-CP, Quyết định theo Mẫu 01, 02 Phụ lục II, ghi cấp bậc hàm trước họ tên người ký");
			profileModel2.Typography.FontName = profileModel.Typography.FontName;
			profileModel2.Typography.BodySizePt = profileModel.Typography.BodySizePt;
			profileModel2.Typography.LineSpacingRule = profileModel.Typography.LineSpacingRule;
			profileModel2.Typography.LineSpacingValue = profileModel.Typography.LineSpacingValue;
			profileModel2.Typography.SpacingBeforePt = profileModel.Typography.SpacingBeforePt;
			profileModel2.Typography.SpacingAfterPt = profileModel.Typography.SpacingAfterPt;
			profileModel2.Typography.FirstLineIndentMm = profileModel.Typography.FirstLineIndentMm;
			profileModel2.Typography.Alignment = profileModel.Typography.Alignment;
			profileModel2.PageSetup.PaperSizeName = profileModel.PageSetup.PaperSizeName;
			profileModel2.PageSetup.Orientation = profileModel.PageSetup.Orientation;
			profileModel2.PageSetup.MarginTopMm = profileModel.PageSetup.MarginTopMm;
			profileModel2.PageSetup.MarginBottomMm = profileModel.PageSetup.MarginBottomMm;
			profileModel2.PageSetup.MarginLeftMm = profileModel.PageSetup.MarginLeftMm;
			profileModel2.PageSetup.MarginRightMm = profileModel.PageSetup.MarginRightMm;
			profileModel2.PageSetup.MirrorMargins = profileModel.PageSetup.MirrorMargins;
			profileModel2.PageNumber.SizePt = profileModel.PageNumber.SizePt;
			profileModel2.PageNumber.Position = profileModel.PageNumber.Position;
			profileModel2.PageNumber.DistanceFromTopMm = profileModel.PageNumber.DistanceFromTopMm;
			profileModel2.PageNumber.HideFirstPage = profileModel.PageNumber.HideFirstPage;
			profileModel2.TablePreset.HeaderFontSizePt = profileModel.TablePreset.HeaderFontSizePt;
			profileModel2.TablePreset.HeaderBold = profileModel.TablePreset.HeaderBold;
			profileModel2.TablePreset.BodyFontSizePt = profileModel.TablePreset.BodyFontSizePt;
			profileModel2.TablePreset.CellPaddingTopMm = profileModel.TablePreset.CellPaddingTopMm;
			profileModel2.TablePreset.CellPaddingBottomMm = profileModel.TablePreset.CellPaddingBottomMm;
			profileModel2.TablePreset.CellPaddingLeftMm = profileModel.TablePreset.CellPaddingLeftMm;
			profileModel2.TablePreset.CellPaddingRightMm = profileModel.TablePreset.CellPaddingRightMm;
			foreach (KeyValuePair<SemanticRole, ComponentStyle> componentStyle2 in profileModel.ComponentStyles)
			{
				profileModel2.ComponentStyles[componentStyle2.Key] = componentStyle2.Value.Clone();
			}
			ComponentStyle componentStyle = profileModel2.GetComponentStyle(SemanticRole.SignerName);
			profileModel2.ComponentStyles[SemanticRole.SignRankName] = new ComponentStyle(SemanticRole.SignRankName, componentStyle.SizePt, bold: true, italic: false, AlignmentType.Center);
			ComponentLayoutDefaults.Apply(profileModel2);
			return profileModel2;
		}

		public static bool IsPoliceAgencyHeader(string headerUnsigned)
		{
			if (string.IsNullOrEmpty(headerUnsigned))
			{
				return false;
			}
			string[] agencyKeywordsUnsigned = AgencyKeywordsUnsigned;
			foreach (string value in agencyKeywordsUnsigned)
			{
				if (headerUnsigned.Contains(value))
				{
					return true;
				}
			}
			return false;
		}
	}
}
