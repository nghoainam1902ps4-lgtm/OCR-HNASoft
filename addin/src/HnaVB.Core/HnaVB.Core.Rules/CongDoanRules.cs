using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;

namespace HnaVB.Core.Rules
{
	public static class CongDoanRules
	{
		public const string ProfileId = "PROFILE_CDVN";

		public const string Name = "Văn bản Công đoàn Việt Nam";

		public const string Source = "Quyết định số 933/QĐ-TLĐ ngày 14/5/2024 của Tổng Liên đoàn Lao động Việt Nam";

		public const string Description = "Thể thức văn bản của tổ chức Công đoàn: có Quốc hiệu, tên công đoàn cấp trên và công đoàn ban hành, căn cứ chữ đứng, ký TM. Ban Chấp hành";

		public const string ShortName = "Công đoàn (QĐ 933)";

		private static readonly Regex TradeUnionAgency = new Regex("\\b(CONG DOAN|LIEN DOAN LAO DONG|TONG LIEN DOAN|LDLD|CDCS|CD CO SO)\\b", RegexOptions.Compiled);

		public static ProfileModel CreateProfile()
		{
			ProfileModel profileModel = ND30Rules.CreateProfile();
			ProfileModel profileModel2 = new ProfileModel("PROFILE_CDVN", RulePackType.CONGDOAN_QD933_TLD, "Văn bản Công đoàn Việt Nam", "Quyết định số 933/QĐ-TLĐ ngày 14/5/2024 của Tổng Liên đoàn Lao động Việt Nam", "Thể thức văn bản của tổ chức Công đoàn: có Quốc hiệu, tên công đoàn cấp trên và công đoàn ban hành, căn cứ chữ đứng, ký TM. Ban Chấp hành");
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
			ComponentStyle componentStyle = profileModel2.GetComponentStyle(SemanticRole.LegalGround);
			if (componentStyle != null)
			{
				componentStyle = componentStyle.Clone();
				componentStyle.Italic = false;
				componentStyle.Bold = false;
				profileModel2.ComponentStyles[SemanticRole.LegalGround] = componentStyle;
			}
			ComponentLayoutDefaults.Apply(profileModel2);
			return profileModel2;
		}

		public static bool IsTradeUnionHeader(IEnumerable<string> headerLines, Func<string, string> toUnsigned)
		{
			if (headerLines == null || toUnsigned == null)
			{
				return false;
			}
			foreach (string headerLine in headerLines)
			{
				string text = (headerLine ?? "").Trim();
				if (text.Length == 0 || text.Length > 90)
				{
					continue;
				}
				bool flag = false;
				string text2 = text;
				for (int i = 0; i < text2.Length; i++)
				{
					if (char.IsLower(text2[i]))
					{
						flag = true;
						break;
					}
				}
				if (!flag)
				{
					string input = Regex.Replace(toUnsigned(text).ToUpperInvariant(), "\\s+", " ");
					if (TradeUnionAgency.IsMatch(input))
					{
						return true;
					}
				}
			}
			return false;
		}
	}
}
