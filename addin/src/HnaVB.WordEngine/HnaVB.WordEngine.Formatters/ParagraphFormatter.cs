using Microsoft.Office.Interop.Word;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine.Formatters
{
	public static class ParagraphFormatter
	{
		public static void FormatParagraph(Paragraph p, ComponentStyle style, TypographyPreset defaultTypo, bool bulkDefaultsApplied = false, bool applyFontAndSize = true, bool applyParagraphSpacing = true)
		{
			if (p == null)
			{
				return;
			}
			Range comObj = null;
			Font comObj2 = null;
			ParagraphFormat comObj3 = null;
			try
			{
				comObj = p.Range;
				if (comObj == null)
				{
					return;
				}
				comObj2 = comObj.Font;
				comObj3 = p.Format;
				if (applyFontAndSize)
				{
					float size = style?.SizePt ?? defaultTypo?.BodySizePt ?? 14f;
					if (!bulkDefaultsApplied)
					{
						string name = ((defaultTypo != null) ? defaultTypo.FontName : "Times New Roman");
						comObj2.Name = name;
						comObj2.ColorIndex = WdColorIndex.wdBlack;
					}
					comObj2.Size = size;
					if (style != null && style.Bold)
					{
						comObj2.Bold = -1;
					}
					else if (style != null && (style.Role == SemanticRole.NationalHeader || style.Role == SemanticRole.Motto || style.Role == SemanticRole.DocumentDate || style.Role == SemanticRole.DocumentNumber || style.Role == SemanticRole.DispatchSubject || style.Role == SemanticRole.DirectRecipient || style.Role == SemanticRole.LegalGround || style.Role == SemanticRole.RecipientHeader || style.Role == SemanticRole.RecipientItem || style.Role == SemanticRole.SignTitle))
					{
						comObj2.Bold = 0;
					}
					if (style != null && style.Italic)
					{
						comObj2.Italic = -1;
					}
					else if (style != null && (style.Role == SemanticRole.NationalHeader || style.Role == SemanticRole.DocumentNumber || style.Role == SemanticRole.DocumentType || style.Role == SemanticRole.SubjectExcerpt || style.Role == SemanticRole.DispatchSubject || style.Role == SemanticRole.DirectRecipient || style.Role == SemanticRole.LegalGround || style.Role == SemanticRole.ArticleTitle || style.Role == SemanticRole.SectionHeader || style.Role == SemanticRole.PartHeader || style.Role == SemanticRole.ChapterHeader || style.Role == SemanticRole.BodyText || style.Role == SemanticRole.ClauseText || style.Role == SemanticRole.PointText || style.Role == SemanticRole.RecipientHeader || style.Role == SemanticRole.RecipientItem || style.Role == SemanticRole.SignTitle))
					{
						comObj2.Italic = 0;
					}
					if (style == null || style.UnderlineRule == UnderlineRuleType.None)
					{
						comObj2.Underline = WdUnderline.wdUnderlineNone;
						if (!bulkDefaultsApplied)
						{
							comObj.Underline = WdUnderline.wdUnderlineNone;
						}
					}
				}
				if (!bulkDefaultsApplied)
				{
					try
					{
						comObj3.Borders.Enable = 0;
					}
					catch
					{
					}
				}
				if (!applyParagraphSpacing)
				{
					return;
				}
				AlignmentType alignmentType = style?.Alignment ?? defaultTypo?.Alignment ?? AlignmentType.Justify;
				comObj3.Alignment = ConvertAlignment(alignmentType);
				bool flag = false;
				try
				{
					flag = comObj.ListFormat != null && comObj.ListFormat.ListType != WdListType.wdListNoNumbering;
				}
				catch
				{
				}
				if (!flag)
				{
					comObj3.LeftIndent = 0f;
					comObj3.RightIndent = 0f;
				}
				LineSpacingType rule = ((style != null && style.LineSpacingRule.HasValue) ? style.LineSpacingRule.Value : (defaultTypo?.LineSpacingRule ?? LineSpacingType.Multiple));
				float value = ((style != null && style.LineSpacingValue.HasValue) ? style.LineSpacingValue.Value : (defaultTypo?.LineSpacingValue ?? 1.15f));
				ApplyLineSpacing(comObj3, rule, value);
				float spaceBefore = ((style != null && style.SpacingBeforePt.HasValue) ? style.SpacingBeforePt.Value : (defaultTypo?.SpacingBeforePt ?? 0f));
				float spaceAfter = ((style != null && style.SpacingAfterPt.HasValue) ? style.SpacingAfterPt.Value : (defaultTypo?.SpacingAfterPt ?? 6f));
				try
				{
					comObj3.SpaceBeforeAuto = 0;
				}
				catch
				{
				}
				try
				{
					comObj3.SpaceAfterAuto = 0;
				}
				catch
				{
				}
				comObj3.SpaceBefore = spaceBefore;
				comObj3.SpaceAfter = spaceAfter;
				if (!bulkDefaultsApplied)
				{
					comObj3.WidowControl = 0;
					comObj3.KeepWithNext = 0;
					comObj3.KeepTogether = 0;
					try
					{
						comObj3.PageBreakBefore = 0;
					}
					catch
					{
					}
				}
				if (!flag)
				{
					if (style != null && style.FirstLineIndentMm.HasValue)
					{
						comObj3.FirstLineIndent = style.FirstLineIndentPt.Value;
					}
					else if (style != null && (alignmentType == AlignmentType.Center || alignmentType == AlignmentType.Right))
					{
						comObj3.FirstLineIndent = 0f;
					}
					else if (style != null && (style.Role == SemanticRole.SectionHeader || style.Role == SemanticRole.PartHeader || style.Role == SemanticRole.ChapterHeader || style.Role == SemanticRole.SubjectExcerpt || style.Role == SemanticRole.DocumentType || style.Role == SemanticRole.LegalGround || style.Role == SemanticRole.NationalHeader || style.Role == SemanticRole.Motto || style.Role == SemanticRole.PartyHeader || style.Role == SemanticRole.RecipientHeader || style.Role == SemanticRole.RecipientItem || style.Role == SemanticRole.SignAuthority || style.Role == SemanticRole.SignTitle || style.Role == SemanticRole.SignerName || style.Role == SemanticRole.DirectRecipient))
					{
						comObj3.FirstLineIndent = 0f;
					}
					else if (defaultTypo != null && defaultTypo.FirstLineIndentMm > 0f)
					{
						comObj3.FirstLineIndent = defaultTypo.FirstLineIndentPt;
					}
				}
			}
			catch
			{
			}
			finally
			{
				ComReleaser.Release(ref comObj3);
				ComReleaser.Release(ref comObj2);
				ComReleaser.Release(ref comObj);
			}
		}

		private static void ApplyLineSpacing(ParagraphFormat format, LineSpacingType rule, float value)
		{
			switch (rule)
			{
			case LineSpacingType.Exactly:
				format.LineSpacingRule = WdLineSpacing.wdLineSpaceExactly;
				format.LineSpacing = value;
				break;
			case LineSpacingType.Multiple:
				format.LineSpacingRule = WdLineSpacing.wdLineSpaceMultiple;
				format.LineSpacing = value * 12f;
				break;
			case LineSpacingType.OneAndHalf:
				format.LineSpacingRule = WdLineSpacing.wdLineSpace1pt5;
				break;
			case LineSpacingType.Double:
				format.LineSpacingRule = WdLineSpacing.wdLineSpaceDouble;
				break;
			default:
				format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				break;
			}
		}

		private static WdParagraphAlignment ConvertAlignment(AlignmentType align)
		{
			switch (align)
			{
			case AlignmentType.Center:
				return WdParagraphAlignment.wdAlignParagraphCenter;
			case AlignmentType.Right:
				return WdParagraphAlignment.wdAlignParagraphRight;
			case AlignmentType.Justify:
				return WdParagraphAlignment.wdAlignParagraphJustify;
			default:
				return WdParagraphAlignment.wdAlignParagraphLeft;
			}
		}
	}
}
