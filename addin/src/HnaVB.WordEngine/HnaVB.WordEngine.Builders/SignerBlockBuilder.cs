using System;
using System.Collections.Generic;
using System.Reflection;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using HnaVB.Core.Rules;
using HnaVB.WordEngine.Formatters;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine.Builders
{
	public static class SignerBlockBuilder
	{
		private static bool IsBlankParagraph(Paragraph p)
		{
			if (p == null)
			{
				return false;
			}
			try
			{
				if (p.Range.Tables.Count > 0)
				{
					return false;
				}
				return (p.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Replace("\v", "")
					.Trim()
					.Length == 0;
			}
			catch
			{
				return false;
			}
		}

		private static void EnsureTrailingBlankParagraphs(Document doc)
		{
			try
			{
				for (int i = 0; i < 2; i++)
				{
					int count = doc.Paragraphs.Count;
					Paragraph p = doc.Paragraphs[count];
					Paragraph paragraph = ((count >= 2) ? doc.Paragraphs[count - 1] : null);
					bool num = IsBlankParagraph(p);
					bool flag = paragraph == null || IsBlankParagraph(paragraph);
					if (!(num && flag))
					{
						doc.Content.InsertParagraphAfter();
						Paragraph last = doc.Paragraphs.Last;
						try
						{
							last.Format.FirstLineIndent = 0f;
							last.Format.SpaceBefore = 0f;
							last.Format.SpaceAfter = 0f;
						}
						catch
						{
						}
						continue;
					}
					break;
				}
			}
			catch
			{
			}
		}

		public static Table InsertOrUpdateSignerTable(Document doc, ProfileModel profile, SignerProfile signer, RecipientProfile recipient, bool skipExistingSearch = false, bool moveSelection = true)
		{
			if (doc == null || profile == null)
			{
				return null;
			}
			try
			{
				if (profile.PageSetup != null)
				{
					PageSetup pageSetup = doc.PageSetup;
					if (Math.Abs(pageSetup.LeftMargin - profile.PageSetup.MarginLeftPt) > 1f || Math.Abs(pageSetup.RightMargin - profile.PageSetup.MarginRightPt) > 1f)
					{
						PageSetupFormatter.ApplyPageSetup(doc, profile);
					}
				}
			}
			catch
			{
			}
			Range comObj = null;
			Table table = (skipExistingSearch ? null : SignatureRebuilder.FindExistingSignatureTable(doc));
			try
			{
				if (table != null && SignatureRebuilder.HasAtLeastTwoColumns(table))
				{
					try
					{
						for (int i = 1; i <= table.Rows.Count; i++)
						{
							for (int j = 1; j <= table.Rows[i].Cells.Count; j++)
							{
								Cell cell = table.Rows[i].Cells[j];
								int num = 0;
								while (cell.Tables.Count > 0 && ++num <= 10)
								{
									try
									{
										cell.Tables[1].Delete();
									}
									catch
									{
										break;
									}
								}
							}
						}
					}
					catch
					{
					}
				}
				else
				{
					EnsureTrailingBlankParagraphs(doc);
					object Start = doc.Content.End - 1;
					object End = doc.Content.End - 1;
					comObj = doc.Range(ref Start, ref End);
					if (comObj.Tables.Count > 0)
					{
						doc.Content.InsertParagraphAfter();
						Start = doc.Content.End - 1;
						End = doc.Content.End - 1;
						comObj = doc.Range(ref Start, ref End);
					}
					Tables tables = doc.Tables;
					Range range = comObj;
					object DefaultTableBehavior = Missing.Value;
					object AutoFitBehavior = Missing.Value;
					table = tables.Add(range, 1, 2, ref DefaultTableBehavior, ref AutoFitBehavior);
				}
				table.Borders.Enable = 0;
				try
				{
					table.Title = "HNA_SignatureTemplate";
				}
				catch
				{
				}
				table.Rows.WrapAroundText = 0;
				table.Rows.LeftIndent = 0f;
				table.Rows.Alignment = WdRowAlignment.wdAlignRowLeft;
				table.Rows.AllowBreakAcrossPages = 0;
				try
				{
					table.LeftPadding = 0f;
					table.RightPadding = 0f;
					table.TopPadding = 0f;
					table.BottomPadding = 0f;
				}
				catch
				{
				}
				try
				{
					table.PreferredWidthType = WdPreferredWidthType.wdPreferredWidthPercent;
					table.PreferredWidth = 100f;
					float num2 = 467.72f;
					try
					{
						num2 = doc.PageSetup.PageWidth - doc.PageSetup.LeftMargin - doc.PageSetup.RightMargin;
					}
					catch
					{
					}
					if (num2 < UnitConverter.MmToPt(120f) || num2 > UnitConverter.MmToPt(250f))
					{
						num2 = UnitConverter.MmToPt(165f);
					}
					float width = num2 * 0.45f;
					float width2 = num2 * 0.55f;
					for (int k = 1; k <= table.Rows.Count; k++)
					{
						if (table.Rows[k].Cells.Count >= 2)
						{
							table.Rows[k].Cells[1].PreferredWidthType = WdPreferredWidthType.wdPreferredWidthPercent;
							table.Rows[k].Cells[1].PreferredWidth = 45f;
							table.Rows[k].Cells[2].PreferredWidthType = WdPreferredWidthType.wdPreferredWidthPercent;
							table.Rows[k].Cells[2].PreferredWidth = 55f;
							try
							{
								table.Rows[k].Cells[1].Width = width;
								table.Rows[k].Cells[2].Width = width2;
							}
							catch
							{
							}
						}
					}
				}
				catch
				{
				}
				RulePackConfig customConfig = profile.CustomConfig;
				string text = ((customConfig != null && !string.IsNullOrWhiteSpace(customConfig.RecipientHeaderText)) ? customConfig.RecipientHeaderText.Trim() : "Nơi nhận:");
				ComponentStyle componentStyle = profile.GetComponentStyle(SemanticRole.RecipientHeader);
				float size = customConfig?.SizeTieuDeNoiNhan ?? ((componentStyle != null && componentStyle.SizePt > 0f) ? componentStyle.SizePt : ((profile.RulePack == RulePackType.HD05_VPTW) ? 14f : 12f));
				bool flag = RulePackTraits.IsYouthUnion(profile.RulePack);
				bool flag2 = profile.RulePack != RulePackType.HD05_VPTW && !flag;
				string text2 = ((customConfig != null && !string.IsNullOrWhiteSpace(customConfig.RecipientBulletChar)) ? customConfig.RecipientBulletChar.Trim() : "-");
				List<string> list = new List<string>();
				if (signer != null && !string.IsNullOrEmpty(signer.RecipientList))
				{
					string[] array = signer.RecipientList.Split(new char[2] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
					for (int l = 0; l < array.Length; l++)
					{
						string text3 = array[l].Trim();
						if (!string.IsNullOrEmpty(text3))
						{
							if (!text3.StartsWith("-") && !text3.StartsWith(text2))
							{
								text3 = text2 + " " + text3;
							}
							list.Add(text3);
						}
					}
				}
				else if (recipient != null)
				{
					list = recipient.GetFormattedItems();
				}
				if (list.Count == 0)
				{
					if (profile.RulePack == RulePackType.HD05_VPTW)
					{
						list.Add(text2 + " Như trên,");
						list.Add(text2 + " Lưu Văn phòng.");
					}
					else
					{
						list.Add(text2 + " Như trên;");
						list.Add(flag ? (text2 + " Lưu VP.") : (text2 + " Lưu: VT."));
					}
				}
				else if (profile.RulePack == RulePackType.HD05_VPTW || customConfig != null)
				{
					string text4 = ((customConfig != null && !string.IsNullOrWhiteSpace(customConfig.RecipientItemPunctuation)) ? customConfig.RecipientItemPunctuation.Trim() : ((profile.RulePack == RulePackType.HD05_VPTW) ? "," : ";"));
					for (int m = 0; m < list.Count; m++)
					{
						string text5 = list[m].TrimEnd();
						string text6 = ((m < list.Count - 1 && text4 != ".") ? text4 : ".");
						text5 = ((!text5.EndsWith(";") && !text5.EndsWith(",") && !text5.EndsWith(":") && !text5.EndsWith(".")) ? (text5 + text6) : (text5.Substring(0, text5.Length - 1).TrimEnd() + text6));
						list[m] = text5;
					}
				}
				List<string> list2 = list;
				string text7 = text + "\r" + string.Join("\r", list2.ToArray());
				string text10;
				if (signer != null)
				{
					string text8 = (signer.AuthorityTitle ?? "").Trim();
					string text9 = (signer.Position ?? "").Trim();
					text10 = ((!string.IsNullOrEmpty(text8) && !string.IsNullOrEmpty(text9)) ? ((!text8.Equals(text9, StringComparison.OrdinalIgnoreCase) && !text8.Contains(text9)) ? (text8 + "\r" + text9) : text8) : ((!string.IsNullOrEmpty(text8)) ? text8 : (string.IsNullOrEmpty(text9) ? ((profile.RulePack == RulePackType.HD05_VPTW) ? "BÍ THƯ" : "CHỦ TỊCH") : text9)));
				}
				else
				{
					text10 = ((profile.RulePack == RulePackType.HD05_VPTW) ? "BÍ THƯ" : "CHỦ TỊCH");
				}
				string text11 = ((signer != null && !string.IsNullOrEmpty(signer.DisplaySignerName)) ? signer.DisplaySignerName : "Họ và tên");
				text10 = text10.Replace("\r\n", "\r").Replace("\n", "\r").Trim('\r', ' ');
				int count = ((customConfig != null) ? Math.Max(1, Math.Min(10, customConfig.SignatureBlankLines)) : 4);
				string text12 = new string('\r', count);
				string text13 = text10 + text12 + text11;
				Cell cell2 = table.Cell(1, 1);
				cell2.TopPadding = 0f;
				cell2.BottomPadding = 0f;
				cell2.LeftPadding = 0f;
				cell2.RightPadding = 0f;
				Range range2 = cell2.Range;
				range2.Text = text7;
				Cell cell3 = table.Cell(1, 2);
				cell3.TopPadding = 0f;
				cell3.BottomPadding = 0f;
				cell3.LeftPadding = 0f;
				cell3.RightPadding = 0f;
				Range range3 = cell3.Range;
				range3.Text = text13;
				Range range4 = table.Range;
				range4.Font.Name = "Times New Roman";
				ParagraphFormat paragraphFormat = range4.ParagraphFormat;
				try
				{
					paragraphFormat.SpaceBeforeAuto = 0;
				}
				catch
				{
				}
				try
				{
					paragraphFormat.SpaceAfterAuto = 0;
				}
				catch
				{
				}
				paragraphFormat.SpaceBefore = 0f;
				paragraphFormat.SpaceAfter = 0f;
				paragraphFormat.FirstLineIndent = 0f;
				paragraphFormat.LeftIndent = 0f;
				paragraphFormat.RightIndent = 0f;
				paragraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				paragraphFormat.WidowControl = 0;
				paragraphFormat.KeepWithNext = 0;
				paragraphFormat.KeepTogether = 0;
				paragraphFormat.PageBreakBefore = 0;
				for (int n = 1; n <= range2.Paragraphs.Count; n++)
				{
					Paragraph paragraph = range2.Paragraphs[n];
					try
					{
						paragraph.Format.SpaceBeforeAuto = 0;
					}
					catch
					{
					}
					try
					{
						paragraph.Format.SpaceAfterAuto = 0;
					}
					catch
					{
					}
					paragraph.Format.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
					paragraph.Format.FirstLineIndent = 0f;
					paragraph.Format.LeftIndent = 0f;
					paragraph.Format.RightIndent = 0f;
					paragraph.Format.SpaceBefore = 0f;
					paragraph.Format.SpaceAfter = 0f;
					paragraph.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph.Format.WidowControl = 0;
					paragraph.Format.KeepWithNext = 0;
					paragraph.Format.KeepTogether = 0;
				}
				for (int num3 = 1; num3 <= range3.Paragraphs.Count; num3++)
				{
					Paragraph paragraph2 = range3.Paragraphs[num3];
					try
					{
						paragraph2.Format.SpaceBeforeAuto = 0;
					}
					catch
					{
					}
					try
					{
						paragraph2.Format.SpaceAfterAuto = 0;
					}
					catch
					{
					}
					paragraph2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					paragraph2.Format.FirstLineIndent = 0f;
					paragraph2.Format.LeftIndent = 0f;
					paragraph2.Format.RightIndent = 0f;
					paragraph2.Format.SpaceBefore = 0f;
					paragraph2.Format.SpaceAfter = 0f;
					paragraph2.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph2.Format.WidowControl = 0;
					paragraph2.Format.KeepWithNext = 0;
					paragraph2.Format.KeepTogether = 0;
				}
				range2.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
				ComponentStyle componentStyle2 = profile.GetComponentStyle(SemanticRole.RecipientItem);
				float size2 = customConfig?.SizeNoiNhan ?? ((componentStyle2 != null && componentStyle2.SizePt > 0f) ? componentStyle2.SizePt : ((profile.RulePack == RulePackType.HD05_VPTW) ? 12f : 11f));
				range2.Font.Size = size2;
				range2.Font.Bold = ((customConfig == null) ? ((componentStyle2 != null && componentStyle2.Bold) ? (-1) : 0) : (customConfig.BoldNoiNhan ? (-1) : 0));
				range2.Font.Italic = ((customConfig == null) ? ((componentStyle2 != null && componentStyle2.Italic) ? (-1) : 0) : (customConfig.ItalicNoiNhan ? (-1) : 0));
				Range range5 = range2.Paragraphs[1].Range;
				range5.Font.Size = size;
				range5.Font.Bold = ((customConfig == null) ? ((profile.RulePack != RulePackType.HD05_VPTW) ? (-1) : 0) : (customConfig.BoldTieuDeNoiNhan ? (-1) : 0));
				range5.Font.Italic = ((customConfig == null) ? (flag2 ? (-1) : 0) : (customConfig.ItalicTieuDeNoiNhan ? (-1) : 0));
				bool flag3 = customConfig?.UnderlineTieuDeNoiNhan ?? (profile.RulePack == RulePackType.HD05_VPTW);
				range5.Font.Underline = (flag3 ? WdUnderline.wdUnderlineSingle : WdUnderline.wdUnderlineNone);
				range3.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				ComponentStyle componentStyle3 = profile.GetComponentStyle(SemanticRole.SignerName);
				ComponentStyle componentStyle4 = profile.GetComponentStyle(SemanticRole.SignAuthority);
				ComponentStyle componentStyle5 = profile.GetComponentStyle(SemanticRole.SignTitle);
				float size3 = customConfig?.SizeChuKy ?? ((componentStyle3 != null && componentStyle3.SizePt > 0f) ? componentStyle3.SizePt : 14f);
				int bold = ((customConfig == null) ? ((componentStyle3 == null) ? (-1) : (componentStyle3.Bold ? (-1) : 0)) : (customConfig.BoldChuKy ? (-1) : 0));
				int italic = ((customConfig == null) ? ((componentStyle3 != null && componentStyle3.Italic) ? (-1) : 0) : (customConfig.ItalicChuKy ? (-1) : 0));
				float size4 = customConfig?.SizeQuyenHanKy ?? ((componentStyle5 != null && componentStyle5.SizePt > 0f) ? componentStyle5.SizePt : 14f);
				int num4 = ((customConfig == null) ? ((componentStyle4 == null) ? (-1) : (componentStyle4.Bold ? (-1) : 0)) : (customConfig.BoldQuyenHanKy ? (-1) : 0));
				int num5 = ((customConfig == null) ? ((componentStyle4 != null && componentStyle4.Italic) ? (-1) : 0) : (customConfig.ItalicQuyenHanKy ? (-1) : 0));
				int num6 = ((customConfig == null) ? ((componentStyle5 == null) ? ((!flag && profile.RulePack != RulePackType.HD05_VPTW) ? (-1) : 0) : (componentStyle5.Bold ? (-1) : 0)) : (customConfig.BoldChucVuKy ? (-1) : 0));
				int num7 = ((customConfig == null) ? ((componentStyle5 != null && componentStyle5.Italic) ? (-1) : 0) : (customConfig.ItalicChucVuKy ? (-1) : 0));
				range3.Font.Size = size4;
				range3.Font.Bold = num4;
				range3.Font.Italic = num5;
				int count2 = range3.Paragraphs.Count;
				if (count2 >= 1)
				{
					Range range6 = range3.Paragraphs[count2].Range;
					range6.Font.Size = size3;
					range6.Font.Bold = bold;
					range6.Font.Italic = italic;
				}
				for (int num8 = 1; num8 < count2; num8++)
				{
					Range range7 = range3.Paragraphs[num8].Range;
					string text14 = (range7.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
					if (text14.Length != 0)
					{
						bool flag4 = RegexPatterns.SignAuthority.IsMatch(text14);
						if (!flag4 && signer != null && !string.IsNullOrEmpty(signer.AuthorityTitle))
						{
							flag4 = signer.AuthorityTitle.IndexOf(text14, StringComparison.OrdinalIgnoreCase) >= 0;
						}
						range7.Font.Size = size4;
						range7.Font.Bold = (flag4 ? num4 : num6);
						range7.Font.Italic = (flag4 ? num5 : num7);
					}
				}
				try
				{
					Range range8 = table.Range;
					object Direction = WdCollapseDirection.wdCollapseEnd;
					range8.Collapse(ref Direction);
					if (range8.End >= doc.Content.End - 2)
					{
						range8.InsertParagraphAfter();
						range8.Collapse(ref Direction);
					}
					if (moveSelection)
					{
						range8.Select();
					}
				}
				catch
				{
				}
				return table;
			}
			catch
			{
				return table;
			}
			finally
			{
				ComReleaser.Release(ref comObj);
			}
		}
	}
}
