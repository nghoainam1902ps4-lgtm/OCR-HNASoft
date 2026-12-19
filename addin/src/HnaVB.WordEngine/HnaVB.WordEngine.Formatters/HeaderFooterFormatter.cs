using System;
using System.Reflection;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine.Formatters
{
	public static class HeaderFooterFormatter
	{
		private static bool HasUserContent(HeaderFooter area)
		{
			if (area == null || !area.Exists)
			{
				return false;
			}
			Range range = area.Range;
			string text = range.Text ?? "";
			if ((text == "\r" || text.Length == 0) && area.Shapes.Count == 0)
			{
				return false;
			}
			if (range.InlineShapes.Count > 0 || area.Shapes.Count > 0 || range.Tables.Count > 0)
			{
				return true;
			}
			bool flag = false;
			foreach (Field field in range.Fields)
			{
				if (field.Type != WdFieldType.wdFieldPage && field.Type != WdFieldType.wdFieldNumPages)
				{
					return true;
				}
				flag = true;
				string text2 = field.Result?.Text;
				if (!string.IsNullOrEmpty(text2))
				{
					text = text.Replace(text2, "");
				}
			}
			if (flag)
			{
				return Regex.Replace(text, "(?i)\\b(trang|page|numpages|mergeformat)\\b|[\\d\\s\\r\\n\\t\\v\\f\\a\\u0013\\u0014\\u0015\\-–—/\\.\\:\\|\\[\\]\\(\\)]+", "").Length > 0;
			}
			return !string.IsNullOrWhiteSpace(text);
		}

		private static void CleanFooterIfOnlyPageNumber(HeaderFooter footerClean)
		{
			if (footerClean == null || !footerClean.Exists)
			{
				return;
			}
			Range range = footerClean.Range;
			if (range == null)
			{
				return;
			}
			string text = range.Text ?? "";
			if (((text == "\r" || text.Length == 0) && range.Frames.Count == 0) || (range.Fields.Count <= 0 && range.Frames.Count <= 0 && string.IsNullOrEmpty(text.Replace("\r", ""))) || HasUserContent(footerClean))
			{
				return;
			}
			if (range.Fields.Count > 0)
			{
				foreach (Field field in range.Fields)
				{
					if (field.Type == WdFieldType.wdFieldPage || field.Type == WdFieldType.wdFieldNumPages)
					{
						try
						{
							field.Delete();
						}
						catch
						{
						}
					}
				}
			}
			try
			{
				while (range.Frames.Count > 0)
				{
					range.Frames[1].Delete();
				}
			}
			catch
			{
			}
			if (string.IsNullOrEmpty((range.Text ?? "").Replace("\r", "")) || !string.IsNullOrWhiteSpace(range.Text))
			{
				return;
			}
			try
			{
				range.Text = "";
			}
			catch
			{
			}
			try
			{
				range.ParagraphFormat.SpaceBefore = 0f;
				range.ParagraphFormat.SpaceAfter = 0f;
				range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				range.Font.Size = 10f;
			}
			catch
			{
			}
		}

		/// <summary>Bỏ số trang ở đầu và cuối trang; nội dung khác do người dùng đặt ở đó giữ nguyên.</summary>
		private static void RemovePageNumbers(Document doc)
		{
			foreach (Section section in doc.Sections)
			{
				foreach (HeadersFooters group in new[] { section.Headers, section.Footers })
				{
					foreach (WdHeaderFooterIndex index in new[] { WdHeaderFooterIndex.wdHeaderFooterPrimary, WdHeaderFooterIndex.wdHeaderFooterFirstPage, WdHeaderFooterIndex.wdHeaderFooterEvenPages })
					{
						try
						{
							CleanFooterIfOnlyPageNumber(group[index]);
						}
						catch (System.Runtime.InteropServices.COMException)
						{
						}
					}
				}
			}
		}

		public static void ApplyPageNumbers(Document doc, PageNumberPreset preset, bool preserveUserContent = false)
		{
			if (doc == null || preset == null)
			{
				return;
			}
			if (preset.None)
			{
				RemovePageNumbers(doc);
				return;
			}
			Sections comObj = null;
			try
			{
				comObj = doc.Sections;
				int count = comObj.Count;
				bool flag = preset.Position == PageNumberPosition.BottomCenter || preset.Position == PageNumberPosition.BottomRight;
				string text = (string.IsNullOrWhiteSpace(preset.FontName) ? "Times New Roman" : preset.FontName);
				WdParagraphAlignment wdParagraphAlignment = ConvertPositionToAlignment(preset.Position);
				for (int i = 1; i <= count; i++)
				{
					OperationProgress.Step();
					Section comObj2 = null;
					HeadersFooters comObj3 = null;
					HeaderFooter comObj4 = null;
					HeadersFooters comObj5 = null;
					HeaderFooter comObj6 = null;
					try
					{
						comObj2 = comObj[i];
						comObj3 = comObj2.Headers;
						comObj5 = comObj2.Footers;
						comObj4 = ((!flag) ? comObj3[WdHeaderFooterIndex.wdHeaderFooterPrimary] : comObj5?[WdHeaderFooterIndex.wdHeaderFooterPrimary]);
						if (comObj4 == null || comObj4.Range == null)
						{
							continue;
						}
						HeadersFooters headersFooters = (flag ? comObj5 : comObj3);
						HeadersFooters headersFooters2 = (flag ? comObj3 : comObj5);
						Range comObj7 = comObj4.Range;
						bool flag2 = false;
						try
						{
							string text2 = comObj7.Text ?? "";
							if (text2 != "\r" && text2.Length > 0 && comObj7.Frames.Count == 0 && comObj7.Fields.Count == 1 && comObj7.Paragraphs.Count == 1 && string.Equals(comObj7.Font.Name, text, StringComparison.OrdinalIgnoreCase) && Math.Abs(comObj7.Font.Size - preset.SizePt) < 0.5f && comObj7.Paragraphs[1].Format.Alignment == wdParagraphAlignment && Math.Abs(comObj7.Paragraphs[1].Format.LeftIndent) < 0.5f && Math.Abs(comObj7.Paragraphs[1].Format.RightIndent) < 0.5f && Math.Abs(comObj7.Paragraphs[1].Format.FirstLineIndent) < 0.5f)
							{
								flag2 = true;
							}
						}
						catch
						{
						}
						try
						{
							if (headersFooters2 != null)
							{
								CleanFooterIfOnlyPageNumber(headersFooters2[WdHeaderFooterIndex.wdHeaderFooterPrimary]);
								if (comObj2.PageSetup.DifferentFirstPageHeaderFooter != 0)
								{
									CleanFooterIfOnlyPageNumber(headersFooters2[WdHeaderFooterIndex.wdHeaderFooterFirstPage]);
								}
								if (comObj2.PageSetup.OddAndEvenPagesHeaderFooter != 0)
								{
									CleanFooterIfOnlyPageNumber(headersFooters2[WdHeaderFooterIndex.wdHeaderFooterEvenPages]);
								}
							}
						}
						catch
						{
						}
						if (flag2)
						{
							if (preset.HideFirstPage && comObj2.PageSetup.DifferentFirstPageHeaderFooter != -1)
							{
								try
								{
									comObj2.PageSetup.DifferentFirstPageHeaderFooter = -1;
								}
								catch
								{
								}
							}
							if (preset.CenterVerticallyInTopMargin || preset.DistanceFromTopPt > 0f)
							{
								try
								{
									if (!flag)
									{
										float num = (preset.CenterVerticallyInTopMargin ? Math.Max(0f, (comObj2.PageSetup.TopMargin - preset.SizePt) / 2f) : preset.DistanceFromTopPt);
										if (Math.Abs(comObj2.PageSetup.HeaderDistance - num) > 0.05f)
										{
											comObj2.PageSetup.HeaderDistance = num;
										}
									}
									else
									{
										float num2 = (preset.CenterVerticallyInTopMargin ? Math.Max(0f, (comObj2.PageSetup.BottomMargin - preset.SizePt) / 2f) : preset.DistanceFromTopPt);
										if (Math.Abs(comObj2.PageSetup.FooterDistance - num2) > 0.05f)
										{
											comObj2.PageSetup.FooterDistance = num2;
										}
									}
								}
								catch
								{
								}
							}
							ComReleaser.Release(ref comObj7);
						}
						else
						{
							if (!preserveUserContent)
							{
								goto IL_03d9;
							}
							bool flag3 = HasUserContent(comObj4);
							if (!flag3 && comObj2.PageSetup.DifferentFirstPageHeaderFooter != 0 && headersFooters != null)
							{
								flag3 = HasUserContent(headersFooters[WdHeaderFooterIndex.wdHeaderFooterFirstPage]);
							}
							if (!flag3 && comObj2.PageSetup.OddAndEvenPagesHeaderFooter != 0 && headersFooters != null)
							{
								flag3 = HasUserContent(headersFooters[WdHeaderFooterIndex.wdHeaderFooterEvenPages]);
							}
							if (!flag3)
							{
								goto IL_03d9;
							}
							ComReleaser.Release(ref comObj7);
						}
						goto end_IL_0072;
						IL_03d9:
						if (preset.HideFirstPage)
						{
							if (comObj2.PageSetup.DifferentFirstPageHeaderFooter != -1)
							{
								comObj2.PageSetup.DifferentFirstPageHeaderFooter = -1;
							}
							try
							{
								HeaderFooter headerFooter = headersFooters?[WdHeaderFooterIndex.wdHeaderFooterFirstPage];
								if (headerFooter != null && headerFooter.Exists && !string.IsNullOrEmpty((headerFooter.Range.Text ?? "").Replace("\r", "")))
								{
									headerFooter.Range.Text = "";
								}
							}
							catch
							{
							}
						}
						if (preset.CenterVerticallyInTopMargin || preset.DistanceFromTopPt > 0f)
						{
							try
							{
								if (!flag)
								{
									float num3 = (preset.CenterVerticallyInTopMargin ? Math.Max(0f, (comObj2.PageSetup.TopMargin - preset.SizePt) / 2f) : preset.DistanceFromTopPt);
									if (Math.Abs(comObj2.PageSetup.HeaderDistance - num3) > 0.05f)
									{
										comObj2.PageSetup.HeaderDistance = num3;
									}
								}
								else
								{
									float num4 = (preset.CenterVerticallyInTopMargin ? Math.Max(0f, (comObj2.PageSetup.BottomMargin - preset.SizePt) / 2f) : preset.DistanceFromTopPt);
									if (Math.Abs(comObj2.PageSetup.FooterDistance - num4) > 0.05f)
									{
										comObj2.PageSetup.FooterDistance = num4;
									}
								}
							}
							catch
							{
							}
						}
						try
						{
							if (comObj2.PageSetup.OddAndEvenPagesHeaderFooter != 0)
							{
								comObj2.PageSetup.OddAndEvenPagesHeaderFooter = 0;
							}
						}
						catch
						{
						}
						try
						{
							while (comObj7.Frames.Count > 0)
							{
								comObj7.Frames[1].Delete();
							}
						}
						catch
						{
						}
						try
						{
							while (comObj7.ContentControls.Count > 0)
							{
								ContentControls contentControls = comObj7.ContentControls;
								object Index = 1;
								contentControls[ref Index].Delete(DeleteContents: true);
							}
						}
						catch
						{
						}
						try
						{
							if (i == 1)
							{
								comObj4.PageNumbers.RestartNumberingAtSection = true;
								comObj4.PageNumbers.StartingNumber = 1;
							}
							else
							{
								comObj4.PageNumbers.RestartNumberingAtSection = false;
							}
						}
						catch
						{
						}
						comObj7.Text = "";
						Fields fields = comObj4.Range.Fields;
						Range duplicate = comObj7.Duplicate;
						object Direction = WdCollapseDirection.wdCollapseStart;
						duplicate.Collapse(ref Direction);
						object Type = WdFieldType.wdFieldPage;
						object Text = Missing.Value;
						object PreserveFormatting = false;
						Field comObj8 = fields.Add(duplicate, ref Type, ref Text, ref PreserveFormatting);
						ComReleaser.Release(ref comObj7);
						comObj7 = comObj4.Range;
						try
						{
							comObj7.ParagraphFormat.TabStops.ClearAll();
						}
						catch
						{
						}
						comObj7.ParagraphFormat.Alignment = wdParagraphAlignment;
						comObj7.ParagraphFormat.SpaceBefore = 0f;
						comObj7.ParagraphFormat.SpaceAfter = 0f;
						try
						{
							comObj7.ParagraphFormat.SpaceBeforeAuto = 0;
							comObj7.ParagraphFormat.SpaceAfterAuto = 0;
						}
						catch
						{
						}
						comObj7.ParagraphFormat.LeftIndent = 0f;
						comObj7.ParagraphFormat.RightIndent = 0f;
						comObj7.ParagraphFormat.FirstLineIndent = 0f;
						try
						{
							comObj7.ParagraphFormat.CharacterUnitLeftIndent = 0f;
							comObj7.ParagraphFormat.CharacterUnitRightIndent = 0f;
							comObj7.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
						}
						catch
						{
						}
						comObj7.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						if (preset.CenterVerticallyInTopMargin)
						{
							comObj7.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceExactly;
							comObj7.ParagraphFormat.LineSpacing = preset.SizePt;
						}
						Paragraph comObj9 = null;
						try
						{
							if (comObj7.Paragraphs.Count >= 1)
							{
								comObj9 = comObj7.Paragraphs[1];
								comObj9.Format.Alignment = wdParagraphAlignment;
								comObj9.Format.LeftIndent = 0f;
								comObj9.Format.RightIndent = 0f;
								comObj9.Format.FirstLineIndent = 0f;
							}
						}
						catch
						{
						}
						comObj7.Font.Name = text;
						comObj7.Font.Size = preset.SizePt;
						comObj7.Font.Bold = (preset.Bold ? (-1) : 0);
						comObj7.Font.Italic = (preset.Italic ? (-1) : 0);
						comObj7.Font.ColorIndex = WdColorIndex.wdBlack;
						ComReleaser.Release(ref comObj8);
						ComReleaser.Release(ref comObj9);
						ComReleaser.Release(ref comObj7);
						end_IL_0072:;
					}
					catch
					{
					}
					finally
					{
						ComReleaser.Release(ref comObj6);
						ComReleaser.Release(ref comObj5);
						ComReleaser.Release(ref comObj4);
						ComReleaser.Release(ref comObj3);
						ComReleaser.Release(ref comObj2);
					}
				}
			}
			catch
			{
			}
			finally
			{
				ComReleaser.Release(ref comObj);
			}
		}

		private static WdParagraphAlignment ConvertPositionToAlignment(PageNumberPosition pos)
		{
			if (pos == PageNumberPosition.TopRight || pos == PageNumberPosition.BottomRight)
			{
				return WdParagraphAlignment.wdAlignParagraphRight;
			}
			return WdParagraphAlignment.wdAlignParagraphCenter;
		}
	}
}
