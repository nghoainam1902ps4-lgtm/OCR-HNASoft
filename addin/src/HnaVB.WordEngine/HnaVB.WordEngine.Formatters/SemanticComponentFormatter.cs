using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.WordEngine.Builders;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine.Formatters
{
	public static class SemanticComponentFormatter
	{
		private sealed class Target
		{
			public int Start;

			public int End;

			public SemanticRole Role;

			public bool MixedParagraph;

			public string Text;
		}

		private static readonly Regex Agency = new Regex("^(HỘI\\b|BAN\\b|ỦY BAN\\b|UBND\\b|HĐND\\b|BỘ\\b|SỞ\\b|CỤC\\b|TỔNG CỤC\\b|PHÒNG\\b|VĂN PHÒNG\\b|CHI NHÁNH\\b|TRUNG TÂM\\b|VIỆN\\b|TRƯỜNG\\b|ĐẢNG\\b|CHI BỘ\\b|TỈNH ỦY\\b|THÀNH ỦY\\b|HUYỆN ỦY\\b|BCH\\b|TỈNH ĐOÀN\\b|THÀNH ĐOÀN\\b|HUYỆN ĐOÀN\\b|QUẬN ĐOÀN\\b|THỊ ĐOÀN\\b|ĐOÀN\\b|CHI ĐOÀN\\b|LIÊN CHI ĐOÀN\\b|PHÂN ĐOÀN\\b|ĐẠI HỘI\\b|QUÂN\\b|SƯ ĐOÀN\\b|LỮ ĐOÀN\\b|TRUNG ĐOÀN\\b|TIỂU ĐOÀN\\b)", RegexOptions.IgnoreCase);

		private static readonly Regex Date = new Regex("^[^,\\r]+,\\s*ngày\\b.*\\btháng\\b.*\\bnăm\\b", RegexOptions.IgnoreCase);

		private static readonly Regex Name = new Regex("^[\\p{L}][\\p{L}\\p{M} .-]*$");

		public static int RawHeaderEnd(Document doc)
		{
			if (HeaderRebuilder.FindExistingHeaderTable(doc) != null)
			{
				return 0;
			}
			bool flag = false;
			int num = 0;
			foreach (Paragraph paragraph in doc.Paragraphs)
			{
				OperationProgress.Step();
				if (++num > 25)
				{
					break;
				}
				if (paragraph.Range.Tables.Count <= 0)
				{
					string text = paragraph.Range.Text.Trim();
					if (flag && (RegexPatterns.DirectRecipient.IsMatch(text) || HeaderRebuilder.IsDocumentTitle(text) || RegexPatterns.LegalGround.IsMatch(text) || (RegexPatterns.DocumentType.IsMatch(text) && text == text.ToUpperInvariant() && text.Length <= 60) || text.Length > 80))
					{
						return paragraph.Range.Start;
					}
					flag |= RegexPatterns.NationalHeader.IsMatch(text) || RegexPatterns.PartyHeader.IsMatch(text) || RegexPatterns.YouthUnionHeader.IsMatch(text) || HeaderRebuilder.IsMottoLine(text);
				}
			}
			return 0;
		}

		public static int Apply(Document doc, ProfileModel profile, Range scope = null, bool reflowTables = true, bool signatureOnly = false)
		{
			string text = doc.Content.Text;
			List<Target> list = new List<Target>();
			List<Table> list2 = new List<Table>();
			int num = RawHeaderEnd(doc);
			if (num > 0 && !signatureOnly)
			{
				bool recipients = false;
				bool signer = false;
				object Start = 0;
				object End = num;
				Parse(doc.Range(ref Start, ref End), list, header: true, signature: false, 0, ref recipients, ref signer);
			}
			Table table = HeaderRebuilder.FindExistingHeaderTable(doc);
			Table table2 = SignatureRebuilder.FindExistingSignatureTable(doc);
			foreach (Table table5 in doc.Tables)
			{
				OperationProgress.Step();
				bool flag = scope != null && table5.Range.Start >= scope.Start - 1 && table5.Range.End <= scope.End + 1;
				if (!flag)
				{
					try
					{
						if ((table != null && table5.Range.Start == table.Range.Start) || (table2 != null && table5.Range.Start == table2.Range.Start))
						{
							continue;
						}
						goto IL_0110;
					}
					catch
					{
						goto IL_0110;
					}
				}
				goto IL_0110;
				IL_0110:
				string text2 = table5.Range.Text;
				bool flag2 = table5.Range.Start < 2000 && (RegexPatterns.NationalHeader.IsMatch(text2) || RegexPatterns.PartyHeader.IsMatch(text2) || RegexPatterns.YouthUnionHeader.IsMatch(text2));
				if (flag2 && (reflowTables || signatureOnly))
				{
					continue;
				}
				bool flag3 = Regex.IsMatch(text2, "(^|[\\r\\v\\a])\\s*N[ơo]i\\s+nh[ậa]n\\s*:?", RegexOptions.IgnoreCase);
				if (!flag3 && !flag2)
				{
					continue;
				}
				try
				{
					if (!SignatureRebuilder.HasAtLeastTwoColumns(table5))
					{
						continue;
					}
				}
				catch
				{
					continue;
				}
				if ((!flag && HeaderRebuilder.IsHeaderTableCompliant(table5, profile.RulePack, profile)) || (!flag && SignatureRebuilder.IsSignatureTableCompliant(table5, profile.RulePack)))
				{
					continue;
				}
				list2.Add(table5);
				bool recipients2 = false;
				bool signer2 = false;
				foreach (Cell cell in table5.Range.Cells)
				{
					Parse(cell.Range, list, flag2, flag3, cell.ColumnIndex, ref recipients2, ref signer2);
				}
			}
			Table table4 = SignatureRebuilder.FindExistingSignatureTable(doc);
			if (table4 == null || !SignatureRebuilder.IsSignatureTableCompliant(table4, profile.RulePack))
			{
				bool flag4 = false;
				bool recipients3 = false;
				bool signer3 = false;
				int num2 = 0;
				int count = doc.Paragraphs.Count;
				foreach (Paragraph paragraph in doc.Paragraphs)
				{
					OperationProgress.Step();
					num2++;
					if (paragraph.Range.Tables.Count <= 0)
					{
						string text3 = paragraph.Range.Text.Trim();
						if (RegexPatterns.AppendixTitle.IsMatch(text3))
						{
							flag4 = (recipients3 = (signer3 = false));
						}
						if (!flag4 && (signatureOnly ? (num2 >= Math.Max(1, count - 12)) : (num2 > count / 2)) && (RegexPatterns.RecipientHeader.IsMatch(text3) || SignatureRebuilder.IsRecipientHeaderOnly(text3) || RegexPatterns.SignAuthority.IsMatch(text3) || RegexPatterns.IsStandaloneSignPosition(text3)))
						{
							flag4 = true;
						}
						if (flag4)
						{
							Parse(paragraph.Range, list, header: false, signature: true, 0, ref recipients3, ref signer3);
						}
					}
				}
			}
			foreach (Target item in list)
			{
				if ((scope != null && (item.Start < scope.Start || item.End > scope.End)) || !profile.ComponentStyles.TryGetValue(item.Role, out var value))
				{
					continue;
				}
				int start = item.Start;
				int end = item.End;
				object Start2 = item.Start;
				object End2 = item.End;
				Range range = doc.Range(ref Start2, ref End2);
				string text4 = range.Text ?? "";
				Range comObj = range.Paragraphs[1].Range;
				string text5 = (comObj.Text ?? "").TrimEnd('\r', '\n', '\a');
				string text6 = text5.Trim(' ', '\t', '\u00a0', '\u3000');
				bool flag5 = false;
				bool flag6 = false;
				if (text6 == text4.Trim() && (scope == null || comObj.End <= scope.End))
				{
					int start2 = ((!item.MixedParagraph && item.Role != SemanticRole.RecipientHeader && (scope == null || comObj.Start >= scope.Start)) ? comObj.Start : range.Start);
					range.SetRange(start2, comObj.End);
					flag5 = true;
					flag6 = text5 == text4 && text5.IndexOf('\t') < 0;
				}
				if (item.Role == SemanticRole.RecipientHeader)
				{
					try
					{
						comObj.ParagraphFormat.TabStops.ClearAll();
						comObj.Paragraphs[1].Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
					}
					catch
					{
					}
				}
				ComReleaser.Release(ref comObj);
				range.Font.Name = profile.Typography.FontName;
				range.Font.Size = value.SizePt;
				range.Font.Bold = (value.Bold ? (-1) : 0);
				range.Font.Italic = (value.Italic ? (-1) : 0);
				range.Font.ColorIndex = WdColorIndex.wdBlack;
				range.Font.Underline = WdUnderline.wdUnderlineNone;
				if (value.UnderlineRule == UnderlineRuleType.SolidFullWidth && item.Role != SemanticRole.Motto && item.Role != SemanticRole.PartyHeader)
				{
					if (flag5 && flag6)
					{
						range.Font.Underline = WdUnderline.wdUnderlineSingle;
					}
					else if (end > start)
					{
						object Start3 = start;
						object End3 = end;
						Range comObj2 = doc.Range(ref Start3, ref End3);
						comObj2.Font.Underline = WdUnderline.wdUnderlineSingle;
						ComReleaser.Release(ref comObj2);
					}
				}
				if (item.MixedParagraph)
				{
					continue;
				}
				ParagraphFormat paragraphFormat = range.ParagraphFormat;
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
				paragraphFormat.Alignment = ((value.Alignment == AlignmentType.Center) ? WdParagraphAlignment.wdAlignParagraphCenter : ((value.Alignment == AlignmentType.Right) ? WdParagraphAlignment.wdAlignParagraphRight : WdParagraphAlignment.wdAlignParagraphLeft));
				float num3 = (paragraphFormat.RightIndent = 0f);
				float leftIndent = num3;
				paragraphFormat.LeftIndent = leftIndent;
				if (value.FirstLineIndentPt.HasValue)
				{
					paragraphFormat.FirstLineIndent = value.FirstLineIndentPt.Value;
				}
				if (value.SpacingBeforePt.HasValue)
				{
					paragraphFormat.SpaceBefore = value.SpacingBeforePt.Value;
				}
				if (value.SpacingAfterPt.HasValue)
				{
					paragraphFormat.SpaceAfter = value.SpacingAfterPt.Value;
				}
				LineSpacingType? lineSpacingRule = value.LineSpacingRule;
				if (lineSpacingRule.GetValueOrDefault() == LineSpacingType.Single && lineSpacingRule.HasValue)
				{
					paragraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				}
				else
				{
					LineSpacingType? lineSpacingRule2 = value.LineSpacingRule;
					if (lineSpacingRule2 == LineSpacingType.Exactly && lineSpacingRule2.HasValue && value.LineSpacingValue.HasValue)
					{
						paragraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceExactly;
						paragraphFormat.LineSpacing = value.LineSpacingValue.Value;
					}
					else
					{
						LineSpacingType? lineSpacingRule3 = value.LineSpacingRule;
						if (lineSpacingRule3 == LineSpacingType.Multiple && lineSpacingRule3.HasValue && value.LineSpacingValue.HasValue)
						{
							paragraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceMultiple;
							paragraphFormat.LineSpacing = doc.Application.LinesToPoints(value.LineSpacingValue.Value);
						}
					}
				}
				paragraphFormat.KeepWithNext = 0;
				paragraphFormat.KeepTogether = 0;
				paragraphFormat.WidowControl = 0;
				try
				{
					paragraphFormat.PageBreakBefore = 0;
				}
				catch
				{
				}
			}
			foreach (Table item2 in list2)
			{
				if (reflowTables && (scope == null || (item2.Range.Start >= scope.Start && item2.Range.End <= scope.End)))
				{
					OperationProgress.Step();
					item2.Rows.SetLeftIndent(0f, WdRulerStyle.wdAdjustNone);
					item2.AutoFitBehavior(WdAutoFitBehavior.wdAutoFitWindow);
					item2.AllowAutoFit = false;
					item2.Rows.AllowBreakAcrossPages = 0;
					try
					{
						item2.Range.ParagraphFormat.WidowControl = 0;
						item2.Range.ParagraphFormat.KeepWithNext = 0;
						item2.Range.ParagraphFormat.KeepTogether = 0;
						item2.Range.ParagraphFormat.PageBreakBefore = 0;
					}
					catch
					{
					}
				}
			}
			if (doc.Content.Text != text)
			{
				throw new InvalidOperationException("Kiểm tra bảo toàn nội dung thất bại khi định dạng thành phần.");
			}
			return list.Count;
		}

		private static bool TryAlignStoryRange(Document doc, int sourceStart, int sourceEnd, ref int searchCursor, ref int shiftDelta, int rawTextOffset, string targetText, out int resolvedStart, out int resolvedEnd)
		{
			resolvedStart = sourceStart + rawTextOffset;
			resolvedEnd = resolvedStart + targetText.Length;
			if (doc == null || string.IsNullOrEmpty(targetText))
			{
				return false;
			}
			int length = targetText.Length;
			int num = sourceStart + rawTextOffset + shiftDelta;
			if (num >= searchCursor && num + length <= sourceEnd)
			{
				try
				{
					object Start = num;
					object End = num + 1;
					if (!string.IsNullOrEmpty(doc.Range(ref Start, ref End).Text))
					{
						object Start2 = num;
						object End2 = num + length;
						if (string.Equals(doc.Range(ref Start2, ref End2).Text, targetText, StringComparison.Ordinal))
						{
							resolvedStart = num;
							resolvedEnd = num + length;
							searchCursor = resolvedEnd;
							return true;
						}
					}
				}
				catch
				{
				}
			}
			int num2 = Math.Max(searchCursor, sourceStart + rawTextOffset - 4);
			int[] array = ((num2 <= searchCursor) ? new int[1] { searchCursor } : new int[2] { num2, searchCursor });
			for (int i = 0; i < array.Length; i++)
			{
				int num3 = array[i];
				try
				{
					while (num3 < sourceEnd)
					{
						int num4 = Math.Min(sourceEnd, num3 + Math.Max(256, length + 64));
						object Start3 = num3;
						object End3 = num4;
						int num5 = (doc.Range(ref Start3, ref End3).Text ?? "").IndexOf(targetText, StringComparison.Ordinal);
						if (num5 < 0)
						{
							if (num4 < sourceEnd)
							{
								int num6 = Math.Max(1, num4 - num3 - length - 8);
								num3 += num6;
								continue;
							}
							break;
						}
						int num7 = num3 + num5;
						if (num7 > num4)
						{
							num7 = num4;
						}
						if (num5 > 0)
						{
							try
							{
								object Start4 = num3;
								object End4 = Math.Min(sourceEnd, num3 + num5);
								string text = doc.Range(ref Start4, ref End4).Text ?? "";
								if (text.Length < num5)
								{
									num7 = num3 + num5 + (num5 - text.Length);
								}
								else if (text.Length > num5)
								{
									num7 = Math.Max(num3, num3 + num5 - (text.Length - num5));
								}
							}
							catch
							{
							}
						}
						int num8 = Math.Max(num3, num7 - 16);
						int num9 = Math.Min(sourceEnd, num7 + 128);
						for (int j = num8; j <= num9 && j < sourceEnd; j++)
						{
							object Start5 = j;
							object End5 = j + 1;
							string text2 = doc.Range(ref Start5, ref End5).Text;
							if (string.IsNullOrEmpty(text2) || text2[0] != targetText[0])
							{
								continue;
							}
							int k = Math.Min(sourceEnd, j + length);
							for (int num10 = Math.Min(sourceEnd, j + length + 16); k <= num10; k++)
							{
								object Start6 = j;
								object End6 = k;
								string text3 = doc.Range(ref Start6, ref End6).Text ?? "";
								if (string.Equals(text3, targetText, StringComparison.Ordinal))
								{
									resolvedStart = j;
									resolvedEnd = k;
									searchCursor = k;
									shiftDelta = j - (sourceStart + rawTextOffset);
									return true;
								}
								if (text3.Length >= length || !targetText.StartsWith(text3, StringComparison.Ordinal))
								{
									break;
								}
							}
						}
						num3 += Math.Max(1, num5 + 1);
					}
				}
				catch
				{
				}
			}
			return false;
		}

		private static void Parse(Range source, List<Target> plan, bool header, bool signature, int column, ref bool recipients, ref bool signer)
		{
			string input = source.Text ?? "";
			Document doc = null;
			int num = 0;
			int num2 = 0;
			try
			{
				doc = source.Document;
				num = source.Start;
				num2 = source.End;
			}
			catch
			{
			}
			int searchCursor = num;
			int shiftDelta = 0;
			List<Target> list = new List<Target>();
			foreach (Match item2 in Regex.Matches(input, "[^\\r\\n\\v\\a\\t]+"))
			{
				string text = item2.Value.Trim();
				if (text.Length == 0)
				{
					continue;
				}
				SemanticRole semanticRole = SemanticRole.Unknown;
				if (header)
				{
					if (RegexPatterns.NationalHeader.IsMatch(text))
					{
						semanticRole = SemanticRole.NationalHeader;
					}
					else if (RegexPatterns.PartyHeader.IsMatch(text) || RegexPatterns.YouthUnionHeader.IsMatch(text))
					{
						semanticRole = SemanticRole.PartyHeader;
					}
					else if (RegexPatterns.Motto.IsMatch(text))
					{
						semanticRole = SemanticRole.Motto;
					}
					else if (RegexPatterns.DocumentNumberGeneral.IsMatch(text))
					{
						semanticRole = SemanticRole.DocumentNumber;
					}
					else if (Date.IsMatch(text))
					{
						semanticRole = SemanticRole.DocumentDate;
					}
					else if (RegexPatterns.DispatchSubject.IsMatch(text))
					{
						semanticRole = SemanticRole.DispatchSubject;
					}
					else if (column != 2 && text.Length <= 160 && (Agency.IsMatch(text) || RegexPatterns.YouthUnionAgency.IsMatch(text) || (list.Count > 0 && HeaderRebuilder.IsSingleAgencySplitInTwo(list[list.Count - 1].Text, text))))
					{
						semanticRole = SemanticRole.IssuingAgency;
					}
				}
				else if (signature)
				{
					if (RegexPatterns.RecipientHeader.IsMatch(text) || SignatureRebuilder.IsRecipientHeaderOnly(text))
					{
						semanticRole = SemanticRole.RecipientHeader;
						recipients = true;
					}
					else if (RegexPatterns.IsStandaloneSignAuthority(text))
					{
						semanticRole = SemanticRole.SignAuthority;
						signer = true;
					}
					else if (RegexPatterns.IsStandaloneSignPosition(text))
					{
						semanticRole = SemanticRole.SignTitle;
						signer = true;
					}
					else if (recipients && text.StartsWith("-") && column != 2)
					{
						semanticRole = SemanticRole.RecipientItem;
					}
					else if (signer && column != 1 && text.Split(new char[1] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Length <= 7 && Name.IsMatch(text))
					{
						semanticRole = (RegexPatterns.IsStandaloneMilitaryRankName(text) ? SemanticRole.SignRankName : SemanticRole.SignerName);
					}
				}
				if (semanticRole != SemanticRole.Unknown)
				{
					int num3 = item2.Value.Length - item2.Value.TrimStart().Length;
					int length = text.Length;
					if (semanticRole == SemanticRole.RecipientHeader)
					{
						length = SignatureRebuilder.TrimTrailingRecipientDecorations(text).Length;
					}
					string targetText = ((length > 0 && length <= text.Length) ? text.Substring(0, length) : text);
					if (!TryAlignStoryRange(doc, num, num2, ref searchCursor, ref shiftDelta, item2.Index + num3, targetText, out var resolvedStart, out var resolvedEnd))
					{
						resolvedStart = num + item2.Index + num3;
						resolvedEnd = Math.Min(num2, resolvedStart + length);
					}
					Target item = new Target
					{
						Start = resolvedStart,
						End = resolvedEnd,
						Role = semanticRole,
						MixedParagraph = (column == 0),
						Text = text
					};
					plan.Add(item);
					if (semanticRole == SemanticRole.IssuingAgency)
					{
						list.Add(item);
					}
				}
			}
			int num4 = list.Count - 1;
			while (num4 > 0 && HeaderRebuilder.IsSingleAgencySplitInTwo(list[num4 - 1].Text, list[num4].Text))
			{
				num4--;
			}
			for (int i = 0; i < num4; i++)
			{
				list[i].Role = SemanticRole.SuperiorAgency;
			}
		}
	}
}
