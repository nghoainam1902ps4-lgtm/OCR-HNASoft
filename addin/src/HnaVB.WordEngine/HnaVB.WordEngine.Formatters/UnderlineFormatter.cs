using System;
using System.Collections.Generic;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Rules;
using HnaVB.WordEngine.Builders;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine.Formatters
{
	public static class UnderlineFormatter
	{
		private static readonly object _measureLock = new object();

		private static Bitmap _measureBitmap;

		private static Graphics _measureGraphics;

		private static readonly Dictionary<string, System.Drawing.Font> _fontCache = new Dictionary<string, System.Drawing.Font>(StringComparer.OrdinalIgnoreCase);

		public static void ApplyUnderlineRule(Paragraph p, UnderlineRuleType rule)
		{
			if (p == null)
			{
				return;
			}
			if (rule == UnderlineRuleType.None)
			{
				try
				{
					p.Range.Font.Underline = WdUnderline.wdUnderlineNone;
					p.Range.ParagraphFormat.Borders.Enable = 0;
					p.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
					return;
				}
				catch
				{
					return;
				}
			}
			Range comObj = null;
			try
			{
				comObj = p.Range;
				if (string.IsNullOrEmpty((comObj.Text != null) ? comObj.Text.Trim() : ""))
				{
					return;
				}
				switch (rule)
				{
				case UnderlineRuleType.SolidFullWidth:
					p.Range.Font.Underline = WdUnderline.wdUnderlineNone;
					if (p != null)
					{
						string text = (p.Range.Text ?? "").TrimEnd('\r', '\n', '\a');
						int i;
						for (i = 0; i < text.Length && char.IsWhiteSpace(text[i]); i++)
						{
						}
						int num = text.Length;
						while (num > i && (char.IsWhiteSpace(text[num - 1]) || text[num - 1] == '\u00a0' || text[num - 1] == '\u3000'))
						{
							num--;
						}
						if (num > i)
						{
							string text2 = text.Substring(i, num - i);
							if (SignatureRebuilder.IsRecipientHeaderOnly(text2))
							{
								try
								{
									p.Format.TabStops.ClearAll();
								}
								catch
								{
								}
								num = i + SignatureRebuilder.TrimTrailingRecipientDecorations(text2).Length;
							}
							if (i == 0 && num == text.Length && text.IndexOf('\t') < 0)
							{
								p.Range.Font.Underline = WdUnderline.wdUnderlineSingle;
							}
							else if (p.Range.Fields.Count == 0 && p.Range.InlineShapes.Count == 0)
							{
								Range duplicate = p.Range.Duplicate;
								try
								{
									duplicate.SetRange(p.Range.Start + i, p.Range.Start + num);
									duplicate.Font.Underline = WdUnderline.wdUnderlineSingle;
								}
								finally
								{
									try
									{
										Marshal.ReleaseComObject(duplicate);
									}
									catch
									{
									}
								}
							}
							else
							{
								p.Range.Font.Underline = WdUnderline.wdUnderlineSingle;
							}
						}
					}
					try
					{
						p.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						break;
					}
					catch
					{
						break;
					}
				case UnderlineRuleType.SolidOneThirdToHalf:
					UnderlineMiddleOneThirdToHalf(p);
					try
					{
						p.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						break;
					}
					catch
					{
						break;
					}
				case UnderlineRuleType.FiveDashes:
					EnsureFiveDashes(p);
					break;
				default:
					try
					{
						p.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						break;
					}
					catch
					{
						break;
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

		public static string CreateSolidSeparator(int targetCharCount = 7)
		{
			if (targetCharCount < 5)
			{
				targetCharCount = 5;
			}
			if (targetCharCount > 25)
			{
				targetCharCount = 25;
			}
			return new string('—', targetCharCount);
		}

		public static void UnderlineMiddleOneThirdToHalf(Paragraph p)
		{
			if (p == null)
			{
				return;
			}
			try
			{
				p.Range.Font.Underline = WdUnderline.wdUnderlineNone;
				try
				{
					p.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
				}
				catch
				{
				}
				string text = (p.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim();
				if (text.Length != 0)
				{
					string newText = CreateSolidSeparator(Math.Max(7, Math.Min(16, (int)Math.Round((double)text.Length * 0.35))));
					object Count = Missing.Value;
					Paragraph paragraph = p.Next(ref Count);
					if (paragraph != null && IsSeparator((paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim()))
					{
						SetParagraphTextSafe(paragraph, newText);
						paragraph = p.Next(ref Count) ?? paragraph;
						FormatSeparatorParagraph(paragraph);
					}
				}
			}
			catch
			{
			}
		}

		public static void EnsureSolidSeparator(Paragraph p, int charCount = 7)
		{
			if (p == null)
			{
				return;
			}
			try
			{
				p.Range.Font.Underline = WdUnderline.wdUnderlineNone;
				object Count = Missing.Value;
				Paragraph paragraph = p.Next(ref Count);
				string text = CreateSolidSeparator(charCount);
				if (paragraph != null && IsSeparator((paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim()))
				{
					SetParagraphTextSafe(paragraph, text);
					paragraph = p.Next(ref Count) ?? paragraph;
					FormatSeparatorParagraph(paragraph);
					return;
				}
				Range range = p.Range;
				object Direction = WdCollapseDirection.wdCollapseEnd;
				range.Collapse(ref Direction);
				range.Text = text + "\r";
				range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				range.ParagraphFormat.FirstLineIndent = 0f;
				range.ParagraphFormat.LeftIndent = 0f;
				range.ParagraphFormat.RightIndent = 0f;
				range.ParagraphFormat.SpaceBefore = 0f;
				range.ParagraphFormat.SpaceAfter = 2f;
				range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				range.Font.Name = "Times New Roman";
				range.Font.Size = 10f;
				range.Font.Bold = -1;
				range.Font.Italic = 0;
				range.Font.Underline = WdUnderline.wdUnderlineNone;
				try
				{
					range.ParagraphFormat.Borders.Enable = 0;
				}
				catch
				{
				}
			}
			catch
			{
			}
		}

		public static void SetParagraphTextSafe(Paragraph p, string newText)
		{
			if (p == null)
			{
				return;
			}
			string text = p.Range.Text ?? "";
			string text2 = (newText ?? "").TrimEnd('\r', '\n', '\a');
			if (string.Equals(text.TrimEnd('\r', '\a'), text2, StringComparison.Ordinal))
			{
				return;
			}
			int start = p.Range.Start;
			int end = p.Range.End;
			int num = (text.EndsWith("\r\a", StringComparison.Ordinal) ? 2 : (text.EndsWith("\r", StringComparison.Ordinal) ? 1 : 0));
			if (num > 0)
			{
				int num2 = Math.Max(start, end - num);
				Document document = p.Range.Document;
				if (document != null)
				{
					object Start = start;
					object End = num2;
					document.Range(ref Start, ref End).Text = text2;
					return;
				}
			}
			bool flag = text.EndsWith("\r\a", StringComparison.Ordinal);
			p.Range.Text = (flag ? text2 : (text2 + "\r"));
		}

		private static bool IsSeparator(string text)
		{
			if (string.IsNullOrWhiteSpace(text))
			{
				return false;
			}
			if (text.Replace("-", "").Replace("_", "").Replace("=", "")
				.Replace("*", "")
				.Replace("–", "")
				.Replace("—", "")
				.Replace("―", "")
				.Replace("─", "")
				.Replace("~", "")
				.Replace("\u00a0", "")
				.Replace(" ", "")
				.Length == 0)
			{
				return text.Length >= 2;
			}
			return false;
		}

		private static void FormatSeparatorParagraph(Paragraph p)
		{
			try
			{
				p.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				p.Range.ParagraphFormat.FirstLineIndent = 0f;
				p.Range.ParagraphFormat.LeftIndent = 0f;
				p.Range.ParagraphFormat.RightIndent = 0f;
				p.Range.ParagraphFormat.SpaceBefore = 0f;
				p.Range.ParagraphFormat.SpaceAfter = 2f;
				p.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				p.Range.Font.Name = "Times New Roman";
				p.Range.Font.Size = 10f;
				p.Range.Font.Bold = -1;
				p.Range.Font.Italic = 0;
				p.Range.Font.Underline = WdUnderline.wdUnderlineNone;
				try
				{
					p.Range.ParagraphFormat.Borders.Enable = 0;
				}
				catch
				{
				}
				foreach (Border border in p.Borders)
				{
					try
					{
						border.LineStyle = WdLineStyle.wdLineStyleNone;
					}
					catch
					{
					}
				}
			}
			catch
			{
			}
		}

		private static void EnsureFiveDashes(Paragraph p)
		{
			try
			{
				object Count = Missing.Value;
				Paragraph paragraph = p.Next(ref Count);
				if (paragraph == null)
				{
					return;
				}
				string text = (paragraph.Range.Text ?? "").Trim();
				if (IsSeparator(text) || text.Contains("- - - - -") || text.Contains("-----"))
				{
					return;
				}
				Paragraph paragraph2 = paragraph.Next(ref Count);
				if (paragraph2 != null)
				{
					string text2 = (paragraph2.Range.Text ?? "").Trim();
					if (IsSeparator(text2) || text2.Contains("- - - - -") || text2.Contains("-----"))
					{
						return;
					}
				}
				string text3 = text.ToUpperInvariant();
				if (text3.StartsWith("I.") || text3.StartsWith("1.") || text3.StartsWith("CĂN CỨ") || text3.StartsWith("CAN CU") || text3.StartsWith("ĐIỀU") || text3.StartsWith("DIEU"))
				{
					Range range = p.Range;
					object Direction = WdCollapseDirection.wdCollapseEnd;
					range.Collapse(ref Direction);
					range.Text = "-----\r";
					range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					range.ParagraphFormat.FirstLineIndent = 0f;
					range.ParagraphFormat.SpaceBefore = 2f;
					range.ParagraphFormat.SpaceAfter = 6f;
					range.Font.Name = "Times New Roman";
					range.Font.Size = 14f;
					range.Font.Bold = -1;
					range.Font.Underline = WdUnderline.wdUnderlineNone;
				}
			}
			catch
			{
			}
		}

		private static void DisableShapeEffects(Shape shape)
		{
			if (shape == null)
			{
				return;
			}
			try
			{
				((dynamic)shape).Shadow.Visible = 0;
			}
			catch
			{
			}
		}

		internal static bool IsHorizontalRuleShape(Shape shape)
		{
			if (shape == null)
			{
				return false;
			}
			try
			{
				int num = (int)((dynamic)shape).Type;
				float num2 = Math.Abs(shape.Height);
				float width = shape.Width;
				if (num == 9 || num == 5)
				{
					return num2 <= 6f && width >= 15f;
				}
				try
				{
					if ((int)((dynamic)shape).Connector != 0 && num2 <= 6f && width >= 15f)
					{
						return true;
					}
				}
				catch
				{
				}
				if (num == 1 && num2 <= 6f && width >= 15f)
				{
					try
					{
						if ((int)((dynamic)shape).AutoShapeType == 1 && (shape.TextFrame == null || shape.TextFrame.HasText == 0))
						{
							return true;
						}
					}
					catch
					{
					}
				}
			}
			catch
			{
			}
			return false;
		}

		public static void DeleteHeaderHorizontalLineShapes(Document doc, Range scopeRange = null)
		{
			if (doc == null)
			{
				return;
			}
			try
			{
				if (scopeRange != null && scopeRange.InlineShapes != null && scopeRange.InlineShapes.Count > 0)
				{
					for (int num = scopeRange.InlineShapes.Count; num >= 1; num--)
					{
						try
						{
							InlineShape inlineShape = scopeRange.InlineShapes[num];
							if (inlineShape.Type == WdInlineShapeType.wdInlineShapeHorizontalLine || inlineShape.Height <= 4f)
							{
								inlineShape.Delete();
							}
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
			try
			{
				bool flag = false;
				int num2 = 0;
				int num3 = 0;
				if (scopeRange != null)
				{
					try
					{
						flag = scopeRange.Cells != null && scopeRange.Cells.Count == 1;
					}
					catch
					{
					}
					num2 = (flag ? scopeRange.Start : Math.Max(0, scopeRange.Start - 15));
					num3 = (flag ? scopeRange.End : (scopeRange.End + 80));
				}
				for (int num4 = doc.Shapes.Count; num4 >= 1; num4--)
				{
					try
					{
						Shapes shapes = doc.Shapes;
						object Index = num4;
						Shape shape = shapes[ref Index];
						string text = shape.Name ?? "";
						bool flag2 = HnaVB.WordEngine.Interop.DocMark.Is(text, "HNA_Motto_Line") || HnaVB.WordEngine.Interop.DocMark.Is(text, "HNA_Party_Line") || HnaVB.WordEngine.Interop.DocMark.Is(text, "HNA_Agency_Line");
						if (scopeRange == null)
						{
							if (flag2)
							{
								shape.Delete();
							}
						}
						else
						{
							Range range = null;
							int num5 = -1;
							try
							{
								range = shape.Anchor;
								num5 = range.Start;
							}
							catch
							{
							}
							bool flag3 = num5 >= num2 && num5 < num3;
							if (flag3 && num5 >= scopeRange.End)
							{
								try
								{
									if (range != null && range.Tables.Count > 0)
									{
										flag3 = false;
									}
								}
								catch
								{
								}
							}
							if (flag3 && (flag2 || IsHorizontalRuleShape(shape)))
							{
								shape.Delete();
							}
						}
					}
					catch
					{
					}
				}
			}
			catch
			{
			}
		}

		public static void DeleteHeaderShapeLines(Document doc)
		{
			DeleteHeaderHorizontalLineShapes(doc);
		}

		private static void NormalizeHeaderParagraphTextSafe(Paragraph paragraph, string cleanText, float fontSize)
		{
			string text = paragraph.Range.Text ?? "";
			if (text.TrimEnd('\r', '\n', '\a') != cleanText)
			{
				try
				{
					string name = paragraph.Range.Font.Name;
					int bold = paragraph.Range.Font.Bold;
					int italic = paragraph.Range.Font.Italic;
					int num = 100;
					try
					{
						num = paragraph.Range.Font.Scaling;
					}
					catch
					{
					}
					bool flag = text.EndsWith("\a");
					paragraph.Range.Text = (flag ? cleanText : (cleanText + "\r"));
					paragraph.Range.Font.Size = fontSize;
					if (!string.IsNullOrEmpty(name))
					{
						paragraph.Range.Font.Name = name;
					}
					if (bold != 9999999)
					{
						paragraph.Range.Font.Bold = bold;
					}
					if (italic != 9999999)
					{
						paragraph.Range.Font.Italic = italic;
					}
					if (num != 100 && num > 0 && num <= 500)
					{
						try
						{
							paragraph.Range.Font.Scaling = num;
						}
						catch
						{
						}
					}
				}
				catch
				{
				}
			}
			try
			{
				paragraph.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				paragraph.Format.FirstLineIndent = 0f;
				paragraph.Format.LeftIndent = 0f;
				paragraph.Format.RightIndent = 0f;
				paragraph.Format.SpaceBeforeAuto = 0;
				paragraph.Format.SpaceBefore = 0f;
				paragraph.Range.Font.Underline = WdUnderline.wdUnderlineNone;
			}
			catch
			{
			}
		}

		private static float ReadSafeCellContentWidth(Cell cell, float fallbackColWidth)
		{
			float num = fallbackColWidth;
			try
			{
				float num2 = cell.Width - cell.LeftPadding - cell.RightPadding;
				if (num2 > 10f && num2 < 2000f)
				{
					num = num2;
				}
			}
			catch
			{
			}
			if (num <= 0f)
			{
				num = Math.Max(40f, fallbackColWidth - 10.8f);
			}
			return num;
		}

		private static float ReadSafeFontSize(Range rng, float fallbackSize)
		{
			try
			{
				float size = rng.Font.Size;
				if (size > 0f && size <= 200f)
				{
					return size;
				}
			}
			catch
			{
			}
			return fallbackSize;
		}

		private static void EnsurePartyHeaderLine(Document document, Table tbl, float col2Width, bool halfWidth = false)
		{
			Cell cell = tbl.Cell(1, 2);
			Paragraph paragraph = null;
			for (int i = 1; i <= cell.Range.Paragraphs.Count; i++)
			{
				Paragraph paragraph2 = cell.Range.Paragraphs[i];
				string text = (paragraph2.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim();
				if (text.Contains("ĐẢNG CỘNG SẢN") || text.Contains("DANG CONG SAN") || RegexPatterns.YouthUnionHeader.IsMatch(text) || i == 1)
				{
					paragraph = paragraph2;
					break;
				}
			}
			if (paragraph == null)
			{
				return;
			}
			string text2 = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
				.Trim();
			if (string.IsNullOrEmpty(text2))
			{
				return;
			}
			float num = ReadSafeFontSize(paragraph.Range, 15f);
			NormalizeHeaderParagraphTextSafe(paragraph, text2, num);
			float num2 = ReadSafeCellContentWidth(cell, col2Width);
			string familyName = "Times New Roman";
			bool bold = true;
			bool italic = false;
			float num3 = 1f;
			try
			{
				Microsoft.Office.Interop.Word.Font font = paragraph.Range.Font;
				if (!string.IsNullOrEmpty(font.Name))
				{
					familyName = font.Name;
				}
				if (font.Bold == 0)
				{
					bold = false;
				}
				if (font.Italic != 0 && font.Italic != 9999999)
				{
					italic = true;
				}
				int num4 = 100;
				try
				{
					num4 = font.Scaling;
				}
				catch
				{
				}
				if (num4 > 0 && num4 <= 500 && num4 != 100)
				{
					num3 = (float)num4 / 100f;
				}
			}
			catch
			{
			}
			float lastLineWidth;
			int num5 = CountParagraphLinesInternal(paragraph, num2, out lastLineWidth);
			string[] array = text2.Split(new char[2] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
			string text3 = ((array.Length != 0) ? array[0].Trim() : text2);
			float num6 = ((num5 > 1 && lastLineWidth > 0f) ? lastLineWidth : (MeasureTextWidthPtFast(text3, familyName, num, bold, italic) * num3));
			if (halfWidth)
			{
				num6 = Math.Max(25f, (float)Math.Round(num6 * 0.45f));
			}
			if (num6 > num2 - 4f)
			{
				num6 = num2 - 4f;
			}
			float left = 0f;
			float right = num6;
			float baseOffset = num * 0.17f + 0.5f;
			AddOrUpdateParagraphUnderline(document, paragraph, "HNA_Party_Line", left, right, baseOffset, num2, num, num5);
		}

		private static void EnsureMottoHeaderLine(Document document, Table tbl, float col2Width, bool halfWidth = false)
		{
			Cell cell = tbl.Cell(1, 2);
			Paragraph paragraph = null;
			for (int i = 1; i <= cell.Range.Paragraphs.Count; i++)
			{
				Paragraph paragraph2 = cell.Range.Paragraphs[i];
				string text = (paragraph2.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim();
				if (text.Contains("Độc lập") || text.Contains("Doc lap") || (i == 2 && cell.Range.Paragraphs.Count >= 2))
				{
					paragraph = paragraph2;
					break;
				}
			}
			if (paragraph == null)
			{
				return;
			}
			string text2 = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
				.Trim();
			if (!string.IsNullOrEmpty(text2) && !HeaderRebuilder.IsAsteriskLine(text2))
			{
				float num = ReadSafeFontSize(paragraph.Range, 13f);
				NormalizeHeaderParagraphTextSafe(paragraph, text2, num);
				float num2 = ReadSafeCellContentWidth(cell, col2Width);
				float num3 = MeasureTextWidthPtFast(text2, "Times New Roman", num, bold: true, italic: false) + 3f;
				if (halfWidth)
				{
					num3 = Math.Max(25f, (float)Math.Round(num3 * 0.45f));
				}
				int knownLines = CountParagraphLinesInternal(paragraph, num2);
				if (num3 > num2 - 4f)
				{
					num3 = num2 - 4f;
				}
				float left = 0f;
				float right = num3;
				float baseOffset = Math.Max(num - 13f, 0f) * 1.15f + 2.4f;
				AddOrUpdateParagraphUnderline(document, paragraph, "HNA_Motto_Line", left, right, baseOffset, num2, num, knownLines);
			}
		}

		public static void EnsureHeaderRightCellLines(Table tbl, RulePackType rulePack, ProfileModel profile = null)
		{
			if (tbl == null)
			{
				return;
			}
			try
			{
				Document document = tbl.Range.Document;
				if (document == null)
				{
					return;
				}
				Cell cell = tbl.Cell(1, 2);
				float col2Width = 260f;
				try
				{
					if (cell.Width > 10f && cell.Width < 2000f)
					{
						col2Width = cell.Width;
					}
				}
				catch
				{
				}
				DeleteHeaderHorizontalLineShapes(document, cell.Range);
				DeleteNamedShapeSafe(document, "HNA_Motto_Line");
				DeleteNamedShapeSafe(document, "HNA_Party_Line");
				RulePackConfig rulePackConfig = profile?.CustomConfig;
				string a = rulePackConfig?.RightHeaderLineStyle;
				if (string.Equals(a, "None", StringComparison.OrdinalIgnoreCase) || string.Equals(a, "Asterisk", StringComparison.OrdinalIgnoreCase) || string.Equals(a, "ThreeAsterisks", StringComparison.OrdinalIgnoreCase))
				{
					return;
				}
				bool halfWidth = string.Equals(a, "HalfWidth", StringComparison.OrdinalIgnoreCase);
				bool num;
				if (rulePackConfig == null)
				{
					num = !RulePackTraits.UsesOrganizationHeader(rulePack);
				}
				else
				{
					if (!rulePackConfig.HasTieuNgu)
					{
						goto IL_00f2;
					}
					num = !string.IsNullOrWhiteSpace(rulePackConfig.TieuNguText);
				}
				if (num)
				{
					EnsureMottoHeaderLine(document, tbl, col2Width, halfWidth);
					return;
				}
				goto IL_00f2;
				IL_00f2:
				EnsurePartyHeaderLine(document, tbl, col2Width, halfWidth);
			}
			catch
			{
			}
		}

		public static void EnsureHeaderShapeLines(Table tbl, RulePackType rulePack, float col1Width, float col2Width, ProfileModel profile = null)
		{
			if (tbl == null)
			{
				return;
			}
			try
			{
				Document document = tbl.Range.Document;
				if (document == null)
				{
					return;
				}
				try
				{
					DeleteHeaderHorizontalLineShapes(document, tbl.Range);
					DeleteNamedShapeSafe(document, "HNA_Motto_Line");
					DeleteNamedShapeSafe(document, "HNA_Party_Line");
					DeleteNamedShapeSafe(document, "HNA_Agency_Line");
					RulePackConfig rulePackConfig = profile?.CustomConfig;
					string a = rulePackConfig?.RightHeaderLineStyle;
					bool num = !string.Equals(a, "None", StringComparison.OrdinalIgnoreCase) && !string.Equals(a, "Asterisk", StringComparison.OrdinalIgnoreCase) && !string.Equals(a, "ThreeAsterisks", StringComparison.OrdinalIgnoreCase);
					bool halfWidth = string.Equals(a, "HalfWidth", StringComparison.OrdinalIgnoreCase);
					bool flag = ((rulePackConfig == null) ? (!RulePackTraits.UsesOrganizationHeader(rulePack)) : (rulePackConfig.HasTieuNgu && !string.IsNullOrWhiteSpace(rulePackConfig.TieuNguText)));
					if (num)
					{
						if (!flag)
						{
							EnsurePartyHeaderLine(document, tbl, col2Width, halfWidth);
						}
						else
						{
							EnsureMottoHeaderLine(document, tbl, col2Width, halfWidth);
						}
					}
					string a2 = ((rulePackConfig != null && !string.IsNullOrWhiteSpace(rulePackConfig.AgencySeparatorStyle)) ? rulePackConfig.AgencySeparatorStyle.Trim() : (RulePackTraits.UsesOrganizationHeader(rulePack) ? "Asterisk" : "SolidLine"));
					if (!string.Equals(a2, "SolidLine", StringComparison.OrdinalIgnoreCase) && !string.Equals(a2, "FullLine", StringComparison.OrdinalIgnoreCase))
					{
						return;
					}
					bool flag2 = string.Equals(a2, "FullLine", StringComparison.OrdinalIgnoreCase);
					try
					{
						Cell cell = tbl.Cell(1, 1);
						float num2 = ReadSafeCellContentWidth(cell, col1Width);
						Paragraph paragraph = null;
						string text = "";
						string text2 = "";
						for (int num3 = cell.Range.Paragraphs.Count; num3 >= 1; num3--)
						{
							Paragraph paragraph2 = cell.Range.Paragraphs[num3];
							string text3 = paragraph2.Range.Text ?? "";
							string text4 = text3.Replace("\r", "").Replace("\n", "").Replace("\a", "")
								.Trim();
							if (!string.IsNullOrEmpty(text4) && !HeaderRebuilder.IsSeparatorLine(text4) && !HeaderRebuilder.IsAsteriskLine(text4) && !HeaderRebuilder.IsDocNumberLine(text4))
							{
								paragraph = paragraph2;
								text = text3;
								text2 = text4;
								break;
							}
						}
						if (paragraph == null || string.IsNullOrEmpty(text2) || HeaderRebuilder.IsSeparatorLine(text2))
						{
							return;
						}
						float num4 = ReadSafeFontSize(paragraph.Range, 13f);
						if (text.TrimEnd('\r', '\n', '\a') != text2)
						{
							try
							{
								string name = paragraph.Range.Font.Name;
								int bold = paragraph.Range.Font.Bold;
								int italic = paragraph.Range.Font.Italic;
								int num5 = 100;
								try
								{
									num5 = paragraph.Range.Font.Scaling;
								}
								catch
								{
								}
								bool flag3 = text.EndsWith("\a");
								paragraph.Range.Text = (flag3 ? text2 : (text2 + "\r"));
								paragraph.Range.Font.Size = num4;
								if (!string.IsNullOrEmpty(name))
								{
									paragraph.Range.Font.Name = name;
								}
								if (bold != 9999999)
								{
									paragraph.Range.Font.Bold = bold;
								}
								if (italic != 9999999)
								{
									paragraph.Range.Font.Italic = italic;
								}
								if (num5 != 100 && num5 > 0 && num5 <= 500)
								{
									try
									{
										paragraph.Range.Font.Scaling = num5;
									}
									catch
									{
									}
								}
								paragraph.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
							}
							catch
							{
							}
						}
						float lastLineWidth;
						int num6 = CountParagraphLinesInternal(paragraph, num2, out lastLineWidth);
						float num7 = MeasureTextWidthPtFast(text2.ToUpperInvariant(), "Times New Roman", num4, bold: true, italic: false);
						float num8 = ((lastLineWidth > 0f) ? lastLineWidth : num7);
						if (num8 <= 0f)
						{
							num8 = 100f;
						}
						float num9 = (flag2 ? num8 : ((float)Math.Round(num8 * 0.45f)));
						if (!flag2 && num6 > 1 && num7 > 0f)
						{
							num9 = Math.Max(num9, (float)Math.Round(Math.Min(lastLineWidth, num7 * 0.35f)));
						}
						if (num9 < 25f)
						{
							num9 = 25f;
						}
						if (num9 > num2 - 4f)
						{
							num9 = num2 - 4f;
						}
						float left = 0f;
						float right = num9;
						float baseOffset = Math.Max(num4 - 13f, 0f) * 1.15f + 2.4f;
						AddOrUpdateParagraphUnderline(document, paragraph, "HNA_Agency_Line", left, right, baseOffset, num2, num4, num6);
					}
					catch
					{
					}
				}
				catch
				{
				}
			}
			catch
			{
			}
		}

		private static void DeleteNamedShapeSafe(Document doc, string shapeName)
		{
			if (doc == null || string.IsNullOrEmpty(shapeName))
			{
				return;
			}
			try
			{
				for (int num = doc.Shapes.Count; num >= 1; num--)
				{
					try
					{
						Shapes shapes = doc.Shapes;
						object Index = num;
						Shape shape = shapes[ref Index];
						if (HnaVB.WordEngine.Interop.DocMark.Is(shape.Name, shapeName))
						{
							shape.Delete();
						}
					}
					catch
					{
					}
				}
			}
			catch
			{
			}
		}

		private static Shape FindNamedShapeSafe(Document doc, string shapeName)
		{
			if (doc == null || string.IsNullOrEmpty(shapeName))
			{
				return null;
			}
			try
			{
				for (int num = doc.Shapes.Count; num >= 1; num--)
				{
					try
					{
						Shapes shapes = doc.Shapes;
						object Index = num;
						Shape shape = shapes[ref Index];
						if (HnaVB.WordEngine.Interop.DocMark.Is(shape.Name, shapeName))
						{
							return shape;
						}
					}
					catch
					{
					}
				}
			}
			catch
			{
			}
			return null;
		}

		public static void EnsurePersonalMottoShapeLine(Document doc, Paragraph pMotto)
		{
			if (doc == null || pMotto == null)
			{
				return;
			}
			try
			{
				try
				{
					object Start = Math.Max(0, pMotto.Range.Start - 50);
					object End = Math.Min(doc.Content.End, pMotto.Range.End + 80);
					Range comObj = doc.Range(ref Start, ref End);
					DeleteHeaderHorizontalLineShapes(doc, comObj);
					ComReleaser.Release(ref comObj);
				}
				catch
				{
				}
				pMotto.Range.Font.Underline = WdUnderline.wdUnderlineNone;
				pMotto.Range.Underline = WdUnderline.wdUnderlineNone;
				try
				{
					pMotto.Range.ParagraphFormat.Borders.Enable = 0;
					pMotto.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
					pMotto.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
					pMotto.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
				}
				catch
				{
				}
				string text = (pMotto.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim();
				if (!string.IsNullOrEmpty(text))
				{
					float num = MeasureTextWidthPt(text, pMotto.Range.Font) + 3f;
					float num2 = 595.3f;
					float num3 = 85.05f;
					float num4 = 56.7f;
					try
					{
						num2 = doc.PageSetup.PageWidth;
						num3 = doc.PageSetup.LeftMargin;
						num4 = doc.PageSetup.RightMargin;
					}
					catch
					{
					}
					float num5 = num2 - num3 - num4;
					float num6 = num3 + num5 / 2f;
					float left = num6 - num / 2f;
					float right = num6 + num / 2f;
					float baseOffset = Math.Max(ReadSafeFontSize(pMotto.Range, 13f) - 13f, 0f) * 1.15f + 2.4f;
					AddOrUpdateParagraphUnderline(doc, pMotto, "HNA_Motto_Line", left, right, baseOffset);
				}
			}
			catch
			{
			}
		}

		private static int CountParagraphLinesInternal(Paragraph p, float cellContentWidth)
		{
			float lastLineWidth;
			return CountParagraphLinesInternal(p, cellContentWidth, out lastLineWidth);
		}

		private static int CountParagraphLinesInternal(Paragraph p, float cellContentWidth, out float lastLineWidth)
		{
			lastLineWidth = 0f;
			if (p == null)
			{
				return 1;
			}
			string text = (p.Range.Text ?? "").TrimEnd('\r', '\n', '\a', '\v').Trim();
			if (string.IsNullOrEmpty(text))
			{
				return 1;
			}
			float emSize = 13f;
			string familyName = "Times New Roman";
			bool bold = false;
			bool italic = false;
			float num = 1f;
			try
			{
				Microsoft.Office.Interop.Word.Font font = p.Range.Font;
				if (font != null)
				{
					if (font.Size > 0f && font.Size <= 200f)
					{
						emSize = font.Size;
					}
					if (!string.IsNullOrEmpty(font.Name))
					{
						familyName = font.Name;
					}
					bold = font.Bold != 0 && font.Bold != 9999999;
					italic = font.Italic != 0 && font.Italic != 9999999;
					if (font.AllCaps != 0 && font.AllCaps != 9999999)
					{
						text = text.ToUpperInvariant();
					}
					int num2 = 100;
					try
					{
						num2 = font.Scaling;
					}
					catch
					{
					}
					if (num2 > 0 && num2 <= 500 && num2 != 100)
					{
						num = (float)num2 / 100f;
					}
				}
			}
			catch
			{
			}
			float num3 = cellContentWidth;
			if (num3 <= 0f)
			{
				try
				{
					if (p.Range.Cells.Count > 0)
					{
						Cell cell = p.Range.Cells[1];
						num3 = cell.Width - cell.LeftPadding - cell.RightPadding;
					}
				}
				catch
				{
				}
			}
			if (num3 <= 0f)
			{
				num3 = 150f;
			}
			float num4 = Math.Max(40f, num3 * 0.98f);
			float num5 = MeasureTextWidthPtFast(text, familyName, emSize, bold, italic) * num;
			if (text.IndexOf('\r') < 0 && text.IndexOf('\n') < 0 && text.IndexOf('\v') < 0 && num5 <= num4)
			{
				lastLineWidth = num5;
				return 1;
			}
			string[] array = text.Split(new char[3] { '\r', '\n', '\v' }, StringSplitOptions.RemoveEmptyEntries);
			int num6 = 0;
			string text2 = "";
			string[] array2 = array;
			for (int i = 0; i < array2.Length; i++)
			{
				string text3 = array2[i].Trim();
				if (string.IsNullOrEmpty(text3))
				{
					continue;
				}
				if (MeasureTextWidthPtFast(text3, familyName, emSize, bold, italic) * num <= num4)
				{
					num6++;
					text2 = text3;
					continue;
				}
				string text4 = "";
				string[] array3 = text3.Split(new char[2] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
				foreach (string text5 in array3)
				{
					string text6 = ((text4.Length == 0) ? text5 : (text4 + " " + text5));
					if (text4.Length > 0 && MeasureTextWidthPtFast(text6, familyName, emSize, bold, italic) * num > num4)
					{
						num6++;
						text4 = text5;
					}
					else
					{
						text4 = text6;
					}
				}
				if (text4.Length > 0)
				{
					num6++;
					text2 = text4;
				}
			}
			if (!string.IsNullOrEmpty(text2))
			{
				lastLineWidth = MeasureTextWidthPtFast(text2, familyName, emSize, bold, italic) * num;
			}
			else
			{
				lastLineWidth = num5;
			}
			return Math.Max(1, num6);
		}

		private static Shape AddOrUpdateParagraphUnderline(Document doc, Paragraph paragraph, string shapeName, float left, float right, float baseOffset = 0f, float knownCellWidthPt = 0f, float knownFontSizePt = 0f, int knownLines = 0)
		{
			Shape shape = FindNamedShapeSafe(doc, shapeName);
			float num = ((knownFontSizePt > 0f) ? knownFontSizePt : 14f);
			if (knownFontSizePt <= 0f)
			{
				try
				{
					float size = paragraph.Range.Font.Size;
					if (size > 0f && size <= 200f)
					{
						num = size;
					}
				}
				catch
				{
				}
			}
			bool flag = knownCellWidthPt > 0f;
			float num2 = knownCellWidthPt;
			int num3 = ((knownLines <= 0) ? 1 : knownLines);
			if (knownLines <= 0)
			{
				if (!flag)
				{
					try
					{
						flag = paragraph.Range.Tables.Count > 0;
					}
					catch
					{
					}
				}
				if (flag)
				{
					try
					{
						if (num2 <= 0f)
						{
							Cell cell = paragraph.Range.Cells[1];
							num2 = cell.Width - cell.LeftPadding - cell.RightPadding;
						}
						num3 = CountParagraphLinesInternal(paragraph, num2);
					}
					catch
					{
						num3 = 1;
					}
				}
				else
				{
					try
					{
						num3 = Math.Max(1, paragraph.Range.ComputeStatistics(WdStatistic.wdStatisticLines));
					}
					catch
					{
						num3 = 1;
					}
				}
			}
			float num4 = num * 1.15f;
			if (knownCellWidthPt <= 0f)
			{
				try
				{
					ParagraphFormat format = paragraph.Format;
					if (format.LineSpacingRule == WdLineSpacing.wdLineSpaceExactly || format.LineSpacingRule == WdLineSpacing.wdLineSpaceAtLeast)
					{
						num4 = Math.Max(num4, format.LineSpacing);
					}
					else if (format.LineSpacingRule == WdLineSpacing.wdLineSpaceDouble)
					{
						num4 *= 2f;
					}
					else if (format.LineSpacingRule == WdLineSpacing.wdLineSpace1pt5)
					{
						num4 *= 1.5f;
					}
					else if (format.LineSpacingRule == WdLineSpacing.wdLineSpaceMultiple)
					{
						num4 *= Math.Max(1f, format.LineSpacing / 12f);
					}
				}
				catch
				{
				}
			}
			float num5 = right - left;
			float num6 = left;
			float num14;
			if (flag)
			{
				float num7 = num2;
				float num8 = 0f;
				float num9 = 0f;
				float num10 = 0f;
				try
				{
					float leftIndent = paragraph.Format.LeftIndent;
					float firstLineIndent = paragraph.Format.FirstLineIndent;
					float rightIndent = paragraph.Format.RightIndent;
					if (leftIndent >= -500f && leftIndent <= 500f)
					{
						num8 = leftIndent;
					}
					if (firstLineIndent >= -500f && firstLineIndent <= 500f)
					{
						num9 = firstLineIndent;
					}
					if (rightIndent >= -500f && rightIndent <= 500f)
					{
						num10 = rightIndent;
					}
				}
				catch
				{
				}
				float num11 = num8 + ((num3 <= 1) ? num9 : 0f);
				float num12 = num7 - num10;
				float num13 = ((num12 > num11 + 10f) ? (num12 - num11) : num7);
				num5 = Math.Min(num5, num13);
				num6 = num11 + Math.Max(0f, (num13 - num5) / 2f);
				num14 = (float)(num3 - 1) * num4 + num + baseOffset;
			}
			else
			{
				num14 = paragraph.Format.SpaceBefore + (float)(num3 - 1) * num4 + num + baseOffset;
			}
			if (shape != null)
			{
				bool flag2 = false;
				try
				{
					int start = shape.Anchor.Start;
					if (start >= paragraph.Range.Start && start <= paragraph.Range.End)
					{
						flag2 = true;
					}
				}
				catch
				{
				}
				if (flag2)
				{
					try
					{
						WdRelativeHorizontalPosition wdRelativeHorizontalPosition = ((!flag) ? WdRelativeHorizontalPosition.wdRelativeHorizontalPositionPage : WdRelativeHorizontalPosition.wdRelativeHorizontalPositionColumn);
						if (shape.RelativeHorizontalPosition != wdRelativeHorizontalPosition)
						{
							shape.RelativeHorizontalPosition = wdRelativeHorizontalPosition;
						}
						if (shape.RelativeVerticalPosition != WdRelativeVerticalPosition.wdRelativeVerticalPositionParagraph)
						{
							shape.RelativeVerticalPosition = WdRelativeVerticalPosition.wdRelativeVerticalPositionParagraph;
						}
						if (Math.Abs(shape.Height) > 0.1f)
						{
							shape.Height = 0f;
						}
						if (Math.Abs(shape.Left - num6) > 0.25f)
						{
							shape.Left = num6;
						}
						float num15 = num14 + ComputeAnchorVerticalDeltaPt(paragraph, shape, flag, num2);
						if (Math.Abs(shape.Top - num15) > 0.25f)
						{
							shape.Top = num15;
						}
						if (Math.Abs(shape.Width - num5) > 0.25f)
						{
							shape.Width = num5;
						}
						return shape;
					}
					catch
					{
					}
				}
				try
				{
					shape.Delete();
				}
				catch
				{
				}
			}
			Range duplicate = paragraph.Range.Duplicate;
			object Direction = WdCollapseDirection.wdCollapseStart;
			duplicate.Collapse(ref Direction);
			object Anchor = duplicate;
			Shape shape2 = doc.Shapes.AddLine(0f, 0f, num5, 0f, ref Anchor);
			shape2.WrapFormat.Type = WdWrapType.wdWrapBehind;
			shape2.RelativeHorizontalPosition = ((!flag) ? WdRelativeHorizontalPosition.wdRelativeHorizontalPositionPage : WdRelativeHorizontalPosition.wdRelativeHorizontalPositionColumn);
			shape2.RelativeVerticalPosition = WdRelativeVerticalPosition.wdRelativeVerticalPositionParagraph;
			shape2.LockAnchor = 0;
			shape2.Left = num6;
			float num16 = ComputeAnchorVerticalDeltaPt(paragraph, shape2, flag, num2);
			shape2.Top = num14 + num16;
			if (flag)
			{
				PlaceOnPageIfAnchorLeftCell(shape2, paragraph, num5, num, baseOffset, num2);
			}
			shape2.Name = shapeName;
			shape2.Line.Weight = 0.75f;
			shape2.Line.ForeColor.RGB = 0;
			DisableShapeEffects(shape2);
			return shape2;
		}

		/// <summary>Word tự chọn lại điểm neo của đường kẻ: 2013 neo vào đoạn đầu tiên SAU bảng, 2010 neo vào ô khác; tọa độ
		/// tính theo ô khi đó sai cả hai chiều. Đặt lại theo tọa độ thật trên trang của dòng cuối đoạn chữ (căn giữa).</summary>
		private static void PlaceOnPageIfAnchorLeftCell(Shape shape, Paragraph paragraph, float width, float fontSizePt, float baseOffset, float cellWidthPt)
		{
			try
			{
				Range cellRange = paragraph.Range.Cells[1].Range;
				int anchor = shape.Anchor.Start;
				if (anchor >= cellRange.Start && anchor < cellRange.End)
				{
					return;
				}
				Range end = paragraph.Range.Duplicate;
				object unit = WdUnits.wdCharacter;
				object count = -1;
				end.MoveEnd(ref unit, ref count);
				object direction = WdCollapseDirection.wdCollapseEnd;
				end.Collapse(ref direction);
				float right = Convert.ToSingle((dynamic)end.get_Information(WdInformation.wdHorizontalPositionRelativeToPage));
				float top = Convert.ToSingle((dynamic)end.get_Information(WdInformation.wdVerticalPositionRelativeToPage));
				if (right <= 0f || top <= 0f)
				{
					return;
				}
				CountParagraphLinesInternal(paragraph, cellWidthPt, out var lastLineWidth);
				shape.LayoutInCell = 0;          // neo ở ô khác: tọa độ vẫn phải tính theo trang
				shape.RelativeHorizontalPosition = WdRelativeHorizontalPosition.wdRelativeHorizontalPositionPage;
				shape.RelativeVerticalPosition = WdRelativeVerticalPosition.wdRelativeVerticalPositionPage;
				float center = right - lastLineWidth / 2f;
				// Word 2010 trả vị trí ngang theo ô chứ không theo trang: lệch xa tâm ô tính từ bảng thì dùng tâm ô
				float cellCenter = CellCenterOnPage(paragraph);
				if (cellCenter > 0f && Math.Abs(center - cellCenter) > 20f)
				{
					center = cellCenter;
				}
				shape.Left = center - width / 2f;
				shape.Top = top + fontSizePt * 1.15f + Math.Max(0f, baseOffset);
			}
			catch
			{
			}
		}

		/// <summary>Tâm ngang (pt, tính từ mép trang) của ô chứa đoạn, theo lề trang và độ rộng các ô đứng trước; 0 nếu không
		/// tính được.</summary>
		private static float CellCenterOnPage(Paragraph paragraph)
		{
			try
			{
				Cell cell = paragraph.Range.Cells[1];
				Table table = paragraph.Range.Tables[1];
				PageSetup page = paragraph.Range.Sections[1].PageSetup;
				Cells cells = table.Rows[cell.RowIndex].Cells;
				float before = 0f;
				float total = 0f;
				for (int i = 1; i <= cells.Count; i++)
				{
					float w = cells[i].Width;
					total += w;
					if (i < cell.ColumnIndex)
					{
						before += w;
					}
				}
				float start = page.LeftMargin;
				if (table.Rows.Alignment == WdRowAlignment.wdAlignRowCenter)
				{
					start += (page.PageWidth - page.LeftMargin - page.RightMargin - total) / 2f;
				}
				else if (table.Rows.Alignment == WdRowAlignment.wdAlignRowLeft)
				{
					start += table.Rows.LeftIndent - table.LeftPadding;
				}
				return start + before + cell.Width / 2f;
			}
			catch
			{
				return 0f;
			}
		}

		private static float ComputeAnchorVerticalDeltaPt(Paragraph targetParagraph, Shape shape, bool inTable, float knownCellWidthPt = 0f)
		{
			if (targetParagraph == null || shape == null)
			{
				return 0f;
			}
			try
			{
				Range duplicate = shape.Anchor.Duplicate;
				object Direction = WdCollapseDirection.wdCollapseStart;
				duplicate.Collapse(ref Direction);
				int start = duplicate.Start;
				int start2 = targetParagraph.Range.Start;
				int end = targetParagraph.Range.End;
				if (start >= start2 && start <= end)
				{
					return 0f;
				}
				Range duplicate2 = targetParagraph.Range.Duplicate;
				duplicate2.Collapse(ref Direction);
				int num = -1;
				int num2 = -1;
				try
				{
					num = Convert.ToInt32((dynamic)duplicate.get_Information(WdInformation.wdActiveEndPageNumber));
					num2 = Convert.ToInt32((dynamic)duplicate2.get_Information(WdInformation.wdActiveEndPageNumber));
				}
				catch
				{
				}
				if (num > 0 && num == num2)
				{
					float num3 = -1f;
					float num4 = -1f;
					try
					{
						num3 = Convert.ToSingle((dynamic)duplicate.get_Information(WdInformation.wdVerticalPositionRelativeToPage));
						num4 = Convert.ToSingle((dynamic)duplicate2.get_Information(WdInformation.wdVerticalPositionRelativeToPage));
					}
					catch
					{
					}
					if (num3 >= 0f && num4 > num3 && num4 - num3 < 400f)
					{
						return num4 - num3;
					}
				}
				if (inTable && start < start2 && targetParagraph.Range.Cells.Count > 0)
				{
					Cell cell = targetParagraph.Range.Cells[1];
					float cellContentWidth = ((knownCellWidthPt > 0f) ? knownCellWidthPt : ReadSafeCellContentWidth(cell, 200f));
					float num5 = 0f;
					for (int i = 1; i <= cell.Range.Paragraphs.Count; i++)
					{
						Paragraph paragraph = cell.Range.Paragraphs[i];
						if (paragraph.Range.Start >= start2)
						{
							break;
						}
						if (paragraph.Range.End <= start)
						{
							continue;
						}
						float num6 = ReadSafeFontSize(paragraph.Range, 13f);
						int num7 = Math.Max(1, CountParagraphLinesInternal(paragraph, cellContentWidth));
						float num8 = num6 * 1.15f;
						try
						{
							ParagraphFormat format = paragraph.Format;
							if (format.LineSpacingRule == WdLineSpacing.wdLineSpaceExactly || format.LineSpacingRule == WdLineSpacing.wdLineSpaceAtLeast)
							{
								num8 = Math.Max(num8, format.LineSpacing);
							}
							else if (format.LineSpacingRule == WdLineSpacing.wdLineSpace1pt5)
							{
								num8 *= 1.5f;
							}
							else if (format.LineSpacingRule == WdLineSpacing.wdLineSpaceDouble)
							{
								num8 *= 2f;
							}
							else if (format.LineSpacingRule == WdLineSpacing.wdLineSpaceMultiple)
							{
								num8 *= Math.Max(1f, format.LineSpacing / 12f);
							}
							float num9 = ((format.SpaceBefore >= 0f && format.SpaceBefore < 200f) ? format.SpaceBefore : 0f);
							float num10 = ((format.SpaceAfter >= 0f && format.SpaceAfter < 200f) ? format.SpaceAfter : 0f);
							num5 += num9 + (float)num7 * num8 + num10;
						}
						catch
						{
							num5 += (float)num7 * num8;
						}
					}
					try
					{
						float spaceBefore = targetParagraph.Format.SpaceBefore;
						if (spaceBefore >= 0f && spaceBefore < 200f)
						{
							num5 += spaceBefore;
						}
					}
					catch
					{
					}
					return num5;
				}
			}
			catch
			{
			}
			return 0f;
		}

		private static Shape AddParagraphUnderline(Document doc, Paragraph paragraph, float left, float right, float baseOffset = 0f)
		{
			Range duplicate = paragraph.Range.Duplicate;
			object Direction = WdCollapseDirection.wdCollapseStart;
			duplicate.Collapse(ref Direction);
			object Anchor = duplicate;
			float num = paragraph.Range.Font.Size;
			if (num <= 0f || num > 200f)
			{
				num = 14f;
			}
			int num2 = 1;
			if (paragraph.Range.Tables.Count > 0)
			{
				Cell cell = paragraph.Range.Cells[1];
				float cellContentWidth = cell.Width - cell.LeftPadding - cell.RightPadding;
				num2 = CountParagraphLinesInternal(paragraph, cellContentWidth);
			}
			else
			{
				try
				{
					num2 = Math.Max(1, paragraph.Range.ComputeStatistics(WdStatistic.wdStatisticLines));
				}
				catch
				{
					num2 = 1;
				}
			}
			float num3 = num * 1.15f;
			ParagraphFormat format = paragraph.Format;
			if (format.LineSpacingRule == WdLineSpacing.wdLineSpaceExactly || format.LineSpacingRule == WdLineSpacing.wdLineSpaceAtLeast)
			{
				num3 = Math.Max(num3, format.LineSpacing);
			}
			else if (format.LineSpacingRule == WdLineSpacing.wdLineSpaceDouble)
			{
				num3 *= 2f;
			}
			else if (format.LineSpacingRule == WdLineSpacing.wdLineSpace1pt5)
			{
				num3 *= 1.5f;
			}
			else if (format.LineSpacingRule == WdLineSpacing.wdLineSpaceMultiple)
			{
				num3 *= Math.Max(1f, format.LineSpacing / 12f);
			}
			Shape shape = doc.Shapes.AddLine(0f, 0f, right - left, 0f, ref Anchor);
			shape.WrapFormat.Type = WdWrapType.wdWrapBehind;
			shape.RelativeHorizontalPosition = WdRelativeHorizontalPosition.wdRelativeHorizontalPositionPage;
			shape.RelativeVerticalPosition = WdRelativeVerticalPosition.wdRelativeVerticalPositionParagraph;
			shape.LockAnchor = 0;
			shape.Left = left;
			if (paragraph.Range.Tables.Count > 0)
			{
				Cell cell2 = paragraph.Range.Cells[1];
				shape.RelativeHorizontalPosition = WdRelativeHorizontalPosition.wdRelativeHorizontalPositionColumn;
				float num4 = cell2.Width - cell2.LeftPadding - cell2.RightPadding;
				shape.Width = Math.Min(shape.Width, num4);
				shape.Left = Math.Max(0f, (num4 - shape.Width) / 2f);
				float num5 = ComputeAnchorVerticalDeltaPt(paragraph, shape, inTable: true, num4);
				shape.Top = paragraph.Format.SpaceBefore + (float)(num2 - 1) * num3 + num + baseOffset + num5;
			}
			else
			{
				shape.Top = paragraph.Format.SpaceBefore + (float)(num2 - 1) * num3 + num + baseOffset;
			}
			return shape;
		}

		public static float MeasureTextWidthPt(string text, Microsoft.Office.Interop.Word.Font font)
		{
			if (string.IsNullOrEmpty(text))
			{
				return 0f;
			}
			try
			{
				float emSize = 13f;
				try
				{
					if (font != null && font.Size > 0f && font.Size <= 200f)
					{
						emSize = font.Size;
					}
				}
				catch
				{
				}
				string familyName = "Times New Roman";
				try
				{
					if (font != null && !string.IsNullOrEmpty(font.Name))
					{
						familyName = font.Name;
					}
				}
				catch
				{
				}
				bool bold = false;
				try
				{
					if (font != null && font.Bold != 0 && font.Bold != 9999999)
					{
						bold = true;
					}
				}
				catch
				{
				}
				bool italic = false;
				try
				{
					if (font != null && font.Italic != 0 && font.Italic != 9999999)
					{
						italic = true;
					}
				}
				catch
				{
				}
				return MeasureTextWidthPtFast(text, familyName, emSize, bold, italic);
			}
			catch
			{
				return (float)text.Length * 5.9f;
			}
		}

		public static float MeasureTextWidthPtFast(string text, string familyName, float emSize, bool bold, bool italic)
		{
			if (string.IsNullOrEmpty(text))
			{
				return 0f;
			}
			try
			{
				lock (_measureLock)
				{
					if (_measureBitmap == null)
					{
						_measureBitmap = new Bitmap(1, 1);
						_measureGraphics = Graphics.FromImage(_measureBitmap);
					}
					FontStyle fontStyle = FontStyle.Regular;
					if (bold)
					{
						fontStyle |= FontStyle.Bold;
					}
					if (italic)
					{
						fontStyle |= FontStyle.Italic;
					}
					string key = string.Format("{0}_{1:F1}_{2}", familyName ?? "Times New Roman", emSize, (int)fontStyle);
					if (!_fontCache.TryGetValue(key, out var value))
					{
						value = new System.Drawing.Font(familyName ?? "Times New Roman", (emSize > 0f) ? emSize : 13f, fontStyle, GraphicsUnit.Point);
						_fontCache[key] = value;
					}
					StringFormat stringFormat = new StringFormat(StringFormat.GenericTypographic);
					return _measureGraphics.MeasureString(text, value, PointF.Empty, stringFormat).Width * 72f / _measureGraphics.DpiX;
				}
			}
			catch
			{
				return (float)text.Length * 5.9f;
			}
		}
	}
}
