using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using HnaVB.Core.Rules;
using HnaVB.Core.Serialization;
using HnaVB.WordEngine.Builders;
using HnaVB.WordEngine.Formatters;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine
{
	public static class WordToolEngine
	{
		private class PreservedHeaderSnippet
		{
			public string OriginalText { get; set; }

			public string CollapsedText { get; set; }
		}

		private class DateAndHeaderSpacingProtector
		{
			private readonly Range _range;

			private readonly Dictionary<string, string> _tokens = new Dictionary<string, string>();

			public DateAndHeaderSpacingProtector(Range range)
			{
				_range = range;
			}

			public void Protect()
			{
				if (_range == null)
				{
					return;
				}
				try
				{
					ReplaceTextInRange(_range, "\u00a0", " ");
					string text = null;
					try
					{
						text = _range.Text;
					}
					catch
					{
					}
					if (string.IsNullOrEmpty(text))
					{
						return;
					}
					string pattern = "(?i)(?:ng[àa]y\\x20{2,}|th[áa]ng\\x20{2,}|n[ăa]m\\x20{2,}|s[oôóốòồỏổõỗọộ]\\s*:\\x20{2,}|s[oôóốòồỏổõỗọộ]\\x20{2,})";
					MatchCollection matchCollection = Regex.Matches(text, pattern);
					if (matchCollection.Count == 0)
					{
						return;
					}
					List<string> list = (from v in (from Match m in matchCollection
							select m.Value into v
							where v.Contains("  ")
							select v).Distinct()
						orderby v.Length descending
						select v).ToList();
					int num = 0;
					foreach (string item in list)
					{
						string text2 = $"___HnaVB_DATE_SP_{num++}___";
						_tokens[text2] = item;
						ReplaceTextInRange(_range, item, text2);
					}
				}
				catch
				{
				}
			}

			public void Restore()
			{
				if (_range == null || _tokens.Count == 0)
				{
					return;
				}
				try
				{
					foreach (KeyValuePair<string, string> token in _tokens)
					{
						ReplaceTextInRange(_range, token.Key, token.Value);
					}
				}
				catch
				{
				}
			}
		}

		private class SignatureAreaProtector
		{
			private readonly Document _doc;

			private readonly Range _targetRange;

			private const string BlankToken = "___HnaVB_SIGN_EMPTY_LINE___";

			private int _protectedCount;

			public SignatureAreaProtector(Document doc, Range targetRange)
			{
				_doc = doc;
				_targetRange = targetRange;
			}

			public void Protect()
			{
				if (_doc == null || _targetRange == null)
				{
					return;
				}
				try
				{
					string[] array = new string[33]
					{
						"GIÁM ĐỐC", "TỔNG GIÁM ĐỐC", "PHÓ GIÁM ĐỐC", "CHỦ TỊCH", "PHÓ CHỦ TỊCH", "TRƯỞNG PHÒNG", "PHÓ TRƯỞNG PHÒNG", "TRƯỞNG BAN", "PHÓ TRƯỞNG BAN", "HIỆU TRƯỞNG",
						"PHÓ HIỆU TRƯỞNG", "VIỆN TRƯỞNG", "PHÓ VIỆN TRƯỞNG", "CHÁNH VĂN PHÒNG", "PHÓ CHÁNH VĂN PHÒNG", "BÍ THƯ", "PHÓ BÍ THƯ", "THỦ TRƯỞNG", "CHỈ HUY TRƯỞNG", "NGƯỜI KÝ",
						"NGƯỜI LẬP BIỂU", "KẾ TOÁN TRƯỞNG", "NGƯỜI ĐẠI DIỆN", "KT.", "TL.", "TUQ.", "TM.", "KÝ, GHI RÕ HỌ TÊN", "KÝ VÀ GHI RÕ HỌ TÊN", "KÝ, HỌ TÊN",
						"KÝ TÊN", "ĐÃ KÝ", "ĐÓNG DẤU"
					};
					try
					{
						foreach (Table table in _doc.Tables)
						{
							if (table.Range.End < _targetRange.Start || table.Range.Start > _targetRange.End)
							{
								continue;
							}
							foreach (Row row in table.Rows)
							{
								foreach (Cell cell in row.Cells)
								{
									string text = "";
									try
									{
										text = cell.Range.Text;
									}
									catch
									{
									}
									if (string.IsNullOrEmpty(text))
									{
										continue;
									}
									string text2 = text.ToUpperInvariant();
									bool flag = false;
									string[] array2 = array;
									foreach (string value in array2)
									{
										if (text2.Contains(value))
										{
											flag = true;
											break;
										}
									}
									if (!flag)
									{
										continue;
									}
									foreach (Paragraph paragraph3 in cell.Range.Paragraphs)
									{
										string text3 = paragraph3.Range.Text;
										if (text3 != null && text3.Replace("\r", "").Replace("\a", "").Replace("\v", "")
											.Trim()
											.Length == 0)
										{
											paragraph3.Range.Text = "___HnaVB_SIGN_EMPTY_LINE___\r";
											_protectedCount++;
										}
									}
								}
							}
						}
					}
					catch
					{
					}
					try
					{
						int count = _targetRange.Paragraphs.Count;
						if (count <= 0)
						{
							return;
						}
						bool flag2 = false;
						int num = 0;
						for (int j = Math.Max(1, count - 50); j <= count; j++)
						{
							Paragraph paragraph2 = _targetRange.Paragraphs[j];
							bool flag3 = false;
							try
							{
								flag3 = (bool)(dynamic)paragraph2.Range.get_Information(WdInformation.wdWithInTable);
							}
							catch
							{
							}
							if (flag3)
							{
								continue;
							}
							string text4 = paragraph2.Range.Text;
							if (text4 == null)
							{
								continue;
							}
							string text5 = text4.Replace("\r", "").Replace("\a", "").Replace("\v", "")
								.Trim();
							string text6 = text5.ToUpperInvariant();
							bool flag4 = false;
							string[] array2 = array;
							foreach (string value2 in array2)
							{
								if (text6.Contains(value2))
								{
									flag4 = true;
									break;
								}
							}
							if (flag4)
							{
								flag2 = true;
								num = 0;
							}
							else if (flag2)
							{
								if (text5.Length == 0)
								{
									paragraph2.Range.Text = "___HnaVB_SIGN_EMPTY_LINE___\r";
									_protectedCount++;
									num++;
								}
								else if (num > 0)
								{
									flag2 = false;
								}
							}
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

			public void Restore()
			{
				if (_targetRange == null || _protectedCount == 0)
				{
					return;
				}
				try
				{
					ReplaceTextInRange(_targetRange, "___HnaVB_SIGN_EMPTY_LINE___", "");
				}
				catch
				{
				}
			}
		}

		private static readonly Regex ParenthesesRegex = new Regex("\\([^\\r\\n()]{1,1000}\\)", RegexOptions.Compiled);

		private static readonly Regex SmartQuotesRegex = new Regex("[\\u201C\\u2018][^\\r\\n\\u201C\\u201D\\u2018\\u2019]{1,1000}[\\u201D\\u2019]", RegexOptions.Compiled);

		private static readonly Regex FrenchQuotesRegex = new Regex("\\u00AB[^\\r\\n\\u00AB\\u00BB]{1,1000}\\u00BB", RegexOptions.Compiled);

		private static readonly Regex StraightQuotesRegex = new Regex("\"[^\"\\r\\n]{1,1000}\"", RegexOptions.Compiled);

		private static readonly Regex MathFormulaRegex = new Regex("(\\$\\$(?<disp1>[\\s\\S]+?)\\$\\$)|(\\\\\\[(?<disp2>[\\s\\S]+?)\\\\\\])|(\\\\\\((?<inl1>[\\s\\S]+?)\\\\\\))|(?<!\\\\)\\$\\$?(?<inl2>[^\\$\\r\\n\\a]+?)\\$\\$?", RegexOptions.Compiled);

		private static readonly Dictionary<string, string> LatexSymbolsMap = new Dictionary<string, string>(StringComparer.Ordinal)
		{
			{ "\\alpha", "α" },
			{ "\\beta", "β" },
			{ "\\gamma", "γ" },
			{ "\\delta", "δ" },
			{ "\\epsilon", "ϵ" },
			{ "\\varepsilon", "ε" },
			{ "\\zeta", "ζ" },
			{ "\\eta", "η" },
			{ "\\theta", "θ" },
			{ "\\vartheta", "ϑ" },
			{ "\\iota", "ι" },
			{ "\\kappa", "κ" },
			{ "\\lambda", "λ" },
			{ "\\mu", "μ" },
			{ "\\nu", "ν" },
			{ "\\xi", "ξ" },
			{ "\\pi", "π" },
			{ "\\varpi", "ϖ" },
			{ "\\rho", "ρ" },
			{ "\\varrho", "ϱ" },
			{ "\\sigma", "σ" },
			{ "\\varsigma", "ς" },
			{ "\\tau", "τ" },
			{ "\\upsilon", "υ" },
			{ "\\phi", "ϕ" },
			{ "\\varphi", "φ" },
			{ "\\chi", "χ" },
			{ "\\psi", "ψ" },
			{ "\\omega", "ω" },
			{ "\\Gamma", "Γ" },
			{ "\\Delta", "Δ" },
			{ "\\Theta", "Θ" },
			{ "\\Lambda", "Λ" },
			{ "\\Xi", "Ξ" },
			{ "\\Pi", "Π" },
			{ "\\Sigma", "Σ" },
			{ "\\Upsilon", "Υ" },
			{ "\\Phi", "Φ" },
			{ "\\Psi", "Ψ" },
			{ "\\Omega", "Ω" },
			{ "\\times", "×" },
			{ "\\cdot", "⋅" },
			{ "\\div", "÷" },
			{ "\\pm", "±" },
			{ "\\mp", "∓" },
			{ "\\leq", "≤" },
			{ "\\le", "≤" },
			{ "\\geq", "≥" },
			{ "\\ge", "≥" },
			{ "\\neq", "≠" },
			{ "\\ne", "≠" },
			{ "\\approx", "≈" },
			{ "\\equiv", "≡" },
			{ "\\sim", "∼" },
			{ "\\simeq", "≃" },
			{ "\\cong", "≅" },
			{ "\\propto", "∝" },
			{ "\\infty", "∞" },
			{ "\\partial", "∂" },
			{ "\\nabla", "∇" },
			{ "\\forall", "∀" },
			{ "\\exists", "∃" },
			{ "\\nexists", "∄" },
			{ "\\in", "∈" },
			{ "\\notin", "∉" },
			{ "\\ni", "∋" },
			{ "\\subset", "⊂" },
			{ "\\supset", "⊃" },
			{ "\\subseteq", "⊆" },
			{ "\\supseteq", "⊇" },
			{ "\\cup", "∪" },
			{ "\\cap", "∩" },
			{ "\\emptyset", "∅" },
			{ "\\varnothing", "∅" },
			{ "\\rightarrow", "→" },
			{ "\\to", "→" },
			{ "\\leftarrow", "←" },
			{ "\\gets", "←" },
			{ "\\leftrightarrow", "↔" },
			{ "\\Rightarrow", "⇒" },
			{ "\\implies", "⇒" },
			{ "\\Leftarrow", "⇐" },
			{ "\\Leftrightarrow", "⇔" },
			{ "\\iff", "⇔" },
			{ "\\mapsto", "↦" },
			{ "\\uparrow", "↑" },
			{ "\\downarrow", "↓" },
			{ "\\sum", "∑" },
			{ "\\prod", "∏" },
			{ "\\coprod", "∐" },
			{ "\\int", "∫" },
			{ "\\iint", "∬" },
			{ "\\iiint", "∭" },
			{ "\\oint", "∮" },
			{ "\\angle", "∠" },
			{ "\\perp", "⊥" },
			{ "\\parallel", "∥" },
			{ "\\triangle", "△" },
			{ "\\circ", "∘" },
			{ "\\degree", "°" },
			{ "\\ldots", "…" },
			{ "\\cdots", "⋯" },
			{ "\\dots", "…" },
			{ "\\therefore", "∴" },
			{ "\\because", "∵" },
			{ "\\mathbb{R}", "ℝ" },
			{ "\\mathbb{N}", "ℕ" },
			{ "\\mathbb{Z}", "ℤ" },
			{ "\\mathbb{Q}", "ℚ" },
			{ "\\mathbb{C}", "ℂ" }
		};

		public static void ApplyPageSetupA4(Document doc, RulePackType rulePack)
		{
			ApplyPageSetupA4(doc, rulePack, PrintLayoutMode.SingleSided);
		}

		public static void ApplyPageSetupA4(Document doc, RulePackType rulePack, PrintLayoutMode printLayoutMode)
		{
			ApplyPageSetupA4(doc, rulePack, printLayoutMode, null);
		}

		public static void ApplyPageSetupA4(Document doc, RulePackType rulePack, PrintLayoutMode printLayoutMode, UserPersonalization personalization)
		{
			if (doc == null)
			{
				return;
			}
			float mm = 20f;
			float mm2 = 20f;
			float mm3 = 30f;
			float mm4 = 15f;
			if (personalization == null)
			{
				try
				{
					personalization = new JsonProfileRepository().LoadPersonalization();
				}
				catch
				{
				}
			}
			if (personalization != null)
			{
				MarginProfile activeMargins = personalization.GetActiveMargins(rulePack);
				if (activeMargins != null)
				{
					if (activeMargins.MarginTopMm > 0f)
					{
						mm = activeMargins.MarginTopMm;
					}
					if (activeMargins.MarginBottomMm > 0f)
					{
						mm2 = activeMargins.MarginBottomMm;
					}
					if (activeMargins.MarginLeftMm > 0f)
					{
						mm3 = activeMargins.MarginLeftMm;
					}
					if (activeMargins.MarginRightMm > 0f)
					{
						mm4 = activeMargins.MarginRightMm;
					}
				}
			}
			bool flag = printLayoutMode == PrintLayoutMode.TwoSidedMirror;
			using (new ScreenFreezeScope(doc.Application))
			{
				using (new SafeUndoScope(doc.Application, "HNA Văn bản Căn Lề Trang A4"))
				{
					foreach (Section section in doc.Sections)
					{
						try
						{
							PageSetup comObj = section.PageSetup;
							comObj.PaperSize = WdPaperSize.wdPaperA4;
							comObj.PageWidth = UnitConverter.MmToPt(210f);
							comObj.PageHeight = UnitConverter.MmToPt(297f);
							comObj.Orientation = WdOrientation.wdOrientPortrait;
							comObj.TopMargin = UnitConverter.MmToPt(mm);
							comObj.BottomMargin = UnitConverter.MmToPt(mm2);
							comObj.LeftMargin = UnitConverter.MmToPt(mm3);
							comObj.RightMargin = UnitConverter.MmToPt(mm4);
							comObj.HeaderDistance = UnitConverter.MmToPt(10f);
							comObj.FooterDistance = UnitConverter.MmToPt(10f);
							comObj.MirrorMargins = (flag ? (-1) : 0);
							comObj.DifferentFirstPageHeaderFooter = -1;
							ComReleaser.Release(ref comObj);
						}
						catch
						{
						}
					}
				}
			}
		}

		public static void ApplyCustomPageMargins(Document doc, float topMm, float botMm, float leftMm, float rightMm, float hdrDistMm, float ftrDistMm, bool isLandscape, bool forCurrentSectionOnly)
		{
			ApplyCustomPageMargins(doc, topMm, botMm, leftMm, rightMm, hdrDistMm, ftrDistMm, isLandscape, forCurrentSectionOnly, mirrorMargins: false);
		}

		public static void ApplyCustomPageMargins(Document doc, float topMm, float botMm, float leftMm, float rightMm, float hdrDistMm, float ftrDistMm, bool isLandscape, bool forCurrentSectionOnly, bool mirrorMargins)
		{
			ApplyCustomPageMargins(doc, topMm, botMm, leftMm, rightMm, hdrDistMm, ftrDistMm, isLandscape, forCurrentSectionOnly, mirrorMargins, 0f);
		}

		public static void ApplyCustomPageMargins(Document doc, float topMm, float botMm, float leftMm, float rightMm, float hdrDistMm, float ftrDistMm, bool isLandscape, bool forCurrentSectionOnly, bool mirrorMargins, float gutterMm, int gutterPos = 0, string paperSize = "A4", float customWidthMm = 210f, float customHeightMm = 297f)
		{
			if (doc == null)
			{
				return;
			}
			using (new ScreenFreezeScope(doc.Application))
			{
				using (new SafeUndoScope(doc.Application, "HNA Văn bản Cài Đặt Căn Lề Trang"))
				{
					int sectionNo = 0;
					foreach (Section item in (forCurrentSectionOnly && doc.Application.Selection != null && doc.Application.Selection.Sections != null) ? doc.Application.Selection.Sections : doc.Sections)
					{
						sectionNo++;
						try
						{
							PageSetup comObj = item.PageSetup;
							// Áp cho cả văn bản: phần sau (phụ lục) đang để ngang thì giữ ngang, không xoay dọc theo phần chính.
							bool landscape = isLandscape || (!forCurrentSectionOnly && sectionNo > 1 && comObj.Orientation == WdOrientation.wdOrientLandscape);
							WdOrientation wdOrientation = (landscape ? WdOrientation.wdOrientLandscape : WdOrientation.wdOrientPortrait);
							if (comObj.Orientation != wdOrientation)
							{
								comObj.Orientation = wdOrientation;
							}
							float num = 210f;
							float num2 = 297f;
							WdPaperSize targetPaper = WdPaperSize.wdPaperA4;
							if (string.Equals(paperSize, "A3", StringComparison.OrdinalIgnoreCase))
							{
								num = 297f;
								num2 = 420f;
								targetPaper = WdPaperSize.wdPaperA3;
							}
							else if (string.Equals(paperSize, "Letter", StringComparison.OrdinalIgnoreCase))
							{
								num = 215.9f;
								num2 = 279.4f;
								targetPaper = WdPaperSize.wdPaperLetter;
							}
							else if (string.Equals(paperSize, "B5", StringComparison.OrdinalIgnoreCase))
							{
								num = 176f;
								num2 = 250f;
								targetPaper = WdPaperSize.wdPaperB5;
							}
							else if (string.Equals(paperSize, "Custom", StringComparison.OrdinalIgnoreCase) || string.Equals(paperSize, "Tùy chỉnh", StringComparison.OrdinalIgnoreCase))
							{
								num = ((customWidthMm > 0f) ? customWidthMm : 210f);
								num2 = ((customHeightMm > 0f) ? customHeightMm : 297f);
								targetPaper = WdPaperSize.wdPaperCustom;
							}
							float num3 = UnitConverter.MmToPt(landscape ? num2 : num);
							float num4 = UnitConverter.MmToPt(landscape ? num : num2);
							PageSetupFormatter.ApplyPaperSizeIfNeeded(comObj, targetPaper, num3, num4);
							if (Math.Abs(comObj.PageWidth - num3) > 0.5f)
							{
								comObj.PageWidth = num3;
							}
							if (Math.Abs(comObj.PageHeight - num4) > 0.5f)
							{
								comObj.PageHeight = num4;
							}
							float num5 = UnitConverter.MmToPt(topMm);
							float num6 = UnitConverter.MmToPt(botMm);
							float num7 = UnitConverter.MmToPt(leftMm);
							float num8 = UnitConverter.MmToPt(rightMm);
							float num9 = UnitConverter.MmToPt(hdrDistMm);
							float num10 = UnitConverter.MmToPt(ftrDistMm);
							if (Math.Abs(comObj.TopMargin - num5) > 0.05f)
							{
								comObj.TopMargin = num5;
							}
							if (Math.Abs(comObj.BottomMargin - num6) > 0.05f)
							{
								comObj.BottomMargin = num6;
							}
							if (Math.Abs(comObj.LeftMargin - num7) > 0.05f)
							{
								comObj.LeftMargin = num7;
							}
							if (Math.Abs(comObj.RightMargin - num8) > 0.05f)
							{
								comObj.RightMargin = num8;
							}
							if (Math.Abs(comObj.HeaderDistance - num9) > 0.05f)
							{
								comObj.HeaderDistance = num9;
							}
							if (Math.Abs(comObj.FooterDistance - num10) > 0.05f)
							{
								comObj.FooterDistance = num10;
							}
							try
							{
								float num11 = UnitConverter.MmToPt(gutterMm);
								if (Math.Abs(comObj.Gutter - num11) > 0.05f)
								{
									comObj.Gutter = num11;
								}
								WdGutterStyle wdGutterStyle = ((gutterPos == 1) ? WdGutterStyle.wdGutterPosTop : WdGutterStyle.wdGutterPosLeft);
								if (comObj.GutterPos != wdGutterStyle)
								{
									comObj.GutterPos = wdGutterStyle;
								}
							}
							catch
							{
							}
							int num12 = (mirrorMargins ? (-1) : 0);
							if (comObj.MirrorMargins != num12)
							{
								comObj.MirrorMargins = num12;
							}
							ComReleaser.Release(ref comObj);
						}
						catch
						{
						}
					}
				}
			}
		}

		public static void ApplyCustomPageNumbering(Document doc, int fromPage, int startNum, bool hideFirst, bool isHeader, float fontSize = 14f)
		{
			ApplyCustomPageNumbering(doc, fromPage, startNum, hideFirst, isHeader, fontSize, alignRight: false);
		}

		public static void ApplyCustomPageNumbering(Document doc, int fromPage, int startNum, bool hideFirst, bool isHeader, float fontSize, bool alignRight)
		{
			if (doc == null)
			{
				return;
			}
			int num = 1;
			try
			{
				object IncludeFootnotesAndEndnotes = Missing.Value;
				num = doc.ComputeStatistics(WdStatistic.wdStatisticPages, ref IncludeFootnotesAndEndnotes);
				if (num < 1)
				{
					num = 1;
				}
			}
			catch
			{
			}
			if (fromPage < 1)
			{
				fromPage = 1;
			}
			if (startNum < 1)
			{
				startNum = 1;
			}
			if (fromPage > num)
			{
				throw new InvalidOperationException($"Trang bắt đầu vượt quá tổng số trang của tài liệu (hiện có {num} trang)!");
			}
			WdParagraphAlignment alignment = ((!alignRight) ? WdParagraphAlignment.wdAlignParagraphCenter : WdParagraphAlignment.wdAlignParagraphRight);
			using (new ScreenFreezeScope(doc.Application))
			{
				using (new SafeUndoScope(doc.Application, "HNA Văn bản Đánh Số Trang"))
				{
					if (fromPage <= 1)
					{
						int num2 = 0;
						{
							foreach (Section section4 in doc.Sections)
							{
								num2++;
								try
								{
									section4.PageSetup.DifferentFirstPageHeaderFooter = ((num2 == 1 && hideFirst) ? (-1) : 0);
									HeaderFooter headerFooter;
									if (isHeader)
									{
										section4.PageSetup.HeaderDistance = UnitConverter.MmToPt(10f);
										headerFooter = section4.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary];
										section4.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "";
										section4.Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range.Text = "";
									}
									else
									{
										section4.PageSetup.FooterDistance = UnitConverter.MmToPt(10f);
										headerFooter = section4.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary];
										section4.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "";
										section4.Headers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range.Text = "";
									}
									headerFooter.Range.Text = "";
									headerFooter.Range.ParagraphFormat.TabStops.ClearAll();
									headerFooter.Range.ParagraphFormat.LeftIndent = 0f;
									headerFooter.Range.ParagraphFormat.RightIndent = 0f;
									headerFooter.Range.ParagraphFormat.FirstLineIndent = 0f;
									headerFooter.Range.Font.Name = "Times New Roman";
									headerFooter.Range.Font.Size = fontSize;
									headerFooter.Range.Font.Bold = 0;
									headerFooter.Range.Font.Italic = 0;
									headerFooter.Range.Font.ColorIndex = WdColorIndex.wdBlack;
									if (num2 == 1)
									{
										headerFooter.PageNumbers.RestartNumberingAtSection = true;
										headerFooter.PageNumbers.StartingNumber = startNum;
									}
									else
									{
										headerFooter.PageNumbers.RestartNumberingAtSection = false;
									}
									object Type = WdFieldType.wdFieldPage;
									Fields fields = headerFooter.Range.Fields;
									Range range = headerFooter.Range;
									object Text = Missing.Value;
									object PreserveFormatting = Missing.Value;
									fields.Add(range, ref Type, ref Text, ref PreserveFormatting);
									headerFooter.Range.ParagraphFormat.Alignment = alignment;
									if (num2 == 1 && hideFirst)
									{
										if (isHeader)
										{
											section4.Headers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range.Text = "";
										}
										else
										{
											section4.Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range.Text = "";
										}
									}
								}
								catch
								{
								}
							}
							return;
						}
					}
					object What = WdGoToItem.wdGoToPage;
					object Which = WdGoToDirection.wdGoToFirst;
					object Count = fromPage;
					object Name = Missing.Value;
					Range range2 = doc.GoTo(ref What, ref Which, ref Count, ref Name);
					int index = range2.Sections[1].Index;
					bool flag = false;
					if (index > 1 && range2.Start == range2.Sections[1].Range.Start)
					{
						flag = true;
					}
					if (!flag)
					{
						try
						{
							object Start = range2.Start - 1;
							object End = range2.Start;
							Range range3 = doc.Range(ref Start, ref End);
							if (range3.Text == "\f")
							{
								object Unit = Missing.Value;
								object Count2 = Missing.Value;
								range3.Delete(ref Unit, ref Count2);
							}
						}
						catch
						{
						}
						object Type2 = WdBreakType.wdSectionBreakNextPage;
						range2.InsertBreak(ref Type2);
						object Name2 = Missing.Value;
						range2 = doc.GoTo(ref What, ref Which, ref Count, ref Name2);
						index = range2.Sections[1].Index;
					}
					Section section2 = doc.Sections[index];
					try
					{
						section2.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].LinkToPrevious = false;
						section2.Headers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].LinkToPrevious = false;
						section2.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].LinkToPrevious = false;
						section2.Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].LinkToPrevious = false;
						section2.PageSetup.DifferentFirstPageHeaderFooter = 0;
					}
					catch
					{
					}
					for (int i = 1; i < index; i++)
					{
						try
						{
							doc.Sections[i].Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "";
							doc.Sections[i].Headers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range.Text = "";
							doc.Sections[i].Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "";
							doc.Sections[i].Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range.Text = "";
						}
						catch
						{
						}
					}
					HeaderFooter headerFooter2;
					if (isHeader)
					{
						section2.PageSetup.HeaderDistance = UnitConverter.MmToPt(10f);
						headerFooter2 = section2.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary];
						section2.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "";
					}
					else
					{
						section2.PageSetup.FooterDistance = UnitConverter.MmToPt(10f);
						headerFooter2 = section2.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary];
						section2.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "";
					}
					headerFooter2.PageNumbers.RestartNumberingAtSection = true;
					headerFooter2.PageNumbers.StartingNumber = startNum;
					headerFooter2.Range.Text = "";
					headerFooter2.Range.ParagraphFormat.TabStops.ClearAll();
					headerFooter2.Range.ParagraphFormat.LeftIndent = 0f;
					headerFooter2.Range.ParagraphFormat.RightIndent = 0f;
					headerFooter2.Range.ParagraphFormat.FirstLineIndent = 0f;
					headerFooter2.Range.Font.Name = "Times New Roman";
					headerFooter2.Range.Font.Size = fontSize;
					headerFooter2.Range.Font.Bold = 0;
					headerFooter2.Range.Font.Italic = 0;
					headerFooter2.Range.Font.ColorIndex = WdColorIndex.wdBlack;
					object Type3 = WdFieldType.wdFieldPage;
					Fields fields2 = headerFooter2.Range.Fields;
					Range range4 = headerFooter2.Range;
					object Text2 = Missing.Value;
					object PreserveFormatting2 = Missing.Value;
					fields2.Add(range4, ref Type3, ref Text2, ref PreserveFormatting2);
					headerFooter2.Range.ParagraphFormat.Alignment = alignment;
					for (int j = index + 1; j <= doc.Sections.Count; j++)
					{
						try
						{
							Section section3 = doc.Sections[j];
							section3.PageSetup.DifferentFirstPageHeaderFooter = 0;
							HeaderFooter headerFooter3;
							if (isHeader)
							{
								headerFooter3 = section3.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary];
								section3.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "";
							}
							else
							{
								headerFooter3 = section3.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary];
								section3.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "";
							}
							headerFooter3.PageNumbers.RestartNumberingAtSection = false;
						}
						catch
						{
						}
					}
				}
			}
		}

		public static void RemoveAllPageNumbers(Document doc)
		{
			if (doc == null)
			{
				return;
			}
			using (new ScreenFreezeScope(doc.Application))
			{
				using (new SafeUndoScope(doc.Application, "HNA Văn bản Xóa Số Trang"))
				{
					foreach (Section section in doc.Sections)
					{
						try
						{
							section.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "";
							section.Headers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range.Text = "";
							section.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text = "";
							section.Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range.Text = "";
						}
						catch
						{
						}
					}
				}
			}
		}

		public static void InsertLandscapePage(Application app)
		{
			InsertIndependentPage(app, WdOrientation.wdOrientLandscape);
		}

		public static void InsertPortraitPage(Application app)
		{
			InsertIndependentPage(app, WdOrientation.wdOrientPortrait);
		}

		private static void InsertIndependentPage(Application app, WdOrientation orientation)
		{
			if (app == null || app.Documents.Count == 0 || app.Selection == null)
			{
				return;
			}
			Document activeDocument = app.ActiveDocument;
			Selection selection = app.Selection;
			using (new ScreenFreezeScope(app))
			{
				using (new SafeUndoScope(app, "HNA Văn bản Chèn Trang"))
				{
					object Direction = WdCollapseDirection.wdCollapseStart;
					selection.Collapse(ref Direction);
					int start = selection.Start;
					PageSetup comObj = selection.PageSetup;
					float topMargin = comObj.TopMargin;
					float bottomMargin = comObj.BottomMargin;
					float leftMargin = comObj.LeftMargin;
					float rightMargin = comObj.RightMargin;
					float gutter = comObj.Gutter;
					int mirrorMargins = comObj.MirrorMargins;
					ComReleaser.Release(ref comObj);
					bool flag = start < activeDocument.Content.End - 1;
					object Start = start;
					object End = start;
					Range comObj2 = activeDocument.Range(ref Start, ref End);
					try
					{
						Range range = comObj2;
						object Type = WdBreakType.wdSectionBreakNextPage;
						range.InsertBreak(ref Type);
						int num = start + 1;
						if (flag)
						{
							comObj2.SetRange(num, num);
							Range range2 = comObj2;
							object Type2 = WdBreakType.wdSectionBreakNextPage;
							range2.InsertBreak(ref Type2);
						}
						object Start2 = num;
						object End2 = num;
						Range comObj3 = activeDocument.Range(ref Start2, ref End2);
						try
						{
							comObj3.Sections[1].PageSetup.Orientation = orientation;
							comObj3.Sections[1].PageSetup.PageWidth = UnitConverter.MmToPt((orientation == WdOrientation.wdOrientLandscape) ? 297f : 210f);
							comObj3.Sections[1].PageSetup.PageHeight = UnitConverter.MmToPt((orientation == WdOrientation.wdOrientLandscape) ? 210f : 297f);
							comObj3.Sections[1].PageSetup.TopMargin = topMargin;
							comObj3.Sections[1].PageSetup.BottomMargin = bottomMargin;
							comObj3.Sections[1].PageSetup.LeftMargin = leftMargin;
							comObj3.Sections[1].PageSetup.RightMargin = rightMargin;
							comObj3.Sections[1].PageSetup.Gutter = gutter;
							comObj3.Sections[1].PageSetup.MirrorMargins = mirrorMargins;
							selection.SetRange(num, num);
						}
						finally
						{
							ComReleaser.Release(ref comObj3);
						}
					}
					finally
					{
						ComReleaser.Release(ref comObj2);
					}
				}
			}
		}

		public static int DeleteBlankPages(Document doc)
		{
			if (doc == null)
			{
				return 0;
			}
			int num = 0;
			using (new ScreenFreezeScope(doc.Application))
			{
				using (new SafeUndoScope(doc.Application, "HNA Văn bản Xóa Trang Trắng Thừa"))
				{
					for (int num2 = doc.Sections.Count; num2 > 1; num2--)
					{
						Section comObj = null;
						Range comObj2 = null;
						Section comObj3 = null;
						try
						{
							comObj = doc.Sections[num2];
							comObj2 = comObj.Range;
							if (IsEmptySection(doc, comObj2))
							{
								if (num2 == doc.Sections.Count)
								{
									comObj3 = doc.Sections[num2 - 1];
									CopySectionPageSetup(comObj3, comObj);
									WdHeaderFooterIndex[] array = new WdHeaderFooterIndex[3]
									{
										WdHeaderFooterIndex.wdHeaderFooterPrimary,
										WdHeaderFooterIndex.wdHeaderFooterFirstPage,
										WdHeaderFooterIndex.wdHeaderFooterEvenPages
									};
									foreach (WdHeaderFooterIndex index in array)
									{
										comObj.Headers[index].LinkToPrevious = true;
										comObj.Footers[index].LinkToPrevious = true;
									}
									comObj2.SetRange(Math.Max(0, comObj2.Start - 1), doc.Content.End - 1);
								}
								Range range = comObj2;
								object Unit = Missing.Value;
								object Count = Missing.Value;
								range.Delete(ref Unit, ref Count);
								num++;
							}
						}
						finally
						{
							ComReleaser.Release(ref comObj3);
							ComReleaser.Release(ref comObj2);
							ComReleaser.Release(ref comObj);
						}
					}
					MatchCollection matchCollection = Regex.Matches(doc.Content.Text, "(?=(\\f[ \\t\\r\\n\\u00A0]*\\f))");
					for (int num3 = matchCollection.Count - 1; num3 >= 0; num3--)
					{
						Group obj = matchCollection[num3].Groups[1];
						bool flag = false;
						foreach (Section section in doc.Sections)
						{
							try
							{
								int num4 = section.Range.End - 1;
								if (num4 >= obj.Index && num4 < obj.Index + obj.Length && num4 < doc.Content.End - 1)
								{
									flag = true;
								}
							}
							finally
							{
								Marshal.ReleaseComObject(section);
							}
						}
						if (!flag)
						{
							object Start = obj.Index + 1;
							object End = obj.Index + obj.Length;
							Range comObj4 = doc.Range(ref Start, ref End);
							try
							{
								if (IsEmptySection(doc, comObj4))
								{
									Range range2 = comObj4;
									object Unit2 = Missing.Value;
									object Count2 = Missing.Value;
									range2.Delete(ref Unit2, ref Count2);
									num++;
								}
							}
							finally
							{
								ComReleaser.Release(ref comObj4);
							}
						}
					}
					int count = doc.Paragraphs.Count;
					int num5 = Math.Min(count, 50);
					for (int j = 0; j < num5 && doc.Paragraphs.Count > 1; j++)
					{
						Paragraph comObj5 = doc.Paragraphs[doc.Paragraphs.Count];
						if (comObj5 == null)
						{
							break;
						}
						try
						{
							if (IsEmptySection(doc, comObj5.Range) && string.IsNullOrEmpty((comObj5.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\f", "")
								.Replace("\v", "")
								.Replace("\t", "")
								.Replace(" ", "")
								.Replace("\u00a0", "")))
							{
								int end = doc.Content.End;
								Range range3 = comObj5.Range;
								object Unit3 = Missing.Value;
								object Count3 = Missing.Value;
								range3.Delete(ref Unit3, ref Count3);
								if (doc.Content.End < end)
								{
									num++;
								}
								if (doc.Paragraphs.Count < count)
								{
									count = doc.Paragraphs.Count;
									continue;
								}
							}
						}
						catch
						{
						}
						finally
						{
							ComReleaser.Release(ref comObj5);
						}
						break;
					}
				}
			}
			return num;
		}

		private static bool IsEmptySection(Document doc, Range range)
		{
			if (range.Tables.Count != 0 || range.InlineShapes.Count != 0 || range.Fields.Count != 0 || range.ContentControls.Count != 0 || range.OMaths.Count != 0)
			{
				return false;
			}
			foreach (Shape shape in doc.Shapes)
			{
				try
				{
					if (shape.Anchor.Start >= range.Start && shape.Anchor.Start < range.End)
					{
						return false;
					}
				}
				finally
				{
					Marshal.ReleaseComObject(shape);
				}
			}
			return string.IsNullOrWhiteSpace((range.Text ?? "").Replace("\f", "").Replace("\v", ""));
		}

		private static void CopySectionPageSetup(Section source, Section target)
		{
			PageSetup comObj = source.PageSetup;
			PageSetup comObj2 = target.PageSetup;
			try
			{
				comObj2.PaperSize = comObj.PaperSize;
				comObj2.Orientation = comObj.Orientation;
				comObj2.PageWidth = comObj.PageWidth;
				comObj2.PageHeight = comObj.PageHeight;
				comObj2.MirrorMargins = comObj.MirrorMargins;
				comObj2.GutterPos = comObj.GutterPos;
				comObj2.Gutter = comObj.Gutter;
				comObj2.TopMargin = comObj.TopMargin;
				comObj2.BottomMargin = comObj.BottomMargin;
				comObj2.LeftMargin = comObj.LeftMargin;
				comObj2.RightMargin = comObj.RightMargin;
				comObj2.HeaderDistance = comObj.HeaderDistance;
				comObj2.FooterDistance = comObj.FooterDistance;
				comObj2.SectionStart = comObj.SectionStart;
				comObj2.VerticalAlignment = comObj.VerticalAlignment;
				comObj2.DifferentFirstPageHeaderFooter = comObj.DifferentFirstPageHeaderFooter;
				comObj2.OddAndEvenPagesHeaderFooter = comObj.OddAndEvenPagesHeaderFooter;
				comObj2.SuppressEndnotes = comObj.SuppressEndnotes;
				comObj2.TwoPagesOnOne = comObj.TwoPagesOnOne;
				comObj2.LineNumbering.Active = comObj.LineNumbering.Active;
				if (comObj.LineNumbering.Active != 0)
				{
					comObj2.LineNumbering.StartingNumber = comObj.LineNumbering.StartingNumber;
					comObj2.LineNumbering.CountBy = comObj.LineNumbering.CountBy;
					comObj2.LineNumbering.RestartMode = comObj.LineNumbering.RestartMode;
					comObj2.LineNumbering.DistanceFromText = comObj.LineNumbering.DistanceFromText;
				}
				comObj2.TextColumns.SetCount(comObj.TextColumns.Count);
				int num = 1;
				while (comObj.TextColumns.Count > 1 && num <= comObj.TextColumns.Count)
				{
					comObj2.TextColumns[num].Width = comObj.TextColumns[num].Width;
					comObj2.TextColumns[num].SpaceAfter = comObj.TextColumns[num].SpaceAfter;
					num++;
				}
			}
			finally
			{
				ComReleaser.Release(ref comObj);
				ComReleaser.Release(ref comObj2);
			}
		}

		public static void CleanSpacingErrors(Document doc, Selection sel = null, Action<int, string> onProgress = null)
		{
			if (doc == null)
			{
				return;
			}
			bool flag = sel != null && sel.Type == WdSelectionType.wdSelectionNormal && sel.Range != null && sel.Range.Characters.Count > 2;
			Range range = null;
			try
			{
				range = ((!flag) ? doc.Content : sel.Range);
				onProgress?.Invoke(84, "Đang dọn dẹp khoảng trắng thừa và ký tự rác...");
				using (new ScreenFreezeScope(doc.Application))
				{
					using (new SafeUndoScope(doc.Application, "HNA Văn bản Xóa Khoảng Trắng Lỗi"))
					{
						RestoreLegacyPlaceholders(range);
						DateAndHeaderSpacingProtector dateAndHeaderSpacingProtector = new DateAndHeaderSpacingProtector(range);
						dateAndHeaderSpacingProtector.Protect();
						List<PreservedHeaderSnippet> list = CollectPreservedHeaderSnippets(range);
						ReplaceText(range, "\u00a0", " ");
						for (int i = 0; i < 5; i++)
						{
							ReplaceText(range, "  ", " ");
						}
						ReplaceText(range, ".^t", ". ");
						ReplaceText(range, ".\t", ". ");
						ReplaceText(range, ". ^t", ". ");
						ReplaceText(range, ". \t", ". ");
						ReplaceText(range, " ,", ",");
						ReplaceText(range, " .", ".");
						ReplaceText(range, " ;", ";");
						ReplaceText(range, " :", ":");
						ReplaceText(range, " ?", "?");
						ReplaceText(range, " !", "!");
						ReplaceText(range, " )", ")");
						ReplaceTextInRange(range, " ]", "]");
						ReplaceTextInRange(range, " }", "}");
						ReplaceTextInRange(range, " ”", "”");
						ReplaceTextInRange(range, " ’", "’");
						ReplaceTextInRange(range, "( ", "(");
						ReplaceTextInRange(range, "[ ", "[");
						ReplaceTextInRange(range, "{ ", "{");
						ReplaceTextInRange(range, "“ ", "“");
						ReplaceTextInRange(range, "‘ ", "‘");
						ReplaceText(range, " ^p", "^p");
						ReplaceText(range, " ^l", "^l");
						ReplaceText(range, "^p ", "^p");
						dateAndHeaderSpacingProtector.Restore();
						if (list != null && list.Count > 0)
						{
							foreach (PreservedHeaderSnippet item in list)
							{
								if (!string.IsNullOrEmpty(item.CollapsedText) && !string.IsNullOrEmpty(item.OriginalText) && item.CollapsedText != item.OriginalText)
								{
									ReplaceText(range, item.CollapsedText, item.OriginalText);
								}
							}
						}
						RestoreLegacyPlaceholders(range);
					}
				}
			}
			finally
			{
				range = null;
			}
		}

		private static void RestoreLegacyPlaceholders(Range targetRange)
		{
			if (targetRange == null)
			{
				return;
			}
			try
			{
				string text = null;
				try
				{
					text = targetRange.Text;
				}
				catch
				{
				}
				if (string.IsNullOrEmpty(text) || !text.Contains("___VF_"))
				{
					return;
				}
				MatchCollection matchCollection = Regex.Matches(text, "___VF_(?:NUMSP|SP1|SP2|PTYNUM)_(\\d+)___");
				HashSet<int> hashSet = new HashSet<int>();
				foreach (Match item in matchCollection)
				{
					if (int.TryParse(item.Groups[1].Value, out var result))
					{
						hashSet.Add(result);
					}
				}
				if (hashSet.Count == 0)
				{
					for (int num = 30; num >= 1; num--)
					{
						hashSet.Add(num);
					}
				}
				foreach (int item2 in hashSet.OrderByDescending((int x) => x))
				{
					string replaceText = new string(' ', item2);
					ReplaceText(targetRange, "___VF_SP1_" + item2 + "___", replaceText);
					ReplaceText(targetRange, "___VF_SP2_" + item2 + "___", replaceText);
					ReplaceText(targetRange, "___VF_NUMSP_" + item2 + "___", replaceText);
					ReplaceText(targetRange, "___VF_PTYNUM_" + item2 + "___", replaceText);
				}
				ReplaceText(targetRange, " ___VF_BLANK___ ", " ... ");
				ReplaceText(targetRange, "___VF_BLANK___", "...");
			}
			catch
			{
			}
		}

		private static List<PreservedHeaderSnippet> CollectPreservedHeaderSnippets(Range targetRange)
		{
			List<PreservedHeaderSnippet> list = new List<PreservedHeaderSnippet>();
			if (targetRange == null)
			{
				return list;
			}
			try
			{
				string text = null;
				try
				{
					text = targetRange.Text;
				}
				catch
				{
				}
				if (string.IsNullOrEmpty(text))
				{
					return list;
				}
				foreach (Match item in Regex.Matches(text, "(S[o\\u1ED1]\\s*:\\s{2,}[\\/\\-A-Za-z0-9_\\.]+|S[o\\u1ED1]\\s*:\\s{2,}\\/|S[o\\u1ED1]\\s{2,}[\\/\\-A-Za-z0-9_\\.]+)", RegexOptions.IgnoreCase))
				{
					string orig = item.Value;
					string text2 = Regex.Replace(orig, " {2,}", " ");
					if (orig != text2 && !list.Any((PreservedHeaderSnippet x) => x.OriginalText == orig))
					{
						list.Add(new PreservedHeaderSnippet
						{
							OriginalText = orig,
							CollapsedText = text2
						});
					}
				}
				foreach (Match item2 in Regex.Matches(text, "(ng[\\u00E0a]y\\s{2,}th[\\u00E1a]ng(\\s{2,}n[\\u0103a]m|\\s+\\d{1,4})?|th[\\u00E1a]ng\\s{2,}n[\\u0103a]m)", RegexOptions.IgnoreCase))
				{
					string orig2 = item2.Value;
					string text3 = Regex.Replace(orig2, " {2,}", " ");
					if (orig2 != text3 && !list.Any((PreservedHeaderSnippet x) => x.OriginalText == orig2))
					{
						list.Add(new PreservedHeaderSnippet
						{
							OriginalText = orig2,
							CollapsedText = text3
						});
					}
				}
			}
			catch
			{
			}
			return list;
		}

		private static void ReplaceText(Range rng, string findText, string replaceText, bool matchCase = false, bool matchWholeWord = false)
		{
			OperationProgress.Step();
			if (rng == null || string.IsNullOrEmpty(findText))
			{
				return;
			}
			try
			{
				Find find = rng.Find;
				if (find != null)
				{
					find.ClearFormatting();
					find.Replacement.ClearFormatting();
					find.Text = findText;
					find.Replacement.Text = replaceText ?? "";
					find.Forward = true;
					find.Wrap = WdFindWrap.wdFindContinue;
					find.Format = false;
					find.MatchCase = matchCase;
					find.MatchWholeWord = matchWholeWord;
					find.MatchWildcards = false;
					object Replace = WdReplace.wdReplaceAll;
					object FindText = Missing.Value;
					find.Execute(ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref Replace, ref FindText, ref FindText, ref FindText, ref FindText);
				}
			}
			catch
			{
			}
		}

		public static void RemoveToneSelection(Selection sel)
		{
			if (sel == null || sel.Type != WdSelectionType.wdSelectionNormal || string.IsNullOrEmpty(sel.Text))
			{
				return;
			}
			using (new SafeUndoScope(sel.Application, "HNA Văn bản Bỏ Dấu Tiếng Việt"))
			{
				string text = sel.Text;
				sel.Text = RemoveVietnameseDiacritics(text);
			}
		}

		public static void ConvertOldFontsToUnicode(Document doc)
		{
			if (doc == null)
			{
				return;
			}
			using (new ScreenFreezeScope(doc.Application))
			{
				using (new SafeUndoScope(doc.Application, "HNA Văn bản Chuyển Mã Unicode"))
				{
					try
					{
						ConvertTcvn3InDocument(doc);
					}
					catch
					{
					}
					try
					{
						doc.Content.Font.Name = "Times New Roman";
						doc.Content.Font.NameAscii = "Times New Roman";
						doc.Content.Font.NameOther = "Times New Roman";
						doc.Content.Font.NameBi = "Times New Roman";
					}
					catch
					{
					}
					foreach (Table table in doc.Tables)
					{
						OperationProgress.Step();
						try
						{
							table.Range.Font.Name = "Times New Roman";
							table.Range.Font.NameAscii = "Times New Roman";
							table.Range.Font.NameOther = "Times New Roman";
						}
						catch
						{
						}
					}
					foreach (Section section in doc.Sections)
					{
						try
						{
							section.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Font.Name = "Times New Roman";
							section.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Font.Name = "Times New Roman";
						}
						catch
						{
						}
					}
					try
					{
						foreach (Shape shape in doc.Shapes)
						{
							try
							{
								if (shape.TextFrame != null && shape.TextFrame.HasText != 0 && shape.TextFrame.TextRange != null)
								{
									shape.TextFrame.TextRange.Font.Name = "Times New Roman";
									shape.TextFrame.TextRange.Font.NameAscii = "Times New Roman";
									shape.TextFrame.TextRange.Font.NameOther = "Times New Roman";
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
			}
		}

		private static void ConvertTcvn3InDocument(Document doc)
		{
			string[,] array = new string[30, 2]
			{
				{ "CéNG HßA X· HéI CHñ NGHÜA VIÖT NAM", "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" },
				{ "TH¤NG B\u00b8O", "THÔNG BÁO" },
				{ "QUYÕT §ÞNH", "QUYẾT ĐỊNH" },
				{ "NGHÞ QUYÕT", "NGHỊ QUYẾT" },
				{ "KÕ HO¹CH", "KẾ HOẠCH" },
				{ "B\u00b8O C\u00b8O", "BÁO CÁO" },
				{ "Tê TR×NH", "TỜ TRÌNH" },
				{ "BI£N B¶N", "BIÊN BẢN" },
				{ "C¤NG VIÖC", "CÔNG VIỆC" },
				{ "H¦íNG DÉN", "HƯỚNG DẪN" },
				{ "GIÊN VI£N", "GIẢNG VIÊN" },
				{ "§éc lËp - Tù do - H¹nh phóc", "Độc lập - Tù do - Hạnh phúc" },
				{ "Së GI\u00b8O DôC Vµ §µO T¹O", "SỞ GIÁO DỤC VÀ ĐÀO TẠO" },
				{ "Vµ §µO T¹O", "VÀ ĐÀO TẠO" },
				{ "ngµy", "ngày" },
				{ "th\u00b8ng", "tháng" },
				{ "n\u00a8m", "năm" },
				{ "KÝnh göi", "Kính gửi" },
				{ "N¬i nhËn", "Nơi nhận" },
				{ "Thñ trëng", "Thủ trưởng" },
				{ "Gi\u00b8m ®èc", "Giám đốc" },
				{ "Phã Gi\u00b8m ®èc", "Phó Giám đốc" },
				{ "Chñ tÞch", "Chủ tịch" },
				{ "Phã Chñ tÞch", "Phó Chủ tịch" },
				{ "BÝ th", "Bí thư" },
				{ "Phã BÝ th", "Phó Bí thư" },
				{ "Tæng côm", "Tổng cục" },
				{ "Uû ban", "Ủy ban" },
				{ "Héi ®ång", "Hội đồng" },
				{ "ChÝnh phñ", "Chính phủ" }
			};
			Range range = null;
			try
			{
				range = doc.Content;
				string text = null;
				try
				{
					text = range.Text;
				}
				catch
				{
				}
				for (int i = 0; i < array.GetLength(0); i++)
				{
					if (text == null || text.IndexOf(array[i, 0], StringComparison.Ordinal) >= 0)
					{
						ReplaceText(range, array[i, 0], array[i, 1]);
					}
				}
			}
			finally
			{
				range = null;
			}
		}

		public static void StandardizeToneMarks(Document doc, Action<int, string> onProgress = null)
		{
			if (doc == null)
			{
				return;
			}
			Range range = null;
			try
			{
				range = doc.Content;
				string text = null;
				try
				{
					text = range.Text;
				}
				catch
				{
				}
				using (new ScreenFreezeScope(doc.Application))
				{
					using (new SafeUndoScope(doc.Application, "HNA Văn bản Chuẩn Hóa Dấu Thanh"))
					{
						onProgress?.Invoke(89, "Đang chuẩn hóa dấu thanh vần oa, oe (hòa, thỏa, xòe)...");
						string[,] array = new string[121, 2]
						{
							{ "hoà", "hòa" },
							{ "Hoà", "Hòa" },
							{ "HOÀ", "HÒA" },
							{ "toà", "tòa" },
							{ "Toà", "Tòa" },
							{ "TOÀ", "TÒA" },
							{ "thoả", "thỏa" },
							{ "Thoả", "Thỏa" },
							{ "THOẢ", "THỎA" },
							{ "xoá", "xóa" },
							{ "Xoá", "Xóa" },
							{ "XOÁ", "XÓA" },
							{ "khoá", "khóa" },
							{ "Khoá", "Khóa" },
							{ "KHOÁ", "KHÓA" },
							{ "hoá", "hóa" },
							{ "Hoá", "Hóa" },
							{ "HOÁ", "HÓA" },
							{ "toả", "tỏa" },
							{ "Toả", "Tỏa" },
							{ "TOẢ", "TỎA" },
							{ "doạ", "dọa" },
							{ "Doạ", "Dọa" },
							{ "DOẠ", "DỌA" },
							{ "toạ", "tọa" },
							{ "Toạ", "Tọa" },
							{ "TOẠ", "TỌA" },
							{ "hoạ", "họa" },
							{ "Hoạ", "Họa" },
							{ "HOẠ", "HỌA" },
							{ "loà", "lòa" },
							{ "Loà", "Lòa" },
							{ "LOÀ", "LÒA" },
							{ "loá", "lóa" },
							{ "Loá", "Lóa" },
							{ "LOÁ", "LÓA" },
							{ "xoà", "xòa" },
							{ "Xoà", "Xòa" },
							{ "XOÀ", "XÒA" },
							{ "choã", "chõa" },
							{ "Choã", "Chõa" },
							{ "CHOÃ", "CHÕA" },
							{ "đoá", "đóa" },
							{ "Đoá", "Đóa" },
							{ "ĐOÁ", "ĐÓA" },
							{ "soá", "sóa" },
							{ "Soá", "Sóa" },
							{ "SOÁ", "SÓA" },
							{ "thoa", "thoa" },
							{ "Thoa", "Thoa" },
							{ "thoá", "thóa" },
							{ "Thoá", "Thóa" },
							{ "thoạ", "thọa" },
							{ "Thoạ", "Thọa" },
							{ "chòa", "chòa" },
							{ "Chòa", "Chòa" },
							{ "hỏa", "hỏa" },
							{ "Hỏa", "Hỏa" },
							{ "hoè", "hòe" },
							{ "Hoè", "Hòe" },
							{ "HOÈ", "HÒE" },
							{ "khoẻ", "khỏe" },
							{ "Khoẻ", "Khỏe" },
							{ "KHOẺ", "KHỎE" },
							{ "loè", "lòe" },
							{ "Loè", "Lòe" },
							{ "LOÈ", "LÒE" },
							{ "loé", "lóe" },
							{ "Loé", "Lóe" },
							{ "LOÉ", "LÓE" },
							{ "xoè", "xòe" },
							{ "Xoè", "Xòe" },
							{ "XOÈ", "XÒE" },
							{ "xoé", "xóe" },
							{ "Xoé", "Xóe" },
							{ "XOÉ", "XÓE" },
							{ "chòe", "chòe" },
							{ "Chòe", "Chòe" },
							{ "CHÒE", "CHÒE" },
							{ "chóe", "chóe" },
							{ "Chóe", "Chóe" },
							{ "CHÓE", "CHÓE" },
							{ "nhòe", "nhòe" },
							{ "Nhòe", "Nhòe" },
							{ "NHÒE", "NHÒE" },
							{ "tóe", "tóe" },
							{ "Tóe", "Tóe" },
							{ "TÓE", "TÓE" },
							{ "tòe", "tòe" },
							{ "Tòe", "Tòe" },
							{ "TÒE", "TÒE" },
							{ "oà", "òa" },
							{ "Oà", "Òa" },
							{ "OÀ", "ÒA" },
							{ "oá", "óa" },
							{ "Oá", "Óa" },
							{ "OÁ", "ÓA" },
							{ "oả", "ỏa" },
							{ "Oả", "Ỏa" },
							{ "OẢ", "ỎA" },
							{ "oã", "õa" },
							{ "Oã", "Õa" },
							{ "OÃ", "ÕA" },
							{ "oạ", "ọa" },
							{ "Oạ", "Ọa" },
							{ "OẠ", "ỌA" },
							{ "oè", "òe" },
							{ "Oè", "Òe" },
							{ "OÈ", "ÒE" },
							{ "oé", "óe" },
							{ "Oé", "Óe" },
							{ "OÉ", "ÓE" },
							{ "oẻ", "ỏe" },
							{ "Oẻ", "Ỏe" },
							{ "OẺ", "ỎE" },
							{ "oẽ", "õe" },
							{ "Oẽ", "Õe" },
							{ "OẼ", "ÕE" },
							{ "oẹ", "ọe" },
							{ "Oẹ", "Ọe" },
							{ "OẸ", "ỌE" }
						};
						for (int i = 0; i < array.GetLength(0); i++)
						{
							if (text == null || text.IndexOf(array[i, 0], StringComparison.Ordinal) >= 0)
							{
								ReplaceText(range, array[i, 0], array[i, 1], matchCase: true, matchWholeWord: true);
							}
						}
						onProgress?.Invoke(91, "Đang chuẩn hóa dấu thanh vần uy (thủy, hủy, ủy, tùy)...");
						string[,] array2 = new string[30, 2]
						{
							{ "thuỷ", "thủy" },
							{ "Thuỷ", "Thủy" },
							{ "THUỶ", "THỦY" },
							{ "huỷ", "hủy" },
							{ "Huỷ", "Hủy" },
							{ "HUỶ", "HỦY" },
							{ "uỷ", "ủy" },
							{ "Uỷ", "Ủy" },
							{ "UỶ", "ỦY" },
							{ "luỹ", "lũy" },
							{ "Luỹ", "Lũy" },
							{ "LUỸ", "LŨY" },
							{ "thuỵ", "thụy" },
							{ "Thuỵ", "Thụy" },
							{ "THUỴ", "THỤY" },
							{ "tuỳ", "tùy" },
							{ "Tuỳ", "Tùy" },
							{ "TUỲ", "TÙY" },
							{ "tuý", "túy" },
							{ "Tuý", "Túy" },
							{ "TUÝ", "TÚY" },
							{ "nhuỵ", "nhụy" },
							{ "Nhuỵ", "Nhụy" },
							{ "NHUỴ", "NHỤY" },
							{ "luỵ", "lụy" },
							{ "Luỵ", "Lụy" },
							{ "LUỴ", "LỤY" },
							{ "thuỳ", "thùy" },
							{ "Thuỳ", "Thùy" },
							{ "THUỲ", "THÙY" }
						};
						for (int j = 0; j < array2.GetLength(0); j++)
						{
							if (text == null || text.IndexOf(array2[j, 0], StringComparison.Ordinal) >= 0)
							{
								ReplaceText(range, array2[j, 0], array2[j, 1], matchCase: true, matchWholeWord: true);
							}
						}
						onProgress?.Invoke(94, "Đang sửa lỗi dấu thanh âm đệm (hoàn, toàn, đoàn, khoản)...");
						ApplyClosedSyllableFixes(range);
						onProgress?.Invoke(96, "Đang sửa triệt để dấu thanh âm đầu qu (quản, Quý, quả)...");
						FixCorruptedQuWords(range);
					}
				}
			}
			finally
			{
				range = null;
			}
		}

		public static void ConvertToTraditionalToneMarks(Document doc)
		{
			if (doc == null)
			{
				return;
			}
			using (new ScreenFreezeScope(doc.Application))
			{
				using (new SafeUndoScope(doc.Application, "HNA Văn bản Dấu Thanh Kiểu Cũ"))
				{
					string[,] array = new string[115, 2]
					{
						{ "hòa", "hoà" },
						{ "Hòa", "Hoà" },
						{ "HÒA", "HOÀ" },
						{ "tòa", "toà" },
						{ "Tòa", "Toà" },
						{ "TÒA", "TOÀ" },
						{ "thỏa", "thoả" },
						{ "Thỏa", "Thoả" },
						{ "THỎA", "THOẢ" },
						{ "xóa", "xoá" },
						{ "Xóa", "Xoá" },
						{ "XÓA", "XOÁ" },
						{ "khóa", "khoá" },
						{ "Khóa", "Khoá" },
						{ "KHÓA", "KHOÁ" },
						{ "hóa", "hoá" },
						{ "Hóa", "Hoá" },
						{ "HÓA", "HOÁ" },
						{ "tỏa", "toả" },
						{ "Tỏa", "Toả" },
						{ "TỎA", "TOẢ" },
						{ "dọa", "doạ" },
						{ "Dọa", "Doạ" },
						{ "DỌA", "DOẠ" },
						{ "tọa", "toạ" },
						{ "Tọa", "Toạ" },
						{ "TỌA", "TOẠ" },
						{ "họa", "hoạ" },
						{ "Họa", "Hoạ" },
						{ "HỌA", "HOẠ" },
						{ "lòa", "loà" },
						{ "Lòa", "Loà" },
						{ "LÒA", "LOÀ" },
						{ "lóa", "loá" },
						{ "Lóa", "Loá" },
						{ "LÓA", "LOÁ" },
						{ "xòa", "xoà" },
						{ "Xòa", "Xoà" },
						{ "XÒA", "XOÀ" },
						{ "chõa", "choã" },
						{ "Chõa", "Choã" },
						{ "CHÕA", "CHOÃ" },
						{ "đóa", "đoá" },
						{ "Đóa", "Đoá" },
						{ "ĐÓA", "ĐOÁ" },
						{ "sóa", "soá" },
						{ "Sóa", "Soá" },
						{ "SÓA", "SOÁ" },
						{ "thóa", "thoá" },
						{ "Thóa", "Thoá" },
						{ "thọa", "thoạ" },
						{ "Thọa", "Thoạ" },
						{ "hòe", "hoè" },
						{ "Hòe", "Hoè" },
						{ "HÒE", "HOÈ" },
						{ "khỏe", "khoẻ" },
						{ "Khỏe", "Khoẻ" },
						{ "KHỎE", "KHOẺ" },
						{ "lòe", "loè" },
						{ "Lòe", "Loè" },
						{ "LÒE", "LOÈ" },
						{ "lóe", "loé" },
						{ "Lóe", "Loé" },
						{ "LÓE", "LOÉ" },
						{ "xòe", "xoè" },
						{ "Xòe", "Xoè" },
						{ "XÒE", "XOÈ" },
						{ "xóe", "xoé" },
						{ "Xóe", "Xoé" },
						{ "XÓE", "XOÉ" },
						{ "chòe", "chòe" },
						{ "Chòe", "Chòe" },
						{ "CHÒE", "CHÒE" },
						{ "chóe", "chóe" },
						{ "Chóe", "Chóe" },
						{ "CHÓE", "CHÓE" },
						{ "nhòe", "nhòe" },
						{ "Nhòe", "Nhòe" },
						{ "NHÒE", "NHÒE" },
						{ "tóe", "tóe" },
						{ "Tóe", "Tóe" },
						{ "TÓE", "TÓE" },
						{ "tòe", "tòe" },
						{ "Tòe", "Tòe" },
						{ "TÒE", "TÒE" },
						{ "òa", "oà" },
						{ "Òa", "Oà" },
						{ "ÒA", "OÀ" },
						{ "óa", "oá" },
						{ "Óa", "Oá" },
						{ "ÓA", "OÁ" },
						{ "ỏa", "oả" },
						{ "Ỏa", "Oả" },
						{ "ỎA", "OẢ" },
						{ "õa", "oã" },
						{ "Õa", "Oã" },
						{ "ÕA", "OÃ" },
						{ "ọa", "oạ" },
						{ "Ọa", "Oạ" },
						{ "ỌA", "OẠ" },
						{ "òe", "oè" },
						{ "Òe", "Oè" },
						{ "ÒE", "OÈ" },
						{ "óe", "oé" },
						{ "Óe", "Oé" },
						{ "ÓE", "OÉ" },
						{ "ỏe", "oẻ" },
						{ "Ỏe", "Oẻ" },
						{ "ỎE", "OẺ" },
						{ "õe", "oẽ" },
						{ "Õe", "Oẽ" },
						{ "ÕE", "OẼ" },
						{ "ọe", "oẹ" },
						{ "Ọe", "Oẹ" },
						{ "ỌE", "OẸ" }
					};
					Range content = doc.Content;
					string text = null;
					try
					{
						text = content.Text;
					}
					catch
					{
					}
					for (int i = 0; i < array.GetLength(0); i++)
					{
						if (text == null || text.IndexOf(array[i, 0], StringComparison.Ordinal) >= 0)
						{
							ReplaceText(content, array[i, 0], array[i, 1], matchCase: true, matchWholeWord: true);
						}
					}
					string[,] array2 = new string[30, 2]
					{
						{ "thủy", "thuỷ" },
						{ "Thủy", "Thuỷ" },
						{ "THỦY", "THUỶ" },
						{ "hủy", "huỷ" },
						{ "Hủy", "Huỷ" },
						{ "HỦY", "HUỶ" },
						{ "ủy", "uỷ" },
						{ "Ủy", "Uỷ" },
						{ "ỦY", "UỶ" },
						{ "lũy", "luỹ" },
						{ "Lũy", "Luỹ" },
						{ "LŨY", "LUỸ" },
						{ "thụy", "thuỵ" },
						{ "Thụy", "Thuỵ" },
						{ "THỤY", "THUỴ" },
						{ "tùy", "tuỳ" },
						{ "Tùy", "Tuỳ" },
						{ "TÙY", "TUỲ" },
						{ "túy", "tuý" },
						{ "Túy", "Tuý" },
						{ "TÚY", "TUÝ" },
						{ "nhụy", "nhuỵ" },
						{ "Nhụy", "Nhuỵ" },
						{ "NHỤY", "NHUỴ" },
						{ "lụy", "luỵ" },
						{ "Lụy", "Luỵ" },
						{ "LỤY", "LUỴ" },
						{ "thùy", "thuỳ" },
						{ "Thùy", "Thuỳ" },
						{ "THÙY", "THUỲ" }
					};
					for (int j = 0; j < array2.GetLength(0); j++)
					{
						if (text == null || text.IndexOf(array2[j, 0], StringComparison.Ordinal) >= 0)
						{
							ReplaceText(content, array2[j, 0], array2[j, 1], matchCase: true, matchWholeWord: true);
						}
					}
					ApplyClosedSyllableFixes(content);
					FixCorruptedQuWords(content);
				}
			}
		}

		private static void ApplyClosedSyllableFixes(Range rng)
		{
			string[,] array = new string[62, 2]
			{
				{ "hòan", "hoàn" },
				{ "Hòan", "Hoàn" },
				{ "HÒAN", "HOÀN" },
				{ "tòan", "toàn" },
				{ "Tòan", "Toàn" },
				{ "TÒAN", "TOÀN" },
				{ "đòan", "đoàn" },
				{ "Đòan", "Đoàn" },
				{ "ĐÒAN", "ĐOÀN" },
				{ "khỏan", "khoản" },
				{ "Khỏan", "Khoản" },
				{ "KHỎAN", "KHOẢN" },
				{ "lọai", "loại" },
				{ "Lọai", "Loại" },
				{ "LỌAI", "LOẠI" },
				{ "ngọai", "ngoại" },
				{ "Ngọai", "Ngoại" },
				{ "NGỌAI", "NGOẠI" },
				{ "tóan", "toán" },
				{ "Tóan", "Toán" },
				{ "TÓAN", "TOÁN" },
				{ "thóat", "thoát" },
				{ "Thóat", "Thoát" },
				{ "THÓAT", "THOÁT" },
				{ "họat", "hoạt" },
				{ "Họat", "Hoạt" },
				{ "HỌAT", "HOẠT" },
				{ "thọai", "thoại" },
				{ "Thọai", "Thoại" },
				{ "THỌAI", "THOẠI" },
				{ "lọat", "loạt" },
				{ "Lọat", "Loạt" },
				{ "LỌAT", "LOẠT" },
				{ "đọan", "đoạn" },
				{ "Đọan", "Đoạn" },
				{ "ĐỌAN", "ĐOẠN" },
				{ "khóan", "khoán" },
				{ "Khóan", "Khoán" },
				{ "KHÓAN", "KHOÁN" },
				{ "xòai", "xoài" },
				{ "Xòai", "Xoài" },
				{ "XÒAI", "XOÀI" },
				{ "khóai", "khoái" },
				{ "Khóai", "Khoái" },
				{ "KHÓAI", "KHOÁI" },
				{ "hóan", "hoán" },
				{ "Hóan", "Hoán" },
				{ "HÓAN", "HOÁN" },
				{ "hóang", "hoáng" },
				{ "Hóang", "Hoáng" },
				{ "khóang", "khoáng" },
				{ "Khóang", "Khoáng" },
				{ "thóang", "thoáng" },
				{ "Thóang", "Thoáng" },
				{ "khỏang", "khoảng" },
				{ "Khỏang", "Khoảng" },
				{ "hỏang", "hoảng" },
				{ "Hỏang", "Hoảng" },
				{ "túyp", "tuýp" },
				{ "Túyp", "Tuýp" },
				{ "súyt", "suýt" },
				{ "Súyt", "Suýt" }
			};
			string text = null;
			try
			{
				text = rng?.Text;
			}
			catch
			{
			}
			for (int i = 0; i < array.GetLength(0); i++)
			{
				if (text == null || text.IndexOf(array[i, 0], StringComparison.Ordinal) >= 0)
				{
					ReplaceText(rng, array[i, 0], array[i, 1], matchCase: true);
				}
			}
		}

		private static void FixCorruptedQuWords(Range rng)
		{
			string[,] array = new string[77, 2]
			{
				{ "qủan", "quản" },
				{ "Qủan", "Quản" },
				{ "QỦAN", "QUẢN" },
				{ "Qúy", "Quý" },
				{ "qúy", "quý" },
				{ "QÚY", "QUÝ" },
				{ "Qùy", "Quỳ" },
				{ "qùy", "quỳ" },
				{ "QÙY", "QUỲ" },
				{ "Qủy", "Quỷ" },
				{ "qủy", "quỷ" },
				{ "QỦY", "QUỶ" },
				{ "Qũy", "Quỹ" },
				{ "qũy", "quỹ" },
				{ "QŨY", "QUỸ" },
				{ "Qụy", "Quỵ" },
				{ "qụy", "quỵ" },
				{ "QỤY", "QUỴ" },
				{ "qủa", "quả" },
				{ "Qủa", "Quả" },
				{ "QỦA", "QUẢ" },
				{ "qúan", "quán" },
				{ "Qúan", "Quán" },
				{ "QÚAN", "QUÁN" },
				{ "qùa", "quà" },
				{ "Qùa", "Quà" },
				{ "QÙA", "QUÀ" },
				{ "qúa", "quá" },
				{ "Qúa", "Quá" },
				{ "QÚA", "QUÁ" },
				{ "qũa", "quã" },
				{ "Qũa", "Quã" },
				{ "QŨA", "QUÃ" },
				{ "qụa", "quạ" },
				{ "Qụa", "Quạ" },
				{ "QỤA", "QUẠ" },
				{ "qủang", "quảng" },
				{ "Qủang", "Quảng" },
				{ "QỦANG", "QUẢNG" },
				{ "qúang", "quáng" },
				{ "Qúang", "Quáng" },
				{ "QÚANG", "QUÁNG" },
				{ "qùang", "quàng" },
				{ "Qùang", "Quàng" },
				{ "QÙANG", "QUÀNG" },
				{ "qũang", "quãng" },
				{ "Qũang", "Quãng" },
				{ "QŨANG", "QUÃNG" },
				{ "qụang", "quạng" },
				{ "Qụang", "Quạng" },
				{ "QỤANG", "QUẠNG" },
				{ "qúat", "quát" },
				{ "Qúat", "Quát" },
				{ "QÚAT", "QUÁT" },
				{ "qụat", "quạt" },
				{ "Qụat", "Quạt" },
				{ "QỤAT", "QUẠT" },
				{ "qúanh", "quánh" },
				{ "Qúanh", "Quánh" },
				{ "qùanh", "quành" },
				{ "Qùanh", "Quành" },
				{ "qủanh", "quảnh" },
				{ "Qủanh", "Quảnh" },
				{ "qụanh", "quạnh" },
				{ "Qụanh", "Quạnh" },
				{ "qúam", "quám" },
				{ "qủam", "quảm" },
				{ "qúap", "quáp" },
				{ "qụap", "quạp" },
				{ "qúe", "qué" },
				{ "Qúe", "Qué" },
				{ "qùe", "què" },
				{ "Qùe", "Què" },
				{ "qủe", "quẻ" },
				{ "Qủe", "Quẻ" },
				{ "qụe", "quẹ" },
				{ "Qụe", "Quẹ" }
			};
			string text = null;
			try
			{
				text = rng?.Text;
			}
			catch
			{
			}
			for (int i = 0; i < array.GetLength(0); i++)
			{
				if (text == null || text.IndexOf(array[i, 0], StringComparison.Ordinal) >= 0)
				{
					ReplaceText(rng, array[i, 0], array[i, 1], matchCase: true);
				}
			}
		}

		private static string RemoveVietnameseDiacritics(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return text;
			}
			string[] array = new string[15]
			{
				"aAeEoOuUiIdDyY", "áàạảãâấầậẩẫăắằặẳẵ", "ÁÀẠẢÃÂẤẦẬẨẪĂẮẰẶẲẴ", "éèẹẻẽêếềệểễ", "ÉÈẸẺẼÊẾỀỆỂỄ", "óòọỏõôốồộổỗơớờợởỡ", "ÓÒỌỎÕÔỐỒỘỔỖƠỚỜỢỞỠ", "úùụủũưứừựửữ", "ÚÙỤỦŨƯỨỪỰỬỮ", "íìịỉĩ",
				"ÍÌỊỈĨ", "đ", "Đ", "ýỳỵỷỹ", "ÝỲỴỶỸ"
			};
			for (int i = 1; i < array.Length; i++)
			{
				for (int j = 0; j < array[i].Length; j++)
				{
					text = text.Replace(array[i][j], array[0][i - 1]);
				}
			}
			return text;
		}

		public static void InsertCalloutBox(Application app, string text, bool isRed, float widthMm = 36f, float heightMm = 8.5f)
		{
			if (app == null || app.Documents.Count == 0)
			{
				return;
			}
			Selection selection = app.Selection;
			if (selection == null)
			{
				return;
			}
			using (new SafeUndoScope(app, "HNA Văn bản Chèn Dấu Chỉ Độ Mật/Khẩn"))
			{
				try
				{
					float num = 0f;
					float num2 = 0f;
					try
					{
						num = Convert.ToSingle((dynamic)selection.get_Information(WdInformation.wdHorizontalPositionRelativeToPage));
						num2 = Convert.ToSingle((dynamic)selection.get_Information(WdInformation.wdVerticalPositionRelativeToPage));
					}
					catch
					{
					}
					if (num <= 0f)
					{
						num = UnitConverter.MmToPt(30f);
					}
					if (num2 <= 0f)
					{
						num2 = UnitConverter.MmToPt(25f);
					}
					Shapes shapes = app.ActiveDocument.Shapes;
					float left = num;
					float top = num2;
					float width = UnitConverter.MmToPt(widthMm);
					float height = UnitConverter.MmToPt(heightMm);
					object Anchor = Missing.Value;
					Shape shape = shapes.AddShape(1, left, top, width, height, ref Anchor);
					shape.WrapFormat.Type = WdWrapType.wdWrapNone;
					shape.Fill.Solid();
					shape.Fill.ForeColor.RGB = 16777215;
					shape.Line.ForeColor.RGB = (isRed ? 255 : 0);
					shape.Line.Weight = 1f;
					TextFrame textFrame = shape.TextFrame;
					textFrame.MarginTop = 0f;
					textFrame.MarginBottom = 0f;
					textFrame.MarginLeft = 0f;
					textFrame.MarginRight = 0f;
					Range textRange = textFrame.TextRange;
					textRange.Text = text;
					textRange.Font.Name = "Times New Roman";
					textRange.Font.Size = 13f;
					textRange.Font.Bold = 1;
					textRange.Font.Color = (isRed ? WdColor.wdColorRed : WdColor.wdColorBlack);
					textRange.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					textRange.ParagraphFormat.SpaceBefore = 0f;
					textRange.ParagraphFormat.SpaceAfter = 0f;
					textRange.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					object Replace = Missing.Value;
					shape.Select(ref Replace);
				}
				catch
				{
				}
			}
		}

		public static void InsertDocTitle(Selection sel, string title, string subject, HnaVB.Core.Models.RulePackConfig config = null)
		{
			if (sel == null)
			{
				return;
			}
			object obj = sel.get_Information(WdInformation.wdWithInTable);
			bool flag = default(bool);
			int num;
			if (obj is bool)
			{
				flag = (bool)obj;
				num = 1;
			}
			else
			{
				num = 0;
			}
			if (((uint)num & (flag ? 1u : 0u)) != 0)
			{
				try
				{
					Range range = sel.Tables[1].Range;
					object Direction = WdCollapseDirection.wdCollapseEnd;
					range.Collapse(ref Direction);
					if (range.End >= sel.Document.Content.End - 2)
					{
						range.InsertParagraphAfter();
						range.Collapse(ref Direction);
					}
					range.Select();
					sel = sel.Application.Selection;
				}
				catch
				{
				}
			}
			using (new SafeUndoScope(sel.Application, "HNA Văn bản Chèn Tên Loại Văn Bản"))
			{
				Range range2 = sel.Range;
				range2.Text = title + "\r\n" + (string.IsNullOrEmpty(subject) ? "" : (subject + "\r\n"));
				Paragraph paragraph = range2.Paragraphs[1];
				paragraph.Range.Font.Name = "Times New Roman";
				paragraph.Range.Font.Size = config?.SizeTenLoai ?? 14f;
				paragraph.Range.Font.Bold = (config?.BoldTenLoai ?? true) ? 1 : 0;
				paragraph.Range.Font.Italic = (config?.ItalicTenLoai ?? false) ? 1 : 0;
				paragraph.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				paragraph.Range.ParagraphFormat.SpaceBefore = 6f;
				paragraph.Range.ParagraphFormat.SpaceAfter = 3f;
				if (!string.IsNullOrEmpty(subject) && range2.Paragraphs.Count >= 2)
				{
					Paragraph paragraph2 = range2.Paragraphs[2];
					paragraph2.Range.Font.Name = "Times New Roman";
					paragraph2.Range.Font.Size = config?.SizeTrichYeu ?? 13f;
					paragraph2.Range.Font.Bold = (config?.BoldTrichYeu ?? true) ? 1 : 0;
					paragraph2.Range.Font.Italic = (config?.ItalicTrichYeu ?? true) ? 1 : 0;
					paragraph2.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					paragraph2.Range.ParagraphFormat.SpaceBefore = 0f;
					paragraph2.Range.ParagraphFormat.SpaceAfter = 6f;
				}
				object Direction2 = WdCollapseDirection.wdCollapseEnd;
				range2.Collapse(ref Direction2);
			}
		}

		public static void InsertCustomSignature(Selection sel, string noiNhanText, string signerTitle, string signerName)
		{
			if (sel == null)
			{
				return;
			}
			Document document = sel.Document;
			if (document == null)
			{
				return;
			}
			using (new SafeUndoScope(sel.Application, "HNA Văn bản Chèn Khung Chữ Ký & Nơi Nhận"))
			{
				ProfileModel profile = ND30Rules.CreateProfile();
				SignerProfile signer = new SignerProfile
				{
					Position = (signerTitle ?? "CHỦ TỊCH"),
					FullName = (signerName ?? "Họ và tên")
				};
				RecipientProfile recipient = new RecipientProfile
				{
					Content = (string.IsNullOrEmpty(noiNhanText) ? "- Như trên;\r\n- Lưu: VT." : noiNhanText)
				};
				SignerBlockBuilder.InsertOrUpdateSignerTable(document, profile, signer, recipient);
			}
		}

		public static void InsertCustomHeader(Selection sel, string upperOrgan, string lowerOrgan, string docNum, string locationDate, bool isParty, bool isMilitary)
		{
			if (sel == null)
			{
				return;
			}
			Document document = sel.Document;
			if (document == null)
			{
				return;
			}
			using (new SafeUndoScope(sel.Application, "HNA Văn bản Chèn Khung Tiêu Đề Cơ Quan"))
			{
				ProfileModel profile = (isParty ? HD05Rules.CreateProfile() : ((!isMilitary) ? ND30Rules.CreateProfile() : TT68Rules.CreateProfile()));
				AgencyProfile agency = new AgencyProfile
				{
					ParentAgency = (upperOrgan ?? ""),
					AgencyName = (lowerOrgan ?? ""),
					Location = ""
				};
				Table table = NationalHeaderBuilder.InsertOrUpdateHeaderTable(document, profile, agency, docNum, locationDate);
				if (table == null)
				{
					return;
				}
				try
				{
					Range range = table.Range;
					object Direction = WdCollapseDirection.wdCollapseEnd;
					range.Collapse(ref Direction);
					if (range.End >= document.Content.End - 2)
					{
						range.InsertParagraphAfter();
						range.Collapse(ref Direction);
					}
					range.Select();
				}
				catch
				{
				}
			}
		}

		public static void InsertYouthUnionHeader(Selection sel, string upperOrgan, string lowerOrgan, string docNum, string locationDate)
		{
			if (sel == null)
			{
				return;
			}
			Document document = sel.Document;
			if (document == null)
			{
				return;
			}
			using (new SafeUndoScope(sel.Application, "HNA Văn bản Chèn Khối Đầu Văn Bản Đoàn"))
			{
				ProfileModel profile = HD29Rules.CreateProfile();
				AgencyProfile agency = new AgencyProfile
				{
					ParentAgency = (upperOrgan ?? ""),
					AgencyName = (lowerOrgan ?? "BCH ĐOÀN..."),
					Location = ""
				};
				Table table = NationalHeaderBuilder.InsertOrUpdateHeaderTable(document, profile, agency, docNum, locationDate);
				if (table == null)
				{
					return;
				}
				try
				{
					Range range = table.Range;
					object Direction = WdCollapseDirection.wdCollapseEnd;
					range.Collapse(ref Direction);
					if (range.End >= document.Content.End - 2)
					{
						range.InsertParagraphAfter();
						range.Collapse(ref Direction);
					}
					range.Select();
				}
				catch
				{
				}
			}
		}

		public static void InsertPersonalMottoHeader(Selection sel, string locationDate = null)
		{
			if (sel == null)
			{
				return;
			}
			using (new SafeUndoScope(sel.Application, "HNA Văn bản Chèn Tiêu Ngữ Đơn Từ Cá Nhân"))
			{
				Range range = sel.Range;
				string text = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\r\nĐộc lập - Tự do - Hạnh phúc\r\n";
				if (!string.IsNullOrEmpty(locationDate))
				{
					text = text + locationDate + "\r\n";
				}
				range.Text = text;
				Paragraph paragraph = range.Paragraphs[1];
				paragraph.Range.Font.Name = "Times New Roman";
				paragraph.Range.Font.Size = 12f;
				paragraph.Range.Font.Bold = 1;
				paragraph.Range.Font.Underline = WdUnderline.wdUnderlineNone;
				paragraph.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				paragraph.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				paragraph.Range.ParagraphFormat.SpaceBefore = 0f;
				paragraph.Range.ParagraphFormat.SpaceAfter = 0f;
				Paragraph paragraph2 = range.Paragraphs[2];
				paragraph2.Range.Font.Name = "Times New Roman";
				paragraph2.Range.Font.Size = 13f;
				paragraph2.Range.Font.Bold = 1;
				paragraph2.Range.Font.Underline = WdUnderline.wdUnderlineNone;
				paragraph2.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				paragraph2.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				paragraph2.Range.ParagraphFormat.SpaceBefore = 0f;
				paragraph2.Range.ParagraphFormat.SpaceAfter = 6f;
				UnderlineFormatter.EnsurePersonalMottoShapeLine(sel.Document, paragraph2);
				if (!string.IsNullOrEmpty(locationDate) && range.Paragraphs.Count >= 3)
				{
					Paragraph paragraph3 = range.Paragraphs[3];
					paragraph3.Range.Font.Name = "Times New Roman";
					paragraph3.Range.Font.Size = 13f;
					paragraph3.Range.Font.Italic = 1;
					paragraph3.Range.Font.Underline = WdUnderline.wdUnderlineNone;
					paragraph3.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphRight;
					paragraph3.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph3.Range.ParagraphFormat.SpaceBefore = 0f;
					paragraph3.Range.ParagraphFormat.SpaceAfter = 6f;
				}
				object Direction = WdCollapseDirection.wdCollapseEnd;
				range.Collapse(ref Direction);
			}
		}

		public static void InsertFooterAgencyInfo(Document doc, Selection sel = null, string customInfo = null)
		{
			if (doc == null)
			{
				return;
			}
			using (new SafeUndoScope(doc.Application, "HNA Văn bản Chèn Thông Tin Chân Trang Cơ Quan"))
			{
				string text = customInfo;
				if (string.IsNullOrEmpty(text))
				{
					text = "Địa chỉ: ...; Điện thoại: ...; Fax: ...; Email: ...; Website: ...";
				}
				try
				{
					if (doc.Sections.Count > 0)
					{
						Section section = doc.Sections[1];
						section.PageSetup.DifferentFirstPageHeaderFooter = -1;
						Range range = section.Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range;
						range.Text = text;
						range.Font.Name = "Times New Roman";
						range.Font.Size = 11f;
						range.Font.Bold = 0;
						range.Font.Italic = 0;
						range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
						range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						range.ParagraphFormat.SpaceBefore = 4f;
						range.ParagraphFormat.SpaceAfter = 0f;
						try
						{
							Border border = range.ParagraphFormat.Borders[WdBorderType.wdBorderTop];
							border.LineStyle = WdLineStyle.wdLineStyleSingle;
							border.LineWidth = WdLineWidth.wdLineWidth050pt;
							border.Color = WdColor.wdColorAutomatic;
							return;
						}
						catch
						{
							return;
						}
					}
				}
				catch
				{
				}
				if (sel != null)
				{
					Range range2 = sel.Range;
					range2.Text = text + "\r\n";
					range2.Font.Name = "Times New Roman";
					range2.Font.Size = 11f;
					range2.Font.Bold = 0;
					range2.Font.Italic = 0;
					range2.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
					range2.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					range2.ParagraphFormat.SpaceBefore = 4f;
					range2.ParagraphFormat.SpaceAfter = 0f;
					try
					{
						Border border2 = range2.ParagraphFormat.Borders[WdBorderType.wdBorderTop];
						border2.LineStyle = WdLineStyle.wdLineStyleSingle;
						border2.LineWidth = WdLineWidth.wdLineWidth050pt;
						border2.Color = WdColor.wdColorAutomatic;
						return;
					}
					catch
					{
						return;
					}
				}
			}
		}

		public static bool OpenTemplate(Application app, string templateFileName, out string errorMessage)
		{
			errorMessage = null;
			if (app == null)
			{
				errorMessage = "Ứng dụng Word chưa sẵn sàng.";
				return false;
			}
			string text = null;
			try
			{
				if (!string.IsNullOrEmpty(templateFileName) && Path.IsPathRooted(templateFileName) && File.Exists(templateFileName))
				{
					text = Path.GetFullPath(templateFileName);
				}
			}
			catch
			{
			}
			if (string.IsNullOrEmpty(text))
			{
				string directoryName = Constants.InstallDirectory;
				string text2 = Path.Combine(Constants.AppDataDirectory, "user_templates");
				string fileName = Path.GetFileName(templateFileName);
				string[] array = new string[9]
				{
					text2,
					Path.Combine(directoryName, "templates"),
					Path.Combine(Constants.ProgramDirectory, "templates"),
					Path.Combine(Constants.AppDataDirectory, "templates"),
					Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "templates"),
					Path.Combine(directoryName, "..", "templates"),
					Path.Combine(directoryName, "..", "..", "templates"),
					"d:\\HnaVB\\templates",
					directoryName
				};
				foreach (string text3 in array)
				{
					try
					{
						if (!string.IsNullOrEmpty(text3) && Directory.Exists(text3))
						{
							string path = Path.Combine(text3, templateFileName);
							if (File.Exists(path))
							{
								text = Path.GetFullPath(path);
								break;
							}
							string path2 = Path.Combine(text3, "CAND", fileName);
							if (File.Exists(path2))
							{
								text = Path.GetFullPath(path2);
								break;
							}
							string[] files = Directory.GetFiles(text3, fileName, SearchOption.AllDirectories);
							if (files != null && files.Length != 0)
							{
								text = Path.GetFullPath(files[0]);
								break;
							}
						}
					}
					catch
					{
					}
				}
			}
			if (!string.IsNullOrEmpty(text) && File.Exists(text))
			{
				try
				{
					Documents documents = app.Documents;
					object Template = text;
					object NewTemplate = Missing.Value;
					object DocumentType = Missing.Value;
					object Visible = Missing.Value;
					documents.Add(ref Template, ref NewTemplate, ref DocumentType, ref Visible);
					return true;
				}
				catch (Exception ex)
				{
					errorMessage = "Không thể mở biểu mẫu: " + ex.Message;
					return false;
				}
			}
			errorMessage = "Không tìm thấy tệp biểu mẫu '" + templateFileName + "' trong thư mục templates.";
			return false;
		}

		private static bool HasNonAuditReply(Comment comment)
		{
			Comments comments = null;
			try
			{
				try
				{
					comments = comment.GetType().InvokeMember("Replies", BindingFlags.GetProperty, null, comment, null) as Comments;
				}
				catch (TargetInvocationException ex)
				{
					if (ex.InnerException is COMException ex2 && (ex2.ErrorCode == -2147352573 || ex2.ErrorCode == -2147352570))
					{
						return false;
					}
					throw;
				}
				catch (COMException ex3)
				{
					if (ex3.ErrorCode == -2147352573 || ex3.ErrorCode == -2147352570)
					{
						return false;
					}
					throw;
				}
				catch (MissingMemberException)
				{
					return false;
				}
				if (comments == null)
				{
					throw new InvalidOperationException("Không đọc được phần trả lời; giữ lại nhận xét để tránh mất nội dung.");
				}
				int count = comments.Count;
				for (int i = 1; i <= count; i++)
				{
					Comment comment2 = null;
					Range range = null;
					try
					{
						comment2 = comments[i];
						range = comment2.Range;
						if (!HnaVB.WordEngine.Interop.DocMark.IsOwnComment(range.Text))
						{
							return true;
						}
					}
					finally
					{
						if (range != null)
						{
							Marshal.ReleaseComObject(range);
						}
						if (comment2 != null)
						{
							Marshal.ReleaseComObject(comment2);
						}
					}
				}
				return false;
			}
			finally
			{
				if (comments != null)
				{
					Marshal.ReleaseComObject(comments);
				}
			}
		}

		public static int DeleteDocumentComments(Document doc, bool onlyHnaVBAudit, out int failed)
		{
			int keptWithReplies;
			return DeleteDocumentComments(doc, onlyHnaVBAudit, out failed, out keptWithReplies);
		}

		public static int DeleteDocumentComments(Document doc, bool onlyHnaVBAudit, out int failed, out int keptWithReplies)
		{
			failed = 0;
			keptWithReplies = 0;
			if (doc == null)
			{
				throw new ArgumentNullException("doc");
			}
			if (doc.ProtectionType != WdProtectionType.wdNoProtection)
			{
				throw new InvalidOperationException("Tài liệu đang được bảo vệ. Hãy bỏ bảo vệ tài liệu trước khi xóa nhận xét.");
			}
			int num = 0;
			Comments comments = null;
			try
			{
				comments = doc.Comments;
				int count = comments.Count;
				if (count == 0)
				{
					return 0;
				}
				using (new SafeUndoScope(doc.Application, "HNA Văn bản Xóa Nhận Xét"))
				{
					OperationProgress.Expect(count);
					for (int num2 = count; num2 >= 1; num2--)
					{
						OperationProgress.Step("Đang xóa nhận xét...");
						Comment comment = null;
						Range range = null;
						try
						{
							comment = comments[num2];
							if (!onlyHnaVBAudit)
							{
								goto IL_00b8;
							}
							range = comment.Range;
							if (HnaVB.WordEngine.Interop.DocMark.IsOwnComment(range.Text))
							{
								if (!HasNonAuditReply(comment))
								{
									goto IL_00b8;
								}
								keptWithReplies++;
							}
							goto end_IL_0074;
							IL_00b8:
							comment.Delete();
							num++;
							end_IL_0074:;
						}
						catch
						{
							failed++;
						}
						finally
						{
							if (range != null)
							{
								Marshal.ReleaseComObject(range);
							}
							if (comment != null)
							{
								Marshal.ReleaseComObject(comment);
							}
						}
					}
				}
				return num;
			}
			finally
			{
				if (comments != null)
				{
					Marshal.ReleaseComObject(comments);
				}
			}
		}

		public static string AuditDocument(Document doc, RulePackType rulePack)
		{
			int issueCount;
			int incompleteCount;
			return AuditDocument(doc, rulePack, out issueCount, out incompleteCount);
		}

		public static string AuditDocument(Document doc, RulePackType rulePack, out int issueCount, out int incompleteCount, UserPersonalization personalization = null)
		{
			issueCount = (incompleteCount = 0);
			if (doc == null)
			{
				incompleteCount = 1;
				return "Không có tài liệu nào đang mở.";
			}
			RuleEngine ruleEngine = new RuleEngine(ND30Rules.CreateProfile(), personalization ?? new JsonProfileRepository().LoadPersonalization());
			ruleEngine.SetActiveProfile(rulePack);
			ProfileModel activeProfile = ruleEngine.ActiveProfile;
			StringBuilder sb = new StringBuilder();
			sb.AppendLine("=== BÁO CÁO RÀ SOÁT THỂ THỨC HNA Văn bản ===");
			sb.AppendLine("Quy chuẩn kiểm tra: " + RulePackTraits.GetSourceTitle(rulePack));
			sb.AppendLine("Thời gian rà soát: " + DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss"));
			sb.AppendLine("--------------------------------------------------");
			int passCount = 0;
			int warningCount = 0;
			int commentsAdded = 0;
			int unreadable = 0;
			int commentFailures = 0;
			int num = 0;
			int num2 = 0;
			sb.AppendLine("Đối chiếu lề và kiểu chữ với cấu hình hiệu lực của quy chuẩn đang chọn (bao gồm cá nhân hóa).");
			sb.AppendLine("Phạm vi: khổ giấy/lề từng section, font các đoạn trong thân tài liệu và các dấu hiệu thể thức được nhận diện. Không kết luận thay cho kiểm định pháp lý đầy đủ.");
			HashSet<string> existingComments = new HashSet<string>(StringComparer.Ordinal);
			try
			{
				foreach (Comment comment in doc.Comments)
				{
					try
					{
						existingComments.Add(comment.Scope.Start + "|" + (comment.Range.Text ?? "").TrimEnd('\r', '\a'));
					}
					finally
					{
						Marshal.ReleaseComObject(comment);
					}
				}
			}
			catch
			{
				unreadable++;
			}
			Action<Range, string> action = delegate(Range rng, string msg)
			{
				try
				{
					sb.AppendLine(" [CẦN KIỂM TRA] Vị trí " + rng.Start + ": " + msg);
					string text4 = HnaVB.WordEngine.Interop.DocMark.CommentPrefix + msg;
					string item = rng.Start + "|" + text4;
					if (!existingComments.Contains(item))
					{
						Comments comments = rng.Document.Comments;
						object Text = text4;
						Marshal.ReleaseComObject(comments.Add(rng, ref Text));
						existingComments.Add(item);
						commentsAdded++;
					}
				}
				catch
				{
					commentFailures++;
				}
			};
			for (int num3 = 1; num3 <= doc.Sections.Count; num3++)
			{
				OperationProgress.Step();
				Section comObj = null;
				PageSetup comObj2 = null;
				Range comObj3 = null;
				try
				{
					comObj = doc.Sections[num3];
					comObj2 = comObj.PageSetup;
					comObj3 = comObj.Range.Duplicate;
					Range range = comObj3;
					object Direction = WdCollapseDirection.wdCollapseStart;
					range.Collapse(ref Direction);
					bool flag = Math.Abs(Math.Min(comObj2.PageWidth, comObj2.PageHeight) - UnitConverter.MmToPt(210f)) < 5f && Math.Abs(Math.Max(comObj2.PageWidth, comObj2.PageHeight) - UnitConverter.MmToPt(297f)) < 5f;
					bool flag2 = Math.Abs(Math.Min(comObj2.PageWidth, comObj2.PageHeight) - UnitConverter.MmToPt(148f)) < 5f && Math.Abs(Math.Max(comObj2.PageWidth, comObj2.PageHeight) - UnitConverter.MmToPt(210f)) < 5f;
					bool flag3;
					switch (rulePack)
					{
					case RulePackType.HD05_VPTW:
						flag3 = string.Equals(activeProfile.PageSetup.PaperSizeName, "A5", StringComparison.OrdinalIgnoreCase);
						break;
					case RulePackType.HD29_TWDTN:
						flag3 = true;
						break;
					default:
						flag3 = false;
						break;
					}
					bool flag4 = flag3;
					if (flag || (flag2 && flag4))
					{
						passCount++;
					}
					else
					{
						warningCount++;
						action(comObj3, "Section " + num3 + ": khổ giấy chưa khớp cấu hình A4/A5 áp dụng.");
					}
					LayoutPreset pageSetup = activeProfile.PageSetup;
					bool flag5 = Math.Abs(comObj2.TopMargin - pageSetup.MarginTopPt) <= UnitConverter.MmToPt(2f) && Math.Abs(comObj2.BottomMargin - pageSetup.MarginBottomPt) <= UnitConverter.MmToPt(2f) && Math.Abs(comObj2.LeftMargin - pageSetup.MarginLeftPt) <= UnitConverter.MmToPt(2f) && Math.Abs(comObj2.RightMargin - pageSetup.MarginRightPt) <= UnitConverter.MmToPt(2f);
					string text = $"Section {num3}: lề trên/dưới/trái/phải {UnitConverter.PtToMm(comObj2.TopMargin):F1}/{UnitConverter.PtToMm(comObj2.BottomMargin):F1}/{UnitConverter.PtToMm(comObj2.LeftMargin):F1}/{UnitConverter.PtToMm(comObj2.RightMargin):F1} mm; cấu hình hiệu lực {UnitConverter.PtToMm(pageSetup.MarginTopPt):F1}/{UnitConverter.PtToMm(pageSetup.MarginBottomPt):F1}/{UnitConverter.PtToMm(pageSetup.MarginLeftPt):F1}/{UnitConverter.PtToMm(pageSetup.MarginRightPt):F1} mm.";
					if (flag5)
					{
						passCount++;
						sb.AppendLine(" [ĐẠT] " + text);
					}
					else
					{
						warningCount++;
						action(comObj3, text);
					}
					num2++;
				}
				catch (OperationCanceledException)
				{
					throw;
				}
				catch
				{
					unreadable++;
				}
				finally
				{
					ComReleaser.Release(ref comObj3);
					ComReleaser.Release(ref comObj2);
					ComReleaser.Release(ref comObj);
				}
			}
			try
			{
				foreach (Table table in doc.Tables)
				{
					OperationProgress.Step();
					for (int num4 = 1; num4 <= table.Rows.Count; num4++)
					{
						for (int num5 = 1; num5 <= table.Columns.Count; num5++)
						{
							try
							{
								Cell cell = table.Cell(num4, num5);
								string text2 = RemoveVietnameseDiacritics((cell.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim()).ToUpperInvariant();
								if ((text2.Contains("CONG HOA XA HOI") || text2.Contains("DANG CONG SAN") || text2.Contains("DOAN TNCS HO CHI MINH")) && cell.Range.Font.Bold == 0 && activeProfile.GetComponentStyle((!text2.Contains("DANG CONG SAN")) ? SemanticRole.NationalHeader : SemanticRole.PartyHeader).Bold)
								{
									warningCount++;
									action(cell.Range, "Quốc hiệu / Tiêu đề Đảng, Đoàn phải in đậm (Bold), in hoa toàn bộ.");
								}
								if ((text2.Contains("DOC LAP - TU DO") || text2.Contains("DOC LAP")) && cell.Range.Font.Bold == 0 && activeProfile.GetComponentStyle(SemanticRole.Motto).Bold)
								{
									warningCount++;
									action(cell.Range, "Tiêu ngữ phải in đậm, chữ cái đầu viết hoa, có gạch nối cách đều (Độc lập - Tự do - Hạnh phúc).");
								}
								if (text2.Contains("SO :"))
								{
									warningCount++;
									action(cell.Range, "Không để dấu cách trước dấu hai chấm ở số văn bản (viết đúng: 'Số:').");
								}
								if (text2.Contains("NGAY") && text2.Contains("THANG") && text2.Contains("NAM") && cell.Range.Font.Italic == 0 && activeProfile.GetComponentStyle(SemanticRole.DocumentDate).Italic)
								{
									warningCount++;
									action(cell.Range, "Địa danh và ngày tháng năm phải in nghiêng (Italic), chữ thường, cỡ 13-14pt.");
								}
							}
							catch (OperationCanceledException)
							{
								throw;
							}
							catch
							{
								unreadable++;
							}
						}
					}
				}
			}
			catch (OperationCanceledException)
			{
				throw;
			}
			catch
			{
				unreadable++;
			}
			try
			{
				int count = doc.Paragraphs.Count;
				for (int num6 = 1; num6 <= count; num6++)
				{
					OperationProgress.Step();
					try
					{
						Paragraph paragraph = doc.Paragraphs[num6];
						string text3 = RemoveVietnameseDiacritics((paragraph.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim()).ToUpperInvariant();
						num++;
						if (text3.Length > 2)
						{
							if (!AuditFontMatches(paragraph.Range, activeProfile.Typography.FontName))
							{
								warningCount++;
								action(paragraph.Range, $"Đoạn {num6}: phông chữ chưa khớp cấu hình {activeProfile.Typography.FontName}.");
							}
							if ((text3 == "QUYET DINH" || text3.StartsWith("QUYET DINH ") || text3 == "NGHI QUYET" || text3.StartsWith("NGHI QUYET ") || text3 == "TO TRINH" || text3.StartsWith("TO TRINH ") || text3 == "KE HOACH" || text3.StartsWith("KE HOACH ")) && paragraph.Range.Font.Bold == 0 && activeProfile.GetComponentStyle(SemanticRole.DocumentType).Bold)
							{
								warningCount++;
								action(paragraph.Range, "Tên loại văn bản phải in đậm (Bold), căn giữa.");
							}
							if (rulePack != RulePackType.HD29_TWDTN && text3.StartsWith("NOI NHAN") && ((paragraph.Range.Font.Italic == 0 && activeProfile.GetComponentStyle(SemanticRole.RecipientHeader).Italic) || (paragraph.Range.Font.Bold == 0 && activeProfile.GetComponentStyle(SemanticRole.RecipientHeader).Bold)))
							{
								warningCount++;
								action(paragraph.Range, "Từ 'Nơi nhận:' phải in đậm và nghiêng (Italic).");
							}
						}
					}
					catch (OperationCanceledException)
					{
						throw;
					}
					catch
					{
						unreadable++;
					}
				}
			}
			catch (OperationCanceledException)
			{
				throw;
			}
			catch
			{
				unreadable++;
			}
			if (rulePack == RulePackType.HD29_TWDTN)
			{
				try
				{
					sb.AppendLine("Đối chiếu bổ sung HD 29 gốc: các cảnh báo dưới đây có thể khác lựa chọn cá nhân hóa.");
					AuditYouthUnionDocument(doc, sb, action, ref passCount, ref warningCount, ref unreadable);
				}
				catch (OperationCanceledException)
				{
					throw;
				}
				catch
				{
					unreadable++;
				}
			}
			sb.AppendLine("--------------------------------------------------");
			sb.AppendLine($"Tổng kết: {passCount} tiêu chuẩn ĐẠT, {warningCount} lỗi/cảnh báo được phát hiện.");
			if (commentsAdded > 0)
			{
				sb.AppendLine($"Đã đính kèm {commentsAdded} ghi chú (Word Comments) trực tiếp vào các dòng bị lỗi thể thức trên văn bản!");
			}
			if (warningCount > 0)
			{
				sb.AppendLine("Gợi ý: dùng các lệnh chuẩn hóa phù hợp rồi rà soát lại; nội dung và các trường hợp đặc biệt cần kiểm tra thủ công.");
			}
			else
			{
				sb.AppendLine((unreadable == 0) ? "Không phát hiện lỗi trong các mục đã kiểm tra." : "Chưa thể kết luận: còn mục không đọc được.");
			}
			sb.AppendLine($"Phạm vi đã đọc: {num2} section, {num} đoạn thân tài liệu. Mục không đọc được: {unreadable}. Ghi chú không tạo được: {commentFailures}.");
			sb.AppendLine("Chưa rà soát đầy đủ nội dung đầu/chân trang, hộp văn bản và mọi yêu cầu thể thức. Các ghi chú cũ được giữ lại; kết quả lượt này là số liệu trong báo cáo.");
			issueCount = warningCount;
			incompleteCount = unreadable;
			return sb.ToString();
		}

		private static bool AuditFontMatches(Range range, string expected)
		{
			string name = range.Font.Name;
			if (!string.IsNullOrEmpty(name))
			{
				return string.Equals(name, expected, StringComparison.OrdinalIgnoreCase);
			}
			for (int i = 1; i <= range.Characters.Count; i++)
			{
				if (i % 128 == 0)
				{
					OperationProgress.Step();
				}
				Range range2 = range.Characters[i];
				try
				{
					string text = range2.Text;
					if (!string.IsNullOrWhiteSpace(text) && text != "\a" && !string.Equals(range2.Font.Name, expected, StringComparison.OrdinalIgnoreCase))
					{
						return false;
					}
				}
				finally
				{
					Marshal.ReleaseComObject(range2);
				}
			}
			return true;
		}

		private static void AuditYouthUnionDocument(Document doc, StringBuilder sb, Action<Range, string> addComment, ref int passCount, ref int warningCount, ref int unreadable)
		{
			string text = "";
			Range range = null;
			try
			{
				if (doc.Tables.Count > 0 && doc.Tables[1].Range.Start < 1500)
				{
					range = doc.Tables[1].Range;
					text = range.Text ?? "";
				}
				else
				{
					int num = ((doc.Paragraphs.Count >= 15) ? doc.Paragraphs[15].Range.End : doc.Content.End);
					object Start = 0;
					object End = num;
					range = doc.Range(ref Start, ref End);
					text = range.Text ?? "";
				}
			}
			catch (OperationCanceledException)
			{
				throw;
			}
			catch
			{
				unreadable++;
			}
			string text2 = RemoveVietnameseDiacritics(text).ToUpperInvariant();
			Range range2 = range ?? ((doc.Paragraphs.Count > 0) ? doc.Paragraphs[1].Range : null);
			if (RegexPatterns.YouthUnionHeader.IsMatch(text))
			{
				sb.AppendLine(" [ĐẠT] DTN-01 Tiêu đề: Có \"ĐOÀN TNCS HỒ CHÍ MINH\" ở khối đầu.");
				passCount++;
			}
			else
			{
				sb.AppendLine(" [LỖI] DTN-01 Tiêu đề: Thiếu tiêu đề \"ĐOÀN TNCS HỒ CHÍ MINH\" (góc phải, dòng đầu, có kẻ ngang dài bằng tiêu đề).");
				warningCount++;
				if (range2 != null)
				{
					addComment(range2, "HD 29 mục III.1: Văn bản của Đoàn phải có tiêu đề \"ĐOÀN TNCS HỒ CHÍ MINH\" ở góc phải, dòng đầu.");
				}
			}
			if (text2.Contains("CONG HOA XA HOI") || text2.Contains("DANG CONG SAN VIET NAM"))
			{
				sb.AppendLine(" [LỖI] DTN-02 Khối đầu: Có Quốc hiệu/Tiêu ngữ hoặc tiêu đề Đảng - không đúng thể thức Đoàn (trừ văn bản liên tịch, đơn vị dùng dấu Nhà nước).");
				warningCount++;
				if (range2 != null)
				{
					addComment(range2, "HD 29: Văn bản của Đoàn dùng tiêu đề \"ĐOÀN TNCS HỒ CHÍ MINH\", không dùng Quốc hiệu hoặc \"ĐẢNG CỘNG SẢN VIỆT NAM\" (trừ trường hợp mục II.10).");
				}
			}
			else
			{
				passCount++;
			}
			bool flag = false;
			string[] array = text.Split(new char[4] { '\r', '\n', '\a', '\v' }, StringSplitOptions.RemoveEmptyEntries);
			for (int i = 0; i < array.Length; i++)
			{
				if (array[i].Replace(" ", "").Trim() == "***")
				{
					flag = true;
					break;
				}
			}
			if (flag)
			{
				sb.AppendLine(" [ĐẠT] DTN-03 Dấu phân cách: Có \"***\" dưới tên cơ quan ban hành.");
				passCount++;
			}
			else
			{
				sb.AppendLine(" [CẢNH BÁO] DTN-03 Dấu phân cách: Chưa có \"***\" dưới tên cơ quan ban hành (HD 29 mục III.3.1).");
				warningCount++;
				if (range2 != null)
				{
					addComment(range2, "HD 29 mục III.3.1: Số văn bản phân cách với tên cơ quan ban hành bởi 3 dấu sao (***), không kẻ đường ngang.");
				}
			}
			Match match = Regex.Match(text, "S[ốo]\\s*:?\\s*[^\\r\\n\\a\\v]*", RegexOptions.IgnoreCase);
			if (match.Success)
			{
				string text3 = match.Value.Trim();
				bool num2 = Regex.IsMatch(text3, "^S[ốo]\\s*:?\\s*(\\d{1,4}|\\s*)\\s*-\\s*[A-Za-zĐđ]+\\s*/\\s*[A-ZĐ0-9\\-]+", RegexOptions.IgnoreCase) || Regex.IsMatch(text3, "/\\s*ĐH\\s*$", RegexOptions.IgnoreCase);
				bool flag2 = Regex.IsMatch(text3, "^S[ốo]\\s*:", RegexOptions.IgnoreCase);
				if (num2 && flag2)
				{
					sb.AppendLine(" [ĐẠT] DTN-04 Số ký hiệu: \"" + text3 + "\".");
					passCount++;
				}
				else
				{
					sb.AppendLine(" [CẢNH BÁO] DTN-04 Số ký hiệu: \"" + text3 + "\" - nên viết dạng \"Số: 245-CV/TWĐTN-VP\" (gạch nối giữa số và ký hiệu, gạch chéo giữa loại và cơ quan).");
					warningCount++;
					if (range2 != null)
					{
						addComment(range2, "HD 29 mục III.3.2: Giữa số và ký hiệu có dấu nối (-), giữa tên loại và cơ quan ban hành có dấu gạch chéo (/), giữa cơ quan ban hành và đơn vị tham mưu có dấu nối (-). Ví dụ: Số: 245-CV/TWĐTN-VP.");
					}
				}
			}
			Match match2 = Regex.Match(text, "ngày\\s+(\\d{1,2})\\s+tháng\\s+(\\d{1,2})\\s+năm\\s+\\d{4}", RegexOptions.IgnoreCase);
			if (match2.Success)
			{
				int result;
				bool num3 = int.TryParse(match2.Groups[1].Value, out result) && result < 10 && match2.Groups[1].Value.Length == 1;
				int result2;
				bool flag3 = int.TryParse(match2.Groups[2].Value, out result2) && result2 <= 2 && match2.Groups[2].Value.Length == 1;
				if (num3 || flag3)
				{
					sb.AppendLine(" [CẢNH BÁO] DTN-05 Ngày tháng: Ngày dưới 10 và tháng 1, 2 phải thêm số 0 phía trước (ví dụ: ngày 09 tháng 02 năm 2013).");
					warningCount++;
					if (range2 != null)
					{
						addComment(range2, "HD 29 mục III.4.2: Ngày dưới 10 và tháng 1, 2 phải ghi thêm số 0 đứng trước.");
					}
				}
				else
				{
					passCount++;
				}
			}
			int num4 = 0;
			int num5 = 0;
			Range range3 = null;
			int count = doc.Paragraphs.Count;
			for (int j = 1; j <= count; j++)
			{
				OperationProgress.Step();
				Paragraph paragraph = null;
				try
				{
					paragraph = doc.Paragraphs[j];
					string text4 = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
					if (text4.Length == 0)
					{
						continue;
					}
					string text5 = RemoveVietnameseDiacritics(text4).ToUpperInvariant();
					if (Regex.IsMatch(text4, "^\\s*(T/M|K/T|T/L)\\b"))
					{
						warningCount++;
						sb.AppendLine(" [CẢNH BÁO] DTN-08 Thể thức đề ký: \"" + text4 + "\" - văn bản Đoàn dùng \"TM.\", \"KT.\", \"TL.\".");
						addComment(paragraph.Range, "HD 29 mục III.7.2: Thể thức đề ký của Đoàn là TM. (thay mặt), KT. (ký thay), TL. (thừa lệnh), không viết T/M, K/T, T/L.");
					}
					if (text5.StartsWith("NOI NHAN"))
					{
						if (paragraph.Range.Font.Bold == 0 || paragraph.Range.Font.Italic == -1 || (paragraph.Range.Font.Size > 0f && Math.Abs(paragraph.Range.Font.Size - 13f) > 0.5f))
						{
							warningCount++;
							sb.AppendLine(" [CẢNH BÁO] DTN-09 Nơi nhận: Từ \"Nơi nhận:\" phải đứng, đậm, cỡ 13.");
							addComment(paragraph.Range, "HD 29 mục III.8 / Mẫu 3: \"Nơi nhận:\" in thường, đứng, đậm, cỡ 13; danh sách nơi nhận cỡ 11, đứng.");
						}
						else
						{
							passCount++;
						}
					}
					if (paragraph.Range.Tables.Count > 0 || text4.Length < 60 || paragraph.Format.Alignment != WdParagraphAlignment.wdAlignParagraphJustify)
					{
						continue;
					}
					if (paragraph.Format.SpaceAfter > 6.1f || paragraph.Format.SpaceBefore > 6.1f)
					{
						num4++;
						if (range3 == null)
						{
							range3 = paragraph.Range;
						}
					}
					if ((paragraph.Format.LineSpacingRule == WdLineSpacing.wdLineSpaceMultiple || paragraph.Format.LineSpacingRule == WdLineSpacing.wdLineSpace1pt5 || paragraph.Format.LineSpacingRule == WdLineSpacing.wdLineSpaceDouble) && paragraph.Format.LineSpacing / 12f > 1.21f)
					{
						num5++;
					}
				}
				catch (OperationCanceledException)
				{
					throw;
				}
				catch
				{
					unreadable++;
				}
			}
			if (num4 > 0)
			{
				warningCount++;
				sb.AppendLine($" [CẢNH BÁO] DTN-07 Cách đoạn: {num4} đoạn có khoảng cách đoạn lớn hơn 6 pt (HD 29 mục III.6: tối đa 6 pt).");
				if (range3 != null)
				{
					addComment(range3, "HD 29 mục III.6: Khoảng cách giữa các đoạn văn đặt tối đa là 6 pt.");
				}
			}
			if (num5 > 0)
			{
				warningCount++;
				sb.AppendLine($" [CẢNH BÁO] DTN-07 Cách dòng: {num5} đoạn có cách dòng lớn hơn 1,2 (HD 29 mục III.6: từ single đến tối đa 1,2).");
			}
			if (num4 == 0 && num5 == 0)
			{
				sb.AppendLine(" [ĐẠT] DTN-07 Cách đoạn tối đa 6 pt, cách dòng 1,0 - 1,2.");
				passCount++;
			}
			try
			{
				if (doc.Sections.Count <= 0)
				{
					return;
				}
				object IncludeFootnotesAndEndnotes = Missing.Value;
				if (doc.ComputeStatistics(WdStatistic.wdStatisticPages, ref IncludeFootnotesAndEndnotes) > 1)
				{
					if (doc.Sections[1].PageSetup.DifferentFirstPageHeaderFooter == -1)
					{
						sb.AppendLine(" [ĐẠT] DTN-10 Số trang: Không đánh số trang thứ nhất.");
						passCount++;
					}
					else
					{
						warningCount++;
						sb.AppendLine(" [CẢNH BÁO] DTN-10 Số trang: Văn bản nhiều trang đánh số từ trang 2, không đánh số trang thứ nhất (HD 29 mục II.4).");
					}
				}
			}
			catch (OperationCanceledException)
			{
				throw;
			}
			catch
			{
				unreadable++;
			}
		}

		public static void StandardizeAIText(Document doc, Range targetRange = null, Action<int, string> onProgress = null)
		{
			if (doc == null)
			{
				return;
			}
			if (targetRange == null)
			{
				try
				{
					Selection selection = doc.Application.Selection;
					targetRange = ((selection == null || selection.Type != WdSelectionType.wdSelectionNormal || selection.Start == selection.End || selection.Range == null || selection.Range.Characters.Count <= 1) ? doc.Content : selection.Range);
				}
				catch
				{
					targetRange = doc.Content;
				}
			}
			if (targetRange == null)
			{
				return;
			}
			using (new ScreenFreezeScope(doc.Application))
			{
				using (new SafeUndoScope(doc.Application, "HNA Văn bản - Chuẩn Hóa Văn Bản AI"))
				{
					onProgress?.Invoke(10, "Đang bảo vệ khoảng cách ngày tháng và vùng ký tên...");
					DateAndHeaderSpacingProtector dateAndHeaderSpacingProtector = new DateAndHeaderSpacingProtector(targetRange);
					dateAndHeaderSpacingProtector.Protect();
					SignatureAreaProtector signatureAreaProtector = new SignatureAreaProtector(doc, targetRange);
					signatureAreaProtector.Protect();
					onProgress?.Invoke(25, "Đang dọn dòng trống thừa và khoảng trắng...");
					for (int i = 0; i < 6; i++)
					{
						ReplaceTextInRange(targetRange, "^p^p", "^p");
						ReplaceTextInRange(targetRange, "^l^l", "^l");
						ReplaceTextInRange(targetRange, "^p^l", "^p");
					}
					signatureAreaProtector.Restore();
					ReplaceTextInRange(targetRange, "\u00a0", " ");
					for (int j = 0; j < 6; j++)
					{
						ReplaceTextInRange(targetRange, "  ", " ");
					}
					onProgress?.Invoke(40, "Đang chuẩn hóa danh sách gạch đầu dòng (bullets) theo chuẩn Việt Nam...");
					StandardizeAIBullets(doc, targetRange);
					onProgress?.Invoke(55, "Đang chuẩn hóa dấu câu và ngoặc kép thông minh...");
					ConvertStraightQuotesToSmartQuotes(targetRange);
					ReplaceTextInRange(targetRange, " .", ".");
					ReplaceTextInRange(targetRange, " ,", ",");
					ReplaceTextInRange(targetRange, " !", "!");
					ReplaceTextInRange(targetRange, " ?", "?");
					ReplaceTextInRange(targetRange, " ;", ";");
					ReplaceTextInRange(targetRange, " :", ":");
					ReplaceTextInRange(targetRange, " )", ")");
					ReplaceTextInRange(targetRange, " ]", "]");
					ReplaceTextInRange(targetRange, " }", "}");
					ReplaceTextInRange(targetRange, " ”", "”");
					ReplaceTextInRange(targetRange, "( ", "(");
					ReplaceTextInRange(targetRange, "[ ", "[");
					ReplaceTextInRange(targetRange, "{ ", "{");
					ReplaceTextInRange(targetRange, "“ ", "“");
					dateAndHeaderSpacingProtector.Restore();
					onProgress?.Invoke(70, "Đang làm sạch ký tự markdown (*)...");
					ReplaceTextInRange(targetRange, "*", "");
					onProgress?.Invoke(80, "Đang đổi phông chữ Times New Roman và căn chỉnh lề...");
					try
					{
						targetRange.Font.Name = "Times New Roman";
						targetRange.Font.Italic = 0;
						targetRange.ParagraphFormat.WidowControl = 0;
						targetRange.ParagraphFormat.KeepWithNext = 0;
						targetRange.ParagraphFormat.KeepTogether = 0;
						targetRange.ParagraphFormat.PageBreakBefore = 0;
						try
						{
							targetRange.ParagraphFormat.SpaceBeforeAuto = 0;
						}
						catch
						{
						}
						try
						{
							targetRange.ParagraphFormat.SpaceAfterAuto = 0;
						}
						catch
						{
						}
					}
					catch
					{
					}
					try
					{
						foreach (Paragraph paragraph in targetRange.Paragraphs)
						{
							try
							{
								bool flag = false;
								try
								{
									flag = (bool)(dynamic)paragraph.Range.get_Information(WdInformation.wdWithInTable);
								}
								catch
								{
									try
									{
										flag = paragraph.Range.Tables != null && paragraph.Range.Tables.Count > 0;
									}
									catch
									{
									}
								}
								if (!flag && paragraph.Alignment != WdParagraphAlignment.wdAlignParagraphCenter)
								{
									paragraph.Alignment = WdParagraphAlignment.wdAlignParagraphJustify;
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
					onProgress?.Invoke(90, "Đang in nghiêng nội dung trong ngoặc đơn và ngoặc kép...");
					ItalicizeParenthesesAndQuotes(targetRange);
					PreventRunts(targetRange);
					onProgress?.Invoke(100, "Hoàn tất chuẩn hóa văn bản do AI tạo!");
				}
			}
		}

		public static void StandardizeFontAndPunctuation(Document doc, Selection sel = null, Action<int, string> onProgress = null)
		{
			if (doc == null)
			{
				return;
			}
			Range range = null;
			bool flag = sel != null && sel.Type == WdSelectionType.wdSelectionNormal && sel.Start != sel.End && sel.Range != null && sel.Range.Characters.Count > 1;
			range = ((!flag) ? doc.Content : sel.Range);
			if (range == null)
			{
				return;
			}
			using (new ScreenFreezeScope(doc.Application))
			{
				using (new SafeUndoScope(doc.Application, "HNA Văn bản - Chuẩn Hóa Font & Dấu Câu Từ"))
				{
					onProgress?.Invoke(15, "Đang chuyển đổi phông chữ sang chuẩn Times New Roman (Unicode)...");
					if (flag)
					{
						try
						{
							range.Font.Name = "Times New Roman";
						}
						catch
						{
						}
					}
					else
					{
						ConvertOldFontsToUnicode(doc);
					}
					onProgress?.Invoke(35, "Đang làm sạch khoảng trắng lỗi và chuẩn hóa dấu câu...");
					CleanSpacingErrors(doc, flag ? sel : null);
					onProgress?.Invoke(55, "Đang chuẩn hóa ngoặc kép thông minh (“...”)...");
					ConvertStraightQuotesToSmartQuotes(range);
					ReplaceTextInRange(range, " .", ".");
					ReplaceTextInRange(range, " ,", ",");
					ReplaceTextInRange(range, " !", "!");
					ReplaceTextInRange(range, " ?", "?");
					ReplaceTextInRange(range, " ;", ";");
					ReplaceTextInRange(range, " :", ":");
					ReplaceTextInRange(range, " )", ")");
					ReplaceTextInRange(range, " ]", "]");
					ReplaceTextInRange(range, " }", "}");
					ReplaceTextInRange(range, " ”", "”");
					ReplaceTextInRange(range, "( ", "(");
					ReplaceTextInRange(range, "[ ", "[");
					ReplaceTextInRange(range, "{ ", "{");
					ReplaceTextInRange(range, "“ ", "“");
					onProgress?.Invoke(75, "Đang chuẩn hóa dấu thanh tiếng Việt theo chuẩn mới...");
					StandardizeToneMarks(doc);
					onProgress?.Invoke(88, "Đang in nghiêng nội dung trong ngoặc đơn và ngoặc kép...");
					ItalicizeParenthesesAndQuotes(range);
					onProgress?.Invoke(95, "Đang xử lý chống rớt chữ cuối đoạn...");
					try
					{
						range.ParagraphFormat.WidowControl = 0;
						range.ParagraphFormat.KeepWithNext = 0;
						range.ParagraphFormat.KeepTogether = 0;
						range.ParagraphFormat.PageBreakBefore = 0;
						try
						{
							range.ParagraphFormat.SpaceBeforeAuto = 0;
						}
						catch
						{
						}
						try
						{
							range.ParagraphFormat.SpaceAfterAuto = 0;
						}
						catch
						{
						}
					}
					catch
					{
					}
					PreventRunts(range);
					onProgress?.Invoke(100, "Hoàn tất chuẩn hóa font, dấu câu từ!");
				}
			}
		}

		public static void StandardizeAIBullets(Document doc, Range targetRange)
		{
			if (doc == null || targetRange == null)
			{
				return;
			}
			try
			{
				float leftIndent = doc.Application.CentimetersToPoints(1f);
				float firstLineIndent = doc.Application.CentimetersToPoints(-0.5f);
				float leftIndent2 = doc.Application.CentimetersToPoints(1.75f);
				float firstLineIndent2 = doc.Application.CentimetersToPoints(-0.5f);
				new Regex("^([\\t ]*)([\\*\\•\\–\\—\\-\\+]|\\(?[0-9a-zA-Z]\\))?(\\s*)(.*)$");
				int count = targetRange.Paragraphs.Count;
				for (int i = 1; i <= count; i++)
				{
					Paragraph paragraph = null;
					try
					{
						paragraph = targetRange.Paragraphs[i];
					}
					catch
					{
					}
					if (paragraph == null)
					{
						continue;
					}
					try
					{
						bool flag = false;
						try
						{
							flag = (bool)(dynamic)paragraph.Range.get_Information(WdInformation.wdWithInTable);
						}
						catch
						{
						}
						if (flag || paragraph.Alignment == WdParagraphAlignment.wdAlignParagraphCenter)
						{
							continue;
						}
						bool flag2 = false;
						int num = 1;
						try
						{
							if (paragraph.Range.ListFormat != null && paragraph.Range.ListFormat.ListType != WdListType.wdListNoNumbering)
							{
								flag2 = true;
								num = paragraph.Range.ListFormat.ListLevelNumber;
							}
						}
						catch
						{
						}
						if (flag2)
						{
							try
							{
								ListFormat listFormat = paragraph.Range.ListFormat;
								object NumberType = WdNumberType.wdNumberParagraph;
								listFormat.RemoveNumbers(ref NumberType);
							}
							catch
							{
							}
							string text = paragraph.Range.Text ?? "";
							if (text.IndexOf('\v') < 0)
							{
								string input = text.Replace("\r", "").Replace("\a", "").TrimStart();
								input = Regex.Replace(input, "^[\\*\\•\\–\\—\\-\\+]\\s*", "");
								if (num <= 1)
								{
									UnderlineFormatter.SetParagraphTextSafe(paragraph, "- " + input);
									paragraph = targetRange.Paragraphs[i];
									paragraph.LeftIndent = leftIndent;
									paragraph.FirstLineIndent = firstLineIndent;
									paragraph.Alignment = WdParagraphAlignment.wdAlignParagraphJustify;
								}
								else
								{
									UnderlineFormatter.SetParagraphTextSafe(paragraph, "+ " + input);
									paragraph = targetRange.Paragraphs[i];
									paragraph.LeftIndent = leftIndent2;
									paragraph.FirstLineIndent = firstLineIndent2;
									paragraph.Alignment = WdParagraphAlignment.wdAlignParagraphJustify;
								}
							}
							continue;
						}
						string text2 = paragraph.Range.Text ?? "";
						if (text2.IndexOf('\v') >= 0)
						{
							continue;
						}
						string text3 = text2.Replace("\r", "").Replace("\a", "");
						if (string.IsNullOrWhiteSpace(text3))
						{
							continue;
						}
						Match match = new Regex("^([\\t ]*)([\\*\\•\\–\\—\\-\\+])\\s+(.*)$").Match(text3);
						if (match.Success)
						{
							string value = match.Groups[1].Value;
							string value2 = match.Groups[2].Value;
							string text4 = match.Groups[3].Value.TrimStart();
							if (!value.Contains("\t") && value.Length < 2 && !(value2 == "+") && !(paragraph.LeftIndent >= doc.Application.CentimetersToPoints(0.6f)))
							{
								UnderlineFormatter.SetParagraphTextSafe(paragraph, "- " + text4);
								paragraph = targetRange.Paragraphs[i];
								paragraph.LeftIndent = leftIndent;
								paragraph.FirstLineIndent = firstLineIndent;
								paragraph.Alignment = WdParagraphAlignment.wdAlignParagraphJustify;
							}
							else
							{
								UnderlineFormatter.SetParagraphTextSafe(paragraph, "+ " + text4);
								paragraph = targetRange.Paragraphs[i];
								paragraph.LeftIndent = leftIndent2;
								paragraph.FirstLineIndent = firstLineIndent2;
								paragraph.Alignment = WdParagraphAlignment.wdAlignParagraphJustify;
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

		private static void ReplaceTextInRange(Range rng, string findText, string replaceText)
		{
			if (rng == null || string.IsNullOrEmpty(findText))
			{
				return;
			}
			try
			{
				Find find = rng.Find;
				if (find != null)
				{
					find.ClearFormatting();
					find.Replacement.ClearFormatting();
					find.Text = findText;
					find.Replacement.Text = replaceText ?? "";
					find.Forward = true;
					find.Wrap = WdFindWrap.wdFindStop;
					find.Format = false;
					find.MatchCase = false;
					find.MatchWholeWord = false;
					find.MatchWildcards = false;
					object Replace = WdReplace.wdReplaceAll;
					object FindText = Missing.Value;
					find.Execute(ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref FindText, ref Replace, ref FindText, ref FindText, ref FindText, ref FindText);
				}
			}
			catch
			{
			}
		}

		private static void ConvertStraightQuotesToSmartQuotes(Range rng)
		{
			if (rng == null)
			{
				return;
			}
			try
			{
				Document document = rng.Document;
				if (document == null)
				{
					return;
				}
				Paragraphs paragraphs = rng.Paragraphs;
				int count = paragraphs.Count;
				for (int i = 1; i <= count; i++)
				{
					try
					{
						Range range = paragraphs[i].Range;
						string text = range.Text;
						if (string.IsNullOrEmpty(text) || text.IndexOf('"') < 0)
						{
							continue;
						}
						int start = range.Start;
						foreach (Match item in StraightQuotesRegex.Matches(text))
						{
							try
							{
								object Start = start + item.Index;
								object End = start + item.Index + 1;
								Range range2 = document.Range(ref Start, ref End);
								End = start + item.Index + item.Length - 1;
								Start = start + item.Index + item.Length;
								Range range3 = document.Range(ref End, ref Start);
								if (range2.Text == "\"")
								{
									range2.Text = "“";
								}
								if (range3.Text == "\"")
								{
									range3.Text = "”";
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
			}
			catch
			{
			}
		}

		private static void ItalicizeBetweenChars(Range baseRange, string startChar, string endChar, bool italicizeDelimiters)
		{
			ItalicizeParenthesesAndQuotes(baseRange);
		}

		public static void ItalicizeParenthesesAndQuotes(Range baseRange)
		{
			if (baseRange == null)
			{
				return;
			}
			try
			{
				string text = baseRange.Text ?? "";
				if (text.IndexOf('(') < 0 && text.IndexOf('“') < 0 && text.IndexOf('‘') < 0 && text.IndexOf('«') < 0 && text.IndexOf('"') < 0)
				{
					return;
				}
				Document document = baseRange.Document;
				if (document == null)
				{
					return;
				}
				Application app = null;
				try
				{
					app = document.Application;
				}
				catch
				{
				}
				using (new ScreenFreezeScope(app))
				{
					int num = 0;
					foreach (Paragraph paragraph in baseRange.Paragraphs)
					{
						num++;
						OperationProgress.KeepThreadResponsive();
						try
						{
							Range range = paragraph.Range;
							string text2 = range.Text;
							if (string.IsNullOrEmpty(text2))
							{
								continue;
							}
							bool flag = text2.IndexOf('(') >= 0;
							bool flag2 = text2.IndexOf('“') >= 0 || text2.IndexOf('‘') >= 0;
							bool flag3 = text2.IndexOf('«') >= 0;
							bool flag4 = text2.IndexOf('"') >= 0;
							if (!flag && !flag2 && !flag3 && !flag4)
							{
								continue;
							}
							int start = range.Start;
							if (flag)
							{
								foreach (Match item in ParenthesesRegex.Matches(text2))
								{
									try
									{
										object Start = start + item.Index;
										object End = start + item.Index + item.Length;
										Range range2 = document.Range(ref Start, ref End);
										try
										{
											range2.Font.Italic = -1;
										}
										catch
										{
											try
											{
												range2.Font.Italic = 1;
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
							}
							if (flag2)
							{
								foreach (Match item2 in SmartQuotesRegex.Matches(text2))
								{
									try
									{
										object End = start + item2.Index;
										object Start = start + item2.Index + item2.Length;
										Range range3 = document.Range(ref End, ref Start);
										try
										{
											range3.Font.Italic = -1;
										}
										catch
										{
											try
											{
												range3.Font.Italic = 1;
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
							}
							if (flag3)
							{
								foreach (Match item3 in FrenchQuotesRegex.Matches(text2))
								{
									try
									{
										object Start = start + item3.Index;
										object End = start + item3.Index + item3.Length;
										Range range4 = document.Range(ref Start, ref End);
										try
										{
											range4.Font.Italic = -1;
										}
										catch
										{
											try
											{
												range4.Font.Italic = 1;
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
							}
							if (!flag4)
							{
								continue;
							}
							foreach (Match item4 in StraightQuotesRegex.Matches(text2))
							{
								try
								{
									object End = start + item4.Index;
									object Start = start + item4.Index + item4.Length;
									Range range5 = document.Range(ref End, ref Start);
									try
									{
										range5.Font.Italic = -1;
									}
									catch
									{
										try
										{
											range5.Font.Italic = 1;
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
		}

		public static void PreventRunts(Range baseRange)
		{
			if (baseRange == null)
			{
				return;
			}
			try
			{
				string text = baseRange.Text ?? "";
				if (text.Length < 18)
				{
					return;
				}
				bool flag = false;
				int num = 0;
				foreach (char c in text)
				{
					if (c == '\r' || c == '\n' || c == '\a')
					{
						if (num >= 18)
						{
							flag = true;
							break;
						}
						num = 0;
					}
					else
					{
						num++;
					}
				}
				if (!flag && num < 18)
				{
					return;
				}
				Document document = baseRange.Document;
				if (document == null)
				{
					return;
				}
				Application app = null;
				try
				{
					app = document.Application;
				}
				catch
				{
				}
				try
				{
					if (document.ActiveWindow != null && document.ActiveWindow.View != null)
					{
						WdViewType type = document.ActiveWindow.View.Type;
						if (type != WdViewType.wdPrintView && type != WdViewType.wdReadingView)
						{
							document.ActiveWindow.View.Type = WdViewType.wdPrintView;
						}
					}
				}
				catch
				{
				}
				List<Tuple<int, int>> list = new List<Tuple<int, int>>();
				try
				{
					int count = document.Tables.Count;
					for (int j = 1; j <= count; j++)
					{
						try
						{
							Range range = document.Tables[j].Range;
							list.Add(Tuple.Create(range.Start, range.End));
						}
						catch
						{
						}
					}
				}
				catch
				{
				}
				using (new ScreenFreezeScope(app))
				{
					for (int k = 0; k < 2; k++)
					{
						try
						{
							document.Repaginate();
						}
						catch
						{
						}
						bool flag2 = false;
						foreach (Paragraph paragraph in baseRange.Paragraphs)
						{
							OperationProgress.KeepThreadResponsive();
							try
							{
								Range range2 = paragraph.Range;
								if (range2 == null)
								{
									continue;
								}
								string text2 = range2.Text;
								if (string.IsNullOrEmpty(text2) || text2.Length < 18 || text2.TrimEnd('\r', '\n', '\a', ' ', '\t').Length < 18)
								{
									continue;
								}
								int start = range2.Start;
								bool flag3 = false;
								for (int l = 0; l < list.Count; l++)
								{
									if (start >= list[l].Item1 && start < list[l].Item2)
									{
										flag3 = true;
										break;
									}
								}
								if (flag3)
								{
									continue;
								}
								Range rPrev = null;
								Range rSpace = null;
								Range rLast = null;
								if (!TryLocateTailWordPair(document, range2, out rPrev, out rSpace, out rLast) || !IsPairWrappedAcrossLine(rPrev, rLast))
								{
									continue;
								}
								string text3 = (rPrev.Text ?? "").Trim();
								if (rSpace != null && !string.IsNullOrEmpty(rSpace.Text))
								{
									rSpace.Text = "\u00a0";
									flag2 = true;
								}
								switch (text3)
								{
								case "-":
								case "–":
								case "—":
								case "/":
									try
									{
										int start2 = rPrev.Start;
										if (start2 <= start + 1)
										{
											break;
										}
										int num2 = start2;
										int num3;
										for (num3 = start2; num3 > start; num3--)
										{
											object Start = num3 - 1;
											object End = num3;
											string text4 = document.Range(ref Start, ref End).Text ?? "";
											if (!(text4 == " ") && !(text4 == "\t"))
											{
												break;
											}
										}
										if (num3 < num2)
										{
											object End = num3;
											object Start = num2;
											document.Range(ref End, ref Start).Text = "\u00a0";
											flag2 = true;
										}
									}
									catch
									{
									}
									break;
								}
							}
							catch
							{
							}
						}
						if (!flag2)
						{
							break;
						}
					}
				}
			}
			catch
			{
			}
		}

		private static bool IsPairWrappedAcrossLine(Range rPrev, Range rLast)
		{
			if (rPrev == null || rLast == null)
			{
				return false;
			}
			try
			{
				object obj = rPrev.get_Information(WdInformation.wdActiveEndPageNumber);
				object obj2 = rLast.get_Information(WdInformation.wdActiveEndPageNumber);
				if (obj != null && obj2 != null)
				{
					int num = Convert.ToInt32(obj);
					int num2 = Convert.ToInt32(obj2);
					if (num > 0 && num2 > 0 && num2 > num)
					{
						return true;
					}
					object obj3 = rPrev.get_Information(WdInformation.wdFirstCharacterLineNumber);
					object obj4 = rLast.get_Information(WdInformation.wdFirstCharacterLineNumber);
					if (obj3 != null && obj4 != null)
					{
						int num3 = Convert.ToInt32(obj3);
						int num4 = Convert.ToInt32(obj4);
						if (num3 > 0 && num4 > 0 && num4 > num3)
						{
							return true;
						}
					}
				}
				object obj5 = rPrev.get_Information(WdInformation.wdVerticalPositionRelativeToPage);
				object obj6 = rLast.get_Information(WdInformation.wdVerticalPositionRelativeToPage);
				if (obj5 != null && obj6 != null)
				{
					float num5 = Convert.ToSingle(obj5);
					float num6 = Convert.ToSingle(obj6);
					if (num5 >= 0f && num6 >= 0f && (num6 > num5 + 3.5f || num6 < num5 - 50f))
					{
						return true;
					}
				}
			}
			catch
			{
			}
			return false;
		}

		private static bool TryLocateTailWordPair(Document doc, Range pRange, out Range rPrev, out Range rSpace, out Range rLast)
		{
			rPrev = null;
			rSpace = null;
			rLast = null;
			if (doc == null || pRange == null)
			{
				return false;
			}
			try
			{
				int start = pRange.Start;
				int num = pRange.End;
				int num2;
				object End;
				object Start;
				for (num2 = Math.Max(start, num - 90); num > num2; num--)
				{
					Start = num - 1;
					End = num;
					switch (doc.Range(ref Start, ref End).Text ?? "")
					{
					case "\r":
					case "\n":
					case "\a":
					case " ":
					case "\t":
					case "\v":
						continue;
					}
					break;
				}
				if (num <= start + 2)
				{
					return false;
				}
				int num3 = num;
				int i;
				for (i = 0; num > num2 && i <= 24; num--, i++)
				{
					End = num - 1;
					Start = num;
					switch (doc.Range(ref End, ref Start).Text ?? "")
					{
					default:
						continue;
					case " ":
					case "\t":
					case "\u00a0":
					case "\v":
					case "\r":
					case "\n":
						break;
					}
					break;
				}
				if (i <= 0 || i > 24 || num <= start)
				{
					return false;
				}
				int num4 = num;
				Start = num - 1;
				End = num;
				string text = doc.Range(ref Start, ref End).Text ?? "";
				if (text != " " && text != "\t")
				{
					return false;
				}
				int num5 = num;
				while (num > num2)
				{
					End = num - 1;
					Start = num;
					string text2 = doc.Range(ref End, ref Start).Text ?? "";
					if (!(text2 == " ") && !(text2 == "\t"))
					{
						break;
					}
					num--;
				}
				int num6 = num;
				if (num6 <= start)
				{
					return false;
				}
				int num7 = num;
				for (int j = 0; num > num2 && j <= 32; num--, j++)
				{
					Start = num - 1;
					End = num;
					switch (doc.Range(ref Start, ref End).Text ?? "")
					{
					default:
						continue;
					case " ":
					case "\t":
					case "\u00a0":
					case "\v":
					case "\r":
					case "\n":
						break;
					}
					break;
				}
				int num8 = num;
				if (num8 >= num7)
				{
					return false;
				}
				End = num8;
				Start = num7;
				rPrev = doc.Range(ref End, ref Start);
				Start = num6;
				End = num5;
				rSpace = doc.Range(ref Start, ref End);
				End = num4;
				Start = num3;
				rLast = doc.Range(ref End, ref Start);
				return true;
			}
			catch
			{
				return false;
			}
		}

		public static void InsertQrCodeImage(Selection sel, Bitmap bitmap, float sizeCm)
		{
			if (sel == null || bitmap == null)
			{
				return;
			}
			string text = Path.Combine(Path.GetTempPath(), "HnaVB_QR_" + Guid.NewGuid().ToString("N") + ".png");
			try
			{
				bitmap.Save(text, ImageFormat.Png);
				float num = sel.Application.CentimetersToPoints((sizeCm > 0f) ? sizeCm : 2.5f);
				object LinkToFile = false;
				object SaveWithDocument = true;
				object Range = sel.Range;
				InlineShape inlineShape = sel.InlineShapes.AddPicture(text, ref LinkToFile, ref SaveWithDocument, ref Range);
				if (inlineShape != null)
				{
					try
					{
						((dynamic)inlineShape).LockAspectRatio = -1;
						inlineShape.Width = num;
						inlineShape.Height = num;
						return;
					}
					catch
					{
						return;
					}
				}
			}
			finally
			{
				try
				{
					if (File.Exists(text))
					{
						File.Delete(text);
					}
				}
				catch
				{
				}
			}
		}

		public static int StandardizeFormulas(Document doc, Range targetRange = null, Action<int, string> onProgress = null)
		{
			if (doc == null)
			{
				return 0;
			}
			if (targetRange == null)
			{
				try
				{
					Selection selection = doc.Application.Selection;
					targetRange = ((selection == null || selection.Type != WdSelectionType.wdSelectionNormal || selection.Start == selection.End || selection.Range == null || selection.Range.Characters.Count <= 1) ? doc.Content : selection.Range);
				}
				catch
				{
					targetRange = doc.Content;
				}
			}
			if (targetRange == null)
			{
				return 0;
			}
			int num = 0;
			using (new ScreenFreezeScope(doc.Application))
			{
				using (new SafeUndoScope(doc.Application, "HNA Văn bản - Chuẩn Hóa Công Thức Toán Học"))
				{
					onProgress?.Invoke(15, "Đang quét các công thức LaTeX / Markdown trong văn bản...");
					int num2 = 0;
					try
					{
						num2 = targetRange.Paragraphs.Count;
					}
					catch
					{
					}
					for (int num3 = num2; num3 >= 1; num3--)
					{
						OperationProgress.KeepThreadResponsive();
						Paragraph paragraph = null;
						try
						{
							paragraph = targetRange.Paragraphs[num3];
						}
						catch
						{
						}
						if (paragraph != null)
						{
							try
							{
								Range range = paragraph.Range;
								string text = range.Text;
								if (!string.IsNullOrEmpty(text) && (text.IndexOf('$') >= 0 || text.IndexOf("\\[", StringComparison.Ordinal) >= 0 || text.IndexOf("\\(", StringComparison.Ordinal) >= 0))
								{
									MatchCollection matchCollection = MathFormulaRegex.Matches(text);
									if (matchCollection.Count != 0)
									{
										int start = range.Start;
										string text2 = text.Trim('\r', '\n', '\a', ' ', '\t');
										for (int num4 = matchCollection.Count - 1; num4 >= 0; num4--)
										{
											Match match = matchCollection[num4];
											if (!match.Success)
											{
												continue;
											}
											bool flag = false;
											string text3 = null;
											if (match.Groups["disp1"].Success)
											{
												flag = true;
												text3 = match.Groups["disp1"].Value;
											}
											else if (match.Groups["disp2"].Success)
											{
												flag = true;
												text3 = match.Groups["disp2"].Value;
											}
											else if (match.Groups["inl1"].Success)
											{
												flag = false;
												text3 = match.Groups["inl1"].Value;
											}
											else if (match.Groups["inl2"].Success)
											{
												string value = match.Groups["inl2"].Value;
												if (match.Value.StartsWith("$$", StringComparison.Ordinal) && match.Value.EndsWith("$$", StringComparison.Ordinal))
												{
													flag = true;
												}
												else if (value.IndexOf('\\') < 0 && value.IndexOf('^') < 0 && value.IndexOf('_') < 0 && value.IndexOf('=') < 0 && (value.StartsWith(" ", StringComparison.Ordinal) || value.EndsWith(" ", StringComparison.Ordinal)))
												{
													continue;
												}
												text3 = value;
											}
											if (string.IsNullOrWhiteSpace(text3))
											{
												continue;
											}
											string text4 = ConvertLatexToUnicodeMath(text3);
											if (string.IsNullOrWhiteSpace(text4))
											{
												continue;
											}
											try
											{
												int num5 = start + match.Index;
												int num6 = num5 + match.Length;
												object Start = num5;
												object End = num6;
												Range range2 = doc.Range(ref Start, ref End);
												range2.Text = text4;
												Range range3 = doc.OMaths.Add(range2);
												if (range3.OMaths.Count <= 0)
												{
													continue;
												}
												OMath oMath = range3.OMaths[1];
												oMath.BuildUp();
												if (flag && matchCollection.Count == 1 && match.Value.Length >= text2.Length - 2)
												{
													try
													{
														oMath.Type = WdOMathType.wdOMathDisplay;
														paragraph.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
													}
													catch
													{
													}
												}
												else
												{
													try
													{
														oMath.Type = WdOMathType.wdOMathInline;
													}
													catch
													{
													}
												}
												num++;
											}
											catch
											{
											}
										}
									}
								}
							}
							catch
							{
							}
						}
					}
					onProgress?.Invoke(75, "Đang đồng bộ hiển thị 2D chuyên nghiệp cho toàn bộ công thức...");
					try
					{
						int count = targetRange.OMaths.Count;
						for (int i = 1; i <= count; i++)
						{
							try
							{
								OMath oMath2 = targetRange.OMaths[i];
								oMath2.BuildUp();
								try
								{
									oMath2.Range.Font.Name = "Cambria Math";
								}
								catch
								{
								}
								try
								{
									oMath2.Range.Font.Italic = 0;
								}
								catch
								{
								}
							}
							catch
							{
							}
						}
						if (num == 0 && count > 0)
						{
							num = count;
						}
					}
					catch
					{
					}
					onProgress?.Invoke(100, "Hoàn tất chuẩn hóa công thức toán học!");
				}
			}
			return num;
		}

		public static string ConvertLatexToUnicodeMath(string latex)
		{
			if (string.IsNullOrWhiteSpace(latex))
			{
				return string.Empty;
			}
			string text = latex.Trim();
			text = text.Replace("\r\n", " ").Replace("\r", " ").Replace("\n", " ");
			text = Regex.Replace(text, "\\\\begin\\{cases\\}([\\s\\S]*?)\\\\end\\{cases\\}", delegate(Match m)
			{
				string text5 = ConvertMatrixBody(m.Groups[1].Value);
				return "{█(" + text5 + ")┤";
			});
			text = Regex.Replace(text, "\\\\begin\\{pmatrix\\}([\\s\\S]*?)\\\\end\\{pmatrix\\}", delegate(Match m)
			{
				string text5 = ConvertMatrixBody(m.Groups[1].Value);
				return "(■(" + text5 + "))";
			});
			text = Regex.Replace(text, "\\\\begin\\{bmatrix\\}([\\s\\S]*?)\\\\end\\{bmatrix\\}", delegate(Match m)
			{
				string text5 = ConvertMatrixBody(m.Groups[1].Value);
				return "[■(" + text5 + ")]";
			});
			text = Regex.Replace(text, "\\\\begin\\{(?:vmatrix|Bmatrix|matrix)\\}([\\s\\S]*?)\\\\end\\{(?:vmatrix|Bmatrix|matrix)\\}", delegate(Match m)
			{
				string text5 = ConvertMatrixBody(m.Groups[1].Value);
				return "■(" + text5 + ")";
			});
			text = Regex.Replace(text, "\\\\begin\\{(?:aligned|align\\*?)\\}([\\s\\S]*?)\\\\end\\{(?:aligned|align\\*?)\\}", delegate(Match m)
			{
				string text5 = ConvertMatrixBody(m.Groups[1].Value);
				return "█(" + text5 + ")";
			});
			text = text.Replace("\\displaystyle", "").Replace("\\textstyle", "").Replace("\\scriptstyle", "")
				.Replace("\\limits", "")
				.Replace("\\nolimits", "")
				.Replace("\\left.", "")
				.Replace("\\right.", "")
				.Replace("\\left(", "(")
				.Replace("\\right)", ")")
				.Replace("\\left[", "[")
				.Replace("\\right]", "]")
				.Replace("\\left\\{", "{")
				.Replace("\\right\\}", "}")
				.Replace("\\left|", "|")
				.Replace("\\right|", "|")
				.Replace("\\,", " ")
				.Replace("\\;", " ")
				.Replace("\\:", " ")
				.Replace("\\!", "")
				.Replace("\\quad", "  ")
				.Replace("\\qquad", "    ");
			text = ReplaceLatexOneArgCommand(text, new string[6] { "\\text", "\\textbf", "\\textit", "\\mathrm", "\\mbox", "\\operatorname" }, (string arg) => "\"" + arg + "\"");
			text = Regex.Replace(text, "\\\\sqrt\\[([^\\]]+)\\]\\{([^{}]*)\\}", "√($1&$2)");
			for (int num = 0; num < 6; num++)
			{
				string text2 = text;
				text = ReplaceLatexTwoArgCommand(text, new string[4] { "\\dfrac", "\\tfrac", "\\frac", "\\cfrac" }, (string a, string b) => "((" + a + ")/(" + b + "))");
				text = ReplaceLatexOneArgCommand(text, new string[1] { "\\sqrt" }, (string a) => "√(" + a + ")");
				text = ReplaceLatexOneArgCommand(text, new string[2] { "\\overline", "\\bar" }, (string a) => "(" + a + ")\u0305");
				text = ReplaceLatexOneArgCommand(text, new string[2] { "\\vec", "\\overrightarrow" }, (string a) => "(" + a + ")\u20d7");
				text = ReplaceLatexOneArgCommand(text, new string[2] { "\\hat", "\\widehat" }, (string a) => "(" + a + ")\u0302");
				if (text == text2)
				{
					break;
				}
			}
			for (int num2 = 0; num2 < 5; num2++)
			{
				string text3 = text;
				text = ReplaceBraceConstruct(text, '^', (string content) => "^(" + content + ")");
				text = ReplaceBraceConstruct(text, '_', (string content) => "_(" + content + ")");
				if (text == text3)
				{
					break;
				}
			}
			foreach (KeyValuePair<string, string> item in LatexSymbolsMap.OrderByDescending((KeyValuePair<string, string> k) => k.Key.Length))
			{
				text = Regex.Replace(text, Regex.Escape(item.Key) + "(?![a-zA-Z])", item.Value);
			}
			string[] array = new string[23]
			{
				"sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh",
				"cosh", "tanh", "ln", "log", "exp", "lim", "max", "min", "sup", "inf",
				"det", "gcd", "deg"
			};
			foreach (string text4 in array)
			{
				text = Regex.Replace(text, "\\\\" + text4 + "(?![a-zA-Z])", text4 + " ");
			}
			text = text.Replace("\\{", "{").Replace("\\}", "}");
			while (Regex.IsMatch(text, "\\{([^{}]*)\\}"))
			{
				text = Regex.Replace(text, "\\{([^{}]*)\\}", "($1)");
			}
			return Regex.Replace(text, "\\s{2,}", " ").Trim();
		}

		private static string ConvertMatrixBody(string rawBody)
		{
			if (string.IsNullOrWhiteSpace(rawBody))
			{
				return "";
			}
			string[] array = Regex.Split(rawBody.Trim(), "\\\\\\\\");
			List<string> list = new List<string>();
			string[] array2 = array;
			for (int i = 0; i < array2.Length; i++)
			{
				string text = array2[i].Trim();
				if (!string.IsNullOrEmpty(text))
				{
					string[] array3 = text.Split('&');
					for (int j = 0; j < array3.Length; j++)
					{
						array3[j] = ConvertLatexToUnicodeMath(array3[j].Trim().TrimEnd(',', ';'));
					}
					list.Add(string.Join("&", array3));
				}
			}
			return string.Join("@", list);
		}

		private static string ReplaceLatexOneArgCommand(string input, string[] commands, Func<string, string> replacer)
		{
			if (string.IsNullOrEmpty(input))
			{
				return input;
			}
			foreach (string text in commands)
			{
				int num = 0;
				while (num < input.Length)
				{
					int num2 = input.IndexOf(text, num, StringComparison.Ordinal);
					if (num2 < 0)
					{
						break;
					}
					int num3 = num2 + text.Length;
					if (num3 < input.Length && char.IsLetter(input[num3]))
					{
						num = num3;
						continue;
					}
					int j;
					for (j = num3; j < input.Length && char.IsWhiteSpace(input[j]); j++)
					{
					}
					if (j < input.Length && input[j] == '{')
					{
						int num4 = FindMatchingBrace(input, j);
						if (num4 > j)
						{
							string arg = input.Substring(j + 1, num4 - j - 1);
							string text2 = replacer(arg);
							input = input.Substring(0, num2) + text2 + input.Substring(num4 + 1);
							num = num2 + text2.Length;
							continue;
						}
					}
					num = num3;
				}
			}
			return input;
		}

		private static string ReplaceLatexTwoArgCommand(string input, string[] commands, Func<string, string, string> replacer)
		{
			if (string.IsNullOrEmpty(input))
			{
				return input;
			}
			foreach (string text in commands)
			{
				int num = 0;
				while (num < input.Length)
				{
					int num2 = input.IndexOf(text, num, StringComparison.Ordinal);
					if (num2 < 0)
					{
						break;
					}
					int num3 = num2 + text.Length;
					if (num3 < input.Length && char.IsLetter(input[num3]))
					{
						num = num3;
						continue;
					}
					int j;
					for (j = num3; j < input.Length && char.IsWhiteSpace(input[j]); j++)
					{
					}
					if (j < input.Length && input[j] == '{')
					{
						int num4 = FindMatchingBrace(input, j);
						if (num4 > j)
						{
							int k;
							for (k = num4 + 1; k < input.Length && char.IsWhiteSpace(input[k]); k++)
							{
							}
							if (k < input.Length && input[k] == '{')
							{
								int num5 = FindMatchingBrace(input, k);
								if (num5 > k)
								{
									string arg = input.Substring(j + 1, num4 - j - 1);
									string arg2 = input.Substring(k + 1, num5 - k - 1);
									string text2 = replacer(arg, arg2);
									input = input.Substring(0, num2) + text2 + input.Substring(num5 + 1);
									num = num2 + text2.Length;
									continue;
								}
							}
						}
					}
					num = num3;
				}
			}
			return input;
		}

		private static string ReplaceBraceConstruct(string input, char triggerChar, Func<string, string> replacer)
		{
			if (string.IsNullOrEmpty(input))
			{
				return input;
			}
			int num = 0;
			while (num < input.Length)
			{
				int num2 = input.IndexOf(triggerChar, num);
				if (num2 < 0 || num2 + 1 >= input.Length)
				{
					break;
				}
				if (input[num2 + 1] == '{')
				{
					int num3 = FindMatchingBrace(input, num2 + 1);
					if (num3 > num2 + 1)
					{
						string arg = input.Substring(num2 + 2, num3 - (num2 + 2));
						string text = replacer(arg);
						input = input.Substring(0, num2) + text + input.Substring(num3 + 1);
						num = num2 + text.Length;
						continue;
					}
				}
				num = num2 + 1;
			}
			return input;
		}

		private static int FindMatchingBrace(string s, int openBraceIdx)
		{
			int num = 0;
			for (int i = openBraceIdx; i < s.Length; i++)
			{
				if (s[i] == '\\')
				{
					i++;
				}
				else if (s[i] == '{')
				{
					num++;
				}
				else if (s[i] == '}')
				{
					num--;
					if (num == 0)
					{
						return i;
					}
				}
			}
			return -1;
		}

		public static void StandardizeFootnotes(Document doc, ProfileModel profile = null)
		{
			if (doc == null)
			{
				return;
			}
			try
			{
				Footnotes footnotes = doc.Footnotes;
				if (footnotes == null || footnotes.Count == 0)
				{
					return;
				}
				try
				{
					footnotes.Location = WdFootnoteLocation.wdBeneathText;
				}
				catch
				{
				}
				try
				{
					foreach (Section section in doc.Sections)
					{
						try
						{
							section.Range.Footnotes.Location = WdFootnoteLocation.wdBeneathText;
							if (section.PageSetup.VerticalAlignment != WdVerticalAlignment.wdAlignVerticalTop)
							{
								section.PageSetup.VerticalAlignment = WdVerticalAlignment.wdAlignVerticalTop;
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
				try
				{
					footnotes.ResetSeparator();
				}
				catch
				{
				}
				try
				{
					Range separator = footnotes.Separator;
					if (separator != null)
					{
						for (int num = separator.Paragraphs.Count; num >= 2; num--)
						{
							try
							{
								Paragraph paragraph = separator.Paragraphs[num];
								if (string.IsNullOrWhiteSpace(paragraph.Range.Text))
								{
									Range range = paragraph.Range;
									object Unit = Type.Missing;
									object Count = Type.Missing;
									range.Delete(ref Unit, ref Count);
								}
							}
							catch
							{
							}
						}
						separator.ParagraphFormat.SpaceBefore = 6f;
						separator.ParagraphFormat.SpaceAfter = 2f;
						separator.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					}
				}
				catch
				{
				}
				try
				{
					footnotes.ResetContinuationSeparator();
				}
				catch
				{
				}
				try
				{
					Range continuationSeparator = footnotes.ContinuationSeparator;
					if (continuationSeparator != null)
					{
						for (int num2 = continuationSeparator.Paragraphs.Count; num2 >= 2; num2--)
						{
							try
							{
								Paragraph paragraph2 = continuationSeparator.Paragraphs[num2];
								if (string.IsNullOrWhiteSpace(paragraph2.Range.Text))
								{
									Range range2 = paragraph2.Range;
									object Count = Type.Missing;
									object Unit = Type.Missing;
									range2.Delete(ref Count, ref Unit);
								}
							}
							catch
							{
							}
						}
						continuationSeparator.ParagraphFormat.SpaceBefore = 6f;
						continuationSeparator.ParagraphFormat.SpaceAfter = 2f;
						continuationSeparator.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					}
				}
				catch
				{
				}
				string name = profile?.Typography?.FontName ?? "Times New Roman";
				float size = 10f;
				if (profile?.CustomConfig != null && profile.CustomConfig.SizeFootnote > 0f)
				{
					size = profile.CustomConfig.SizeFootnote;
				}
				int count = footnotes.Count;
				for (int i = 1; i <= count; i++)
				{
					try
					{
						Footnote footnote = footnotes[i];
						Range range3 = footnote.Range;
						if (range3 == null)
						{
							continue;
						}
						range3.Font.Name = name;
						range3.Font.Size = size;
						range3.Font.Bold = 0;
						range3.Font.Italic = 0;
						range3.Font.Underline = WdUnderline.wdUnderlineNone;
						range3.Font.ColorIndex = WdColorIndex.wdAuto;
						try
						{
							Range reference = footnote.Reference;
							if (reference != null)
							{
								reference.Font.Name = name;
								reference.Font.Superscript = -1;
							}
						}
						catch
						{
						}
						int count2 = range3.Paragraphs.Count;
						for (int j = 1; j <= count2; j++)
						{
							try
							{
								Paragraph paragraph3 = range3.Paragraphs[j];
								paragraph3.Range.Font.Name = name;
								paragraph3.Range.Font.Size = size;
								ParagraphFormat format = paragraph3.Format;
								format.Alignment = WdParagraphAlignment.wdAlignParagraphJustify;
								format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
								format.SpaceBefore = 0f;
								format.SpaceAfter = 0f;
								format.FirstLineIndent = 0f;
								format.LeftIndent = 0f;
								format.RightIndent = 0f;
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
			}
			catch
			{
			}
		}
	}
}
