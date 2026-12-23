using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Interfaces;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using HnaVB.Core.Rules;
using HnaVB.Core.Serialization;
using HnaVB.WordEngine.Builders;
using HnaVB.WordEngine.Formatters;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine
{
	public class WordFormatEngine
	{
		private enum ComponentOutcome
		{
			Formatted,
			Rebuilt,
			Converted,
			InsertedTemplate,
			AppendixEnding,
			KeptRawBlock,
			Missing
		}

		private sealed class SymbolFontScope : IDisposable
		{
			private readonly Document _doc;

			private List<Tuple<Range, string>> _runs;

			public SymbolFontScope(Document doc)
			{
				_doc = doc;
				_runs = CaptureSymbolFontRuns(doc);
			}

			public void Dispose()
			{
				if (_runs == null)
				{
					return;
				}
				Restore();
				foreach (Tuple<Range, string> run in _runs)
				{
					Range comObj = run.Item1;
					ComReleaser.Release(ref comObj);
				}
				_runs = null;
			}

			public void Restore()
			{
				if (_runs != null)
				{
					RestoreSymbolFontRuns(_doc, _runs);
				}
			}
		}

		private readonly IRuleEngine _ruleEngine;

		private int _lastTitleZoneStart = -1;

		private int _lastTitleZoneEnd = -1;

		private string _lastDetectedDocType;

		private static readonly Regex LegalGroundDocTypeAfterCanCu = new Regex("^(?:-\\s*)?Căn\\s+cứ\\s+(?:vào\\s+)?(hiến\\s+pháp|bộ\\s+luật|luật|pháp\\s+lệnh|nghị\\s+quyết|nghị\\s+định|quyết\\s+định|thông\\s+tư|chỉ\\s+thị|điều\\s+lệ|hướng\\s+dẫn|quy\\s+định|quy\\s+chế|kết\\s+luận|thông\\s+báo|kế\\s+hoạch|chương\\s+trình|đề\\s+án|công\\s+văn|văn\\s+bản|tờ\\s+trình|thông\\s+tri|lệnh|sắc\\s+lệnh|nội\\s+quy|biên\\s+bản)\\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

		private static readonly Regex YouthMultiLevelNumber = new Regex("^\\s*(\\d{1,2}(?:\\.\\d{1,2}){1,5})\\.?(?=\\s)", RegexOptions.Compiled);

		private static readonly Regex LeadInEnding = new Regex("(như\\s+sau|dưới\\s+đây|sau\\s+đây|cụ\\s+thể(\\s+là|\\s+như\\s+sau)?|bao\\s+gồm|gồm\\s+có|gồm|như\\s+bảng|theo\\s+bảng|tại\\s+bảng|kèm\\s+theo)\\s*:\\s*$", RegexOptions.IgnoreCase);

		private static readonly Regex MissingSpaceAfterMarker = new Regex("^(?:[a-zđ]\\)(?=\\p{L})|\\d{1,2}\\.(?=\\p{L})|[IVX]{1,4}\\.(?=\\p{Lu}))");

		private static readonly Regex MultiSpaceRun = new Regex("(?<=\\S)[ \\u00A0]{2,}(?=\\S)");

		private static readonly Regex SpaceBeforePunct = new Regex("(?<=\\S)[ \\u00A0]+(?=[,;:.)\\]?!])");

		private static readonly Regex SpaceAfterOpenParen = new Regex("(?<=[(\\[])[ \\u00A0]+(?=\\S)");

		private static readonly Regex ManualFillPlaceholderRegex = new Regex("(?i)(?:(?:\\b|^)(?:ng[àa]y|th[áa]ng|n[ăa]m)|(?:^|\\s|[.,;:(\\[])(?:s[oôóốòồỏổõỗọộ]|so)\\s*:?)$", RegexOptions.Compiled);

		internal static readonly string[] SymbolFontNames = new string[7] { "Symbol", "Wingdings", "Wingdings 2", "Wingdings 3", "Webdings", "Marlett", "MT Extra" };

		public IRuleEngine RuleEngine => _ruleEngine;

		public event Action<int, int, string> ProgressChanged;

		/// <summary>Dấu phẩy, chấm phẩy, hai chấm viết liền chữ phía sau («Việt Nam,Chi nhánh», «Điều 5,khoản 2;điểm a», «Kính gửi:Các»).
		/// Số («1,5», «1.234,56», «10:30») không khớp vì sau dấu là chữ số.</summary>
		private static readonly Regex MissingSpaceAfterPunct = new Regex("(?<=[\\p{L}\\p{N})\\]”’\"%])[,;](?=[\\p{L}“‘(\\[])|(?<=\\p{L}):(?=\\p{L})");

		private static bool IsManualFillPlaceholderPrefix(string prefix)
		{
			if (string.IsNullOrEmpty(prefix))
			{
				return false;
			}
			string input = prefix.TrimEnd();
			return ManualFillPlaceholderRegex.IsMatch(input);
		}

		/// <summary>Khoảng trắng đứng sau «ngày», «tháng», «năm», «số» chỉ là chỗ để trống điền tay khi liền sau nó là chỗ điền: hết dòng,
		/// dấu chấm lửng, gạch, chữ số hay «tháng», «năm» kế tiếp. «Việt Nam , Chi nhánh», «hàng năm , các» thì không phải.</summary>
		private static bool IsManualFillGap(string text, int runStart, int runEnd)
		{
			if (!IsManualFillPlaceholderPrefix(text.Substring(0, runStart)))
			{
				return false;
			}
			if (runEnd >= text.Length)
			{
				return true;
			}
			char c = text[runEnd];
			return ".…_/-\r\a\v".IndexOf(c) >= 0 || char.IsDigit(c) || Regex.IsMatch(text.Substring(runEnd), "^(?i)(?:th[áa]ng|n[ăa]m)\\b");
		}

		/// <summary>Dấu câu nằm trong địa chỉ web, thư điện tử: giữ nguyên.</summary>
		private static bool IsInUrlOrEmail(string text, int index)
		{
			int s = index, e = index;
			while (s > 0 && !char.IsWhiteSpace(text[s - 1])) s--;
			while (e < text.Length && !char.IsWhiteSpace(text[e])) e++;
			string token = text.Substring(s, e - s);
			return token.Contains("://") || token.Contains("@") || token.StartsWith("www.", StringComparison.OrdinalIgnoreCase);
		}

		public WordFormatEngine()
		{
			_ruleEngine = new RuleEngine();
		}

		public WordFormatEngine(IRuleEngine ruleEngine)
		{
			_ruleEngine = ruleEngine ?? new RuleEngine();
		}

		public void UpdatePersonalization(UserPersonalization personalization)
		{
			if (personalization != null)
			{
				_ruleEngine?.UpdatePersonalization(personalization);
			}
		}

		private void ReportProgress(int current, int total, string message)
		{
			OperationProgress.Report(current, total, message);
			if (this.ProgressChanged != null)
			{
				try
				{
					this.ProgressChanged(current, total, message);
				}
				catch
				{
				}
			}
		}

		public FormattingResult StandardizeDocument(Document doc, RulePackType? forcedRulePack)
		{
			return StandardizeDocument(doc, forcedRulePack, null);
		}

		public FormattingResult StandardizeDocument(Document doc, RulePackType? forcedRulePack = null, PrintLayoutMode? printLayoutMode = null)
		{
			return StandardizeDocument(doc, forcedRulePack, printLayoutMode, safeMode: false);
		}

		public FormattingResult StandardizeDocument(Document doc, RulePackType? forcedRulePack, PrintLayoutMode? printLayoutMode, bool safeMode)
		{
			return StandardizeDocument(doc, forcedRulePack, printLayoutMode, safeMode, null);
		}

		public FormattingResult StandardizeDocument(Document doc, RulePackType? forcedRulePack, PrintLayoutMode? printLayoutMode, bool safeMode, StandardizeOptions options)
		{
			return StandardizeDocument(doc, forcedRulePack, printLayoutMode, safeMode, options, null);
		}

		public FormattingResult StandardizeDocument(Document doc, RulePackType? forcedRulePack, PrintLayoutMode? printLayoutMode, bool safeMode, StandardizeOptions options, string preferredRulePackConfigId)
		{
			StandardizeOptions standardizeOptions = options ?? StandardizeOptions.All;
			if (doc == null)
			{
				return FormattingResult.Failed(new ArgumentNullException("doc", "Tài liệu Word không được để trống."));
			}
			FormattingResult formattingResult = CheckLegacyEncoding(doc, forcedRulePack);
			if (formattingResult != null)
			{
				return formattingResult;
			}
			Stopwatch stopwatch = Stopwatch.StartNew();
			Application comObj = null;
			try
			{
				comObj = doc.Application;
				SafelyExitTableSelection(doc);
				EnsureEditablePrintView(doc);
				using (new ScreenFreezeScope(comObj))
				{
					using (new SafeUndoScope(comObj))
					{
						try
						{
							UserPersonalization userPersonalization = new JsonProfileRepository().LoadPersonalization();
							if (userPersonalization != null)
							{
								if (!string.IsNullOrWhiteSpace(preferredRulePackConfigId))
								{
									userPersonalization.ActiveRulePackId = preferredRulePackConfigId;
								}
								_ruleEngine.UpdatePersonalization(userPersonalization);
							}
						}
						catch
						{
						}
						using (SymbolFontScope symbolFontScope = new SymbolFontScope(doc))
						{
							ReportProgress(0, 100, "Đang phân tích cấu trúc tài liệu...");
							RulePackType rulePackType;
							if (forcedRulePack.HasValue)
							{
								rulePackType = forcedRulePack.Value;
							}
							else
							{
								string documentSampleText = GetDocumentSampleText(doc);
								rulePackType = _ruleEngine.DetectRulePack(documentSampleText);
							}
							_ruleEngine.SetActiveProfile(rulePackType);
							ProfileModel activeProfile = _ruleEngine.ActiveProfile;
							if (activeProfile != null && activeProfile.PageSetup != null && printLayoutMode.HasValue)
							{
								activeProfile.PageSetup.MirrorMargins = printLayoutMode.Value == PrintLayoutMode.TwoSidedMirror;
							}
							if (standardizeOptions.CleanAIText)
							{
								ReportProgress(3, 100, "Đang làm sạch định dạng văn bản AI (Markdown)...");
								try
								{
									WordToolEngine.StandardizeAIText(doc, doc.Content);
								}
								catch
								{
								}
							}
							ReportProgress(5, 100, "Đang thiết lập phông chữ chuẩn Times New Roman...");
							if (standardizeOptions.FontAndSize)
							{
								try
								{
									string text = activeProfile?.Typography?.FontName ?? "Times New Roman";
									Font font = doc.Content.Font;
									if (!string.Equals(font.Name, text, StringComparison.OrdinalIgnoreCase))
									{
										font.Name = text;
										font.NameAscii = text;
										font.NameOther = text;
										font.NameBi = text;
									}
								}
								catch
								{
								}
								try
								{
									WdColorIndex colorIndex = doc.Content.Font.ColorIndex;
									if (colorIndex != WdColorIndex.wdAuto && colorIndex != WdColorIndex.wdBlack)
									{
										doc.Content.Font.ColorIndex = WdColorIndex.wdAuto;
									}
									WdColorIndex highlightColorIndex = doc.Content.HighlightColorIndex;
									if (highlightColorIndex != WdColorIndex.wdAuto && highlightColorIndex != WdColorIndex.wdAuto)
									{
										doc.Content.HighlightColorIndex = WdColorIndex.wdAuto;
									}
								}
								catch
								{
								}
								symbolFontScope.Restore();
							}
							if (standardizeOptions.ParagraphSpacing)
							{
								try
								{
									ParagraphFormat paragraphFormat = doc.Content.ParagraphFormat;
									if (paragraphFormat.WidowControl != 0)
									{
										paragraphFormat.WidowControl = 0;
									}
									if (paragraphFormat.KeepWithNext != 0)
									{
										paragraphFormat.KeepWithNext = 0;
									}
									if (paragraphFormat.KeepTogether != 0)
									{
										paragraphFormat.KeepTogether = 0;
									}
									if (paragraphFormat.PageBreakBefore != 0)
									{
										paragraphFormat.PageBreakBefore = 0;
									}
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
								}
								catch
								{
								}
								try
								{
									WdBuiltinStyle[] array = new WdBuiltinStyle[8]
									{
										WdBuiltinStyle.wdStyleNormal,
										WdBuiltinStyle.wdStyleHtmlDfn,
										WdBuiltinStyle.wdStyleBodyText,
										WdBuiltinStyle.wdStyleListParagraph,
										WdBuiltinStyle.wdStyleHeading1,
										WdBuiltinStyle.wdStyleHeading2,
										WdBuiltinStyle.wdStyleHeading3,
										WdBuiltinStyle.wdStyleHeading4
									};
									foreach (WdBuiltinStyle wdBuiltinStyle in array)
									{
										try
										{
											Styles styles = doc.Styles;
											object Index = wdBuiltinStyle;
											Style style = styles[ref Index];
											if (style != null)
											{
												ParagraphFormat paragraphFormat2 = style.ParagraphFormat;
												if (paragraphFormat2.WidowControl != 0)
												{
													paragraphFormat2.WidowControl = 0;
												}
												if (paragraphFormat2.KeepWithNext != 0)
												{
													paragraphFormat2.KeepWithNext = 0;
												}
												if (paragraphFormat2.KeepTogether != 0)
												{
													paragraphFormat2.KeepTogether = 0;
												}
												if (paragraphFormat2.PageBreakBefore != 0)
												{
													paragraphFormat2.PageBreakBefore = 0;
												}
												try
												{
													paragraphFormat2.SpaceBeforeAuto = 0;
												}
												catch
												{
												}
												try
												{
													paragraphFormat2.SpaceAfterAuto = 0;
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
							ReportProgress(15, 100, "Đang chuẩn hóa lề trang và khổ giấy A4...");
							if (standardizeOptions.PageSetup)
							{
								PageSetupFormatter.ApplyPageSetup(doc, activeProfile);
							}
							ReportProgress(25, 100, "Đang chuẩn hóa đánh số trang...");
							if (standardizeOptions.PageNumbers)
							{
								HeaderFooterFormatter.ApplyPageNumbers(doc, activeProfile.PageNumber, preserveUserContent: true);
							}
							ReportProgress(35, 100, "Đang chuẩn hóa khối Quốc hiệu & Tiêu đề...");
							ComponentOutcome componentOutcome = (standardizeOptions.HeaderBlock ? FormatHeaderComponent(doc, rulePackType, activeProfile, safeMode, allowTemplateInsert: false) : ComponentOutcome.Missing);
							ReportProgress(40, 100, DescribeOutcome("Tiêu đề", componentOutcome));
							ReportProgress(45, 100, "Đang chuẩn hóa Tên loại văn bản & Trích yếu...");
							if (standardizeOptions.TitleAndSubject)
							{
								StandardizeTitleAndAbstract(doc, rulePackType, preserveLayout: true);
							}
							ReportProgress(50, 100, "Đang chuẩn hóa font chữ, cỡ chữ và giãn dòng các đoạn...");
							int paragraphs = 0;
							if (standardizeOptions.FontAndSize || standardizeOptions.ParagraphSpacing)
							{
								paragraphs = FormatAllParagraphs(doc, activeProfile, delegate(int cur, int tot)
								{
									int current = 50 + (int)Math.Round(22.0 * (double)cur / (double)tot);
									ReportProgress(current, 100, $"Đang chuẩn hóa đoạn văn ({cur}/{tot})...");
								}, standardizeOptions.FontAndSize, standardizeOptions.ParagraphSpacing, standardizeOptions.TitleAndSubject);
							}
							ReportProgress(74, 100, "Đang chuẩn hóa khối Chữ ký & Nơi nhận...");
							ComponentOutcome componentOutcome2 = (standardizeOptions.SignatureBlock ? FormatSignatureComponent(doc, rulePackType, safeMode, allowTemplateInsert: false) : ComponentOutcome.Missing);
							ReportProgress(76, 100, DescribeOutcome("Chữ ký & Nơi nhận", componentOutcome2));
							ReportProgress(78, 100, "Đang chuẩn hóa bảng biểu nội dung...");
							int tables = 0;
							if (standardizeOptions.Tables)
							{
								TableFormatter.FormatTables(doc, activeProfile.TablePreset);
								tables = doc.Tables.Count;
							}
							ReportProgress(80, 100, "Đang chuẩn hóa dấu câu, khoảng trắng và trang trắng thừa...");
							if (standardizeOptions.PunctuationAndSpaces)
							{
								try
								{
									CleanupInlineSpacing(doc);
								}
								catch
								{
								}
							}
							if (standardizeOptions.RemoveBlankPages)
							{
								try
								{
									RemoveTrailingBlankPages(doc);
								}
								catch
								{
								}
							}
							if (standardizeOptions.Formulas)
							{
								ReportProgress(84, 100, "Đang chuẩn hóa công thức toán học...");
								try
								{
									WordToolEngine.StandardizeFormulas(doc, doc.Content);
								}
								catch
								{
								}
							}
							if (standardizeOptions.ItalicQuotes)
							{
								ReportProgress(86, 100, "Đang in nghiêng nội dung trong ngoặc đơn và ngoặc kép...");
								try
								{
									WordToolEngine.ItalicizeParenthesesAndQuotes(doc.Content);
								}
								catch
								{
								}
							}
							if (standardizeOptions.FontAndSize || standardizeOptions.ParagraphSpacing)
							{
								try
								{
									WordToolEngine.StandardizeFootnotes(doc, activeProfile);
								}
								catch
								{
								}
							}
							ReportProgress(92, 100, "Bảo toàn nội dung, tên riêng và trích dẫn...");
							ReportProgress(94, 100, "Bảo toàn ngắt phần (section) giữa văn bản...");
							ReportProgress(96, 100, "Đang hoàn tất và đồng bộ cấu trúc văn bản...");
							bool flag = componentOutcome == ComponentOutcome.Formatted || componentOutcome == ComponentOutcome.Rebuilt || componentOutcome == ComponentOutcome.Converted || componentOutcome == ComponentOutcome.InsertedTemplate;
							bool flag2 = componentOutcome2 == ComponentOutcome.Formatted || componentOutcome2 == ComponentOutcome.Rebuilt || componentOutcome2 == ComponentOutcome.Converted || componentOutcome2 == ComponentOutcome.InsertedTemplate;
							int num = (flag ? 1 : 0) + (flag2 ? 1 : 0);
							int componentsFormatted = 0;
							if ((standardizeOptions.HeaderBlock || standardizeOptions.SignatureBlock) && (!flag || !flag2 || doc.Tables.Count > num))
							{
								componentsFormatted = SemanticComponentFormatter.Apply(doc, activeProfile, null, standardizeOptions.Tables);
							}
							if (standardizeOptions.SignatureBlock && componentOutcome2 == ComponentOutcome.KeptRawBlock)
							{
								try
								{
									EnforceSignatureSectionFontSize14(doc, rulePackType, activeProfile);
								}
								catch
								{
								}
							}
							if (standardizeOptions.AntiRunt)
							{
								ReportProgress(98, 100, "Đang xử lý chống rớt chữ cuối đoạn...");
								try
								{
									WordToolEngine.PreventRunts(doc.Content);
								}
								catch
								{
								}
							}
							ReportProgress(100, 100, "Hoàn thành chuẩn hóa văn bản.");
							stopwatch.Stop();
							FormattingResult formattingResult2 = FormattingResult.Succeeded(rulePackType, paragraphs, tables, stopwatch.ElapsedMilliseconds);
							formattingResult2.ComponentsFormatted = componentsFormatted;
							formattingResult2.SafeModeApplied = safeMode;
							formattingResult2.HeaderStatus = DescribeOutcome("Tiêu đề", componentOutcome);
							formattingResult2.SignatureStatus = DescribeOutcome("Chữ ký & Nơi nhận", componentOutcome2);
							return formattingResult2;
						}
					}
				}
			}
			catch (Exception ex)
			{
				return FormattingResult.Failed(ex);
			}
			finally
			{
				ComReleaser.Release(ref comObj);
			}
		}

		public FormattingResult StandardizeDocument(Document doc, ProfileModel profile)
		{
			if (profile == null)
			{
				return StandardizeDocument(doc, (RulePackType?)null);
			}
			_ruleEngine.SetActiveProfile(profile.RulePack);
			return StandardizeDocument(doc, profile.RulePack);
		}

		public FormattingResult StandardizeSelection(Selection selection, RulePackType? forcedRulePack = null, StandardizeOptions options = null)
		{
			StandardizeOptions standardizeOptions = options ?? StandardizeOptions.All;
			if (selection == null || selection.Range == null)
			{
				return FormattingResult.Failed(new ArgumentNullException("selection", "Vùng chọn không hợp lệ."));
			}
			Stopwatch stopwatch = Stopwatch.StartNew();
			Application comObj = null;
			try
			{
				comObj = selection.Application;
				if (selection.Range.StoryType != WdStoryType.wdMainTextStory)
				{
					return FormattingResult.Failed(new InvalidOperationException("Chỉ có thể chuẩn hóa vùng chọn trong nội dung chính của văn bản."));
				}
				using (new ScreenFreezeScope(comObj))
				{
					using (new SafeUndoScope(comObj, "HNA Văn bản Chuẩn Hóa Vùng Chọn"))
					{
						RulePackType rulePackType = (forcedRulePack.HasValue ? forcedRulePack.Value : _ruleEngine.ActiveProfile.RulePack);
						try
						{
							UserPersonalization userPersonalization = new JsonProfileRepository().LoadPersonalization();
							if (userPersonalization != null)
							{
								_ruleEngine.UpdatePersonalization(userPersonalization);
							}
						}
						catch
						{
						}
						_ruleEngine.SetActiveProfile(rulePackType);
						ProfileModel activeProfile = _ruleEngine.ActiveProfile;
						Document document = selection.Document;
						if (standardizeOptions.CleanAIText && document != null)
						{
							try
							{
								WordToolEngine.StandardizeAIText(document, selection.Range);
							}
							catch
							{
							}
						}
						if (standardizeOptions.ParagraphSpacing)
						{
							try
							{
								selection.Range.ParagraphFormat.WidowControl = 0;
								selection.Range.ParagraphFormat.KeepWithNext = 0;
								selection.Range.ParagraphFormat.KeepTogether = 0;
								selection.Range.ParagraphFormat.PageBreakBefore = 0;
								try
								{
									selection.Range.ParagraphFormat.SpaceBeforeAuto = 0;
								}
								catch
								{
								}
								try
								{
									selection.Range.ParagraphFormat.SpaceAfterAuto = 0;
								}
								catch
								{
								}
							}
							catch
							{
							}
						}
						Paragraphs comObj2 = selection.Paragraphs;
						int count = comObj2.Count;
						int num = 0;
						int totalParagraphs = document?.Paragraphs.Count ?? count;
						string documentType = DetectPrimaryDocumentType(document);
						if (standardizeOptions.FontAndSize || standardizeOptions.ParagraphSpacing)
						{
							for (int i = 1; i <= count; i++)
							{
								OperationProgress.Step();
								if (i % 3 == 0 || i == count)
								{
									ReportProgress(10 + (int)(85.0 * (double)i / (double)Math.Max(1, count)), 100, $"Đang chuẩn hóa đoạn trong vùng chọn ({i}/{count})...");
								}
								Paragraph comObj3 = null;
								try
								{
									comObj3 = comObj2[i];
									string text = comObj3.Range.Text;
									if (string.IsNullOrEmpty(text) || text.Trim().Length == 0 || comObj3.Range.Tables.Count > 0)
									{
										continue;
									}
									int paragraphIndex = FindParagraphIndex(document, comObj3.Range.Start, i);
									SemanticRole semanticRole = _ruleEngine.ClassifyParagraph(text, paragraphIndex, totalParagraphs, isInTable: false);
									if (!IsProtectedFromBodySelection(semanticRole))
									{
										if (semanticRole == SemanticRole.LegalGround && !RegexPatterns.LegalGround.IsMatch(text))
										{
											semanticRole = SemanticRole.BodyText;
										}
										ComponentStyle componentStyle = DocumentStyleResolver.Resolve(activeProfile, semanticRole, documentType);
										ParagraphFormatter.FormatParagraph(comObj3, componentStyle, activeProfile.Typography, bulkDefaultsApplied: false, standardizeOptions.FontAndSize, standardizeOptions.ParagraphSpacing);
										if (standardizeOptions.FontAndSize && (semanticRole == SemanticRole.BodyText || semanticRole == SemanticRole.ClauseText || semanticRole == SemanticRole.PointText) && comObj3.Range.Font.Italic != 0)
										{
											comObj3.Range.Font.Italic = 0;
										}
										if (standardizeOptions.FontAndSize && RulePackTraits.IsYouthUnion(activeProfile.RulePack))
										{
											ApplyYouthMultiLevelStyle(comObj3, (text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
												.Trim());
										}
										if (standardizeOptions.FontAndSize && componentStyle != null && componentStyle.UnderlineRule != UnderlineRuleType.None && semanticRole != SemanticRole.DocumentType && semanticRole != SemanticRole.SubjectExcerpt)
										{
											UnderlineFormatter.ApplyUnderlineRule(comObj3, componentStyle.UnderlineRule);
										}
										num++;
									}
								}
								catch
								{
								}
								finally
								{
									ComReleaser.Release(ref comObj3);
								}
							}
						}
						if (standardizeOptions.PunctuationAndSpaces && document != null)
						{
							try
							{
								CleanupInlineSpacing(document, comObj2);
							}
							catch
							{
							}
						}
						ComReleaser.Release(ref comObj2);
						if (standardizeOptions.Formulas && document != null)
						{
							try
							{
								WordToolEngine.StandardizeFormulas(document, selection.Range);
							}
							catch
							{
							}
						}
						if (standardizeOptions.ItalicQuotes)
						{
							try
							{
								WordToolEngine.ItalicizeParenthesesAndQuotes(selection.Range);
							}
							catch
							{
							}
						}
						if (standardizeOptions.AntiRunt)
						{
							try
							{
								WordToolEngine.PreventRunts(selection.Range);
							}
							catch
							{
							}
						}
						stopwatch.Stop();
						return FormattingResult.Succeeded(rulePackType, num, 0, stopwatch.ElapsedMilliseconds);
					}
				}
			}
			catch (Exception ex)
			{
				return FormattingResult.Failed(ex);
			}
			finally
			{
				ComReleaser.Release(ref comObj);
			}
		}

		private static int FindParagraphIndex(Document doc, int rangeStart, int fallback)
		{
			if (doc == null)
			{
				return fallback;
			}
			try
			{
				int count = doc.Paragraphs.Count;
				for (int i = 1; i <= count; i++)
				{
					OperationProgress.Step();
					Paragraph comObj = doc.Paragraphs[i];
					try
					{
						if (comObj.Range.Start >= rangeStart || comObj.Range.End > rangeStart)
						{
							return i;
						}
					}
					finally
					{
						ComReleaser.Release(ref comObj);
					}
				}
			}
			catch
			{
			}
			return fallback;
		}

		public static void SafelyExitTableSelection(Document doc)
		{
			if (doc == null)
			{
				return;
			}
			try
			{
				Application application = doc.Application;
				if (application == null)
				{
					return;
				}
				Selection selection = application.Selection;
				if (selection == null)
				{
					return;
				}
				bool flag = false;
				try
				{
					flag = (bool)(dynamic)selection.get_Information(WdInformation.wdWithInTable);
				}
				catch
				{
				}
				int num = 0;
				try
				{
					num = selection.Tables.Count;
				}
				catch
				{
				}
				if (!flag && num == 0)
				{
					return;
				}
				try
				{
					object Start = Math.Max(0, doc.Content.End - 1);
					object End = doc.Content.End;
					Range range = doc.Range(ref Start, ref End);
					if ((bool)(dynamic)range.get_Information(WdInformation.wdWithInTable))
					{
						doc.Content.InsertParagraphAfter();
					}
				}
				catch
				{
				}
				try
				{
					if (num > 0)
					{
						Range range2 = selection.Tables[1].Range;
						object Direction = WdCollapseDirection.wdCollapseEnd;
						range2.Collapse(ref Direction);
						int num2 = 0;
						while ((bool)(dynamic)range2.get_Information(WdInformation.wdWithInTable) && ++num2 <= 5)
						{
							if (range2.Tables.Count > 0)
							{
								range2 = range2.Tables[1].Range;
								range2.Collapse(ref Direction);
							}
							else
							{
								object Unit = WdUnits.wdParagraph;
								object Count = 1;
								range2.Move(ref Unit, ref Count);
							}
						}
						if (!(bool)(dynamic)range2.get_Information(WdInformation.wdWithInTable))
						{
							range2.Select();
							return;
						}
					}
				}
				catch
				{
				}
				try
				{
					int num3 = 0;
					foreach (Paragraph paragraph in doc.Paragraphs)
					{
						if (++num3 <= 20)
						{
							if (!(bool)(dynamic)paragraph.Range.get_Information(WdInformation.wdWithInTable) && paragraph.Range.Tables.Count == 0)
							{
								object Direction2 = WdCollapseDirection.wdCollapseStart;
								Range range3 = paragraph.Range;
								range3.Collapse(ref Direction2);
								range3.Select();
								return;
							}
							continue;
						}
						break;
					}
				}
				catch
				{
				}
				try
				{
					object Start2 = Math.Max(0, doc.Content.End - 1);
					object End2 = doc.Content.End;
					Range range4 = doc.Range(ref Start2, ref End2);
					if (!(bool)(dynamic)range4.get_Information(WdInformation.wdWithInTable))
					{
						range4.Select();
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

		public static void EnsureEditablePrintView(Document doc)
		{
			if (doc == null)
			{
				return;
			}
			try
			{
				if (doc.ActiveWindow != null && doc.ActiveWindow.View != null)
				{
					if (doc.ActiveWindow.View.ReadingLayout)
					{
						doc.ActiveWindow.View.ReadingLayout = false;
					}
					if (doc.ActiveWindow.View.Type == WdViewType.wdReadingView)
					{
						doc.ActiveWindow.View.Type = WdViewType.wdPrintView;
					}
				}
			}
			catch
			{
			}
		}

		private static bool IsHeaderRebuildSafe(Document doc, Table existingHeader, RulePackType rulePack)
		{
			if (existingHeader != null)
			{
				return true;
			}
			if (doc == null)
			{
				return false;
			}
			int num = 0;
			int num2 = Math.Min(doc.Paragraphs.Count, 20);
			bool flag = false;
			bool flag2 = false;
			try
			{
				for (int i = 1; i <= num2; i++)
				{
					OperationProgress.Step();
					Paragraph comObj = doc.Paragraphs[i];
					try
					{
						if (comObj.Range.Tables.Count > 0)
						{
							continue;
						}
						string text = (comObj.Range.Text ?? string.Empty).Replace("\r", "").Replace("\n", "").Replace("\a", "")
							.Trim();
						if (text.Length != 0)
						{
							string text2 = ConvertToUnsigned(text).ToUpperInvariant();
							if (HeaderRebuilder.IsDocumentTitle(text) || RegexPatterns.DirectRecipient.IsMatch(text) || RegexPatterns.LegalGround.IsMatch(text) || text2.StartsWith("KINH GUI") || text2.StartsWith("CAN CU") || IsRomanNumeralHeading(text) || Regex.IsMatch(text2, "^DIEU\\s+\\d+\\b") || (text.Length > 90 && (text.EndsWith(".") || text.EndsWith(";"))))
							{
								break;
							}
							if (RegexPatterns.NationalHeader.IsMatch(text) || RegexPatterns.Motto.IsMatch(text) || HeaderRebuilder.IsMottoLine(text) || RegexPatterns.PartyHeader.IsMatch(text) || RegexPatterns.YouthUnionHeader.IsMatch(text))
							{
								num++;
							}
							if (RegexPatterns.AdminAgency.IsMatch(text) || RegexPatterns.PartyAgency.IsMatch(text) || RegexPatterns.MilitaryAgency.IsMatch(text) || RegexPatterns.YouthUnionAgency.IsMatch(text))
							{
								flag = true;
							}
							if (RegexPatterns.DocumentNumberGeneral.IsMatch(text) || RegexPatterns.DocumentDate.IsMatch(text))
							{
								flag2 = true;
							}
						}
					}
					finally
					{
						ComReleaser.Release(ref comObj);
					}
				}
			}
			catch
			{
				return false;
			}
			if (flag)
			{
				num++;
			}
			if (flag2)
			{
				num++;
			}
			if (num >= 2)
			{
				if (!flag)
				{
					return RulePackTraits.UsesOrganizationHeader(rulePack);
				}
				return true;
			}
			return false;
		}

		private static bool IsLikelyDocumentTitle(string text, int paragraphIndex, bool hasEnteredBodyStructure)
		{
			if (string.IsNullOrWhiteSpace(text) || paragraphIndex > 30 || hasEnteredBodyStructure)
			{
				return false;
			}
			string text2 = text.Replace("\r", "").Replace("\n", "").Replace("\a", "")
				.Trim();
			if (text2.Length < 3 || text2.Length > 120)
			{
				return false;
			}
			if (text2.EndsWith(".") || text2.EndsWith(";"))
			{
				return false;
			}
			string text3 = ConvertToUnsigned(text2).ToUpperInvariant();
			if (text3.StartsWith("CAN CU") || text3.StartsWith("THEO ") || (text3.StartsWith("BAO CAO ") && text2.Length > 45))
			{
				return false;
			}
			if (!HeaderRebuilder.IsDocumentTitle(text2) && !RegexPatterns.DocumentType.IsMatch(text2))
			{
				return false;
			}
			bool num = text2.ToUpperInvariant() == text2;
			bool result = text2.Length <= 35 && !text2.Contains(",");
			if (!num)
			{
				return result;
			}
			return true;
		}

		private static bool IsProtectedFromBodySelection(SemanticRole role)
		{
			switch (role)
			{
			case SemanticRole.NationalHeader:
			case SemanticRole.Motto:
			case SemanticRole.PartyHeader:
			case SemanticRole.SuperiorAgency:
			case SemanticRole.IssuingAgency:
			case SemanticRole.DocumentNumber:
			case SemanticRole.DocumentDate:
			case SemanticRole.DocumentType:
			case SemanticRole.SubjectExcerpt:
			case SemanticRole.DispatchSubject:
			case SemanticRole.SignAuthority:
			case SemanticRole.SignTitle:
			case SemanticRole.SignerName:
			case SemanticRole.SignRankName:
			case SemanticRole.RecipientHeader:
			case SemanticRole.RecipientItem:
			case SemanticRole.UrgencyIndicator:
			case SemanticRole.SecurityIndicator:
			case SemanticRole.CirculationScope:
			case SemanticRole.DraftIndicator:
				return true;
			default:
				return false;
			}
		}

		public FormattingResult ApplyPageSetupOnly(Document doc, ProfileModel profile)
		{
			return ApplyPageSetupOnly(doc, profile, null);
		}

		public FormattingResult ApplyPageSetupOnly(Document doc, ProfileModel profile = null, PrintLayoutMode? printLayoutMode = null)
		{
			if (doc == null)
			{
				return FormattingResult.Failed(new ArgumentNullException("doc"));
			}
			Stopwatch stopwatch = Stopwatch.StartNew();
			Application comObj = null;
			try
			{
				comObj = doc.Application;
				using (new ScreenFreezeScope(comObj))
				{
					using (new SafeUndoScope(comObj, "HNA Văn bản Chuẩn Hóa Lề Trang"))
					{
						ProfileModel profileModel = profile ?? _ruleEngine.ActiveProfile;
						if (profileModel != null && profileModel.PageSetup != null && printLayoutMode.HasValue)
						{
							profileModel.PageSetup.MirrorMargins = printLayoutMode.Value == PrintLayoutMode.TwoSidedMirror;
						}
						PageSetupFormatter.ApplyPageSetup(doc, profileModel);
						stopwatch.Stop();
						return FormattingResult.Succeeded(profileModel.RulePack, 0, 0, stopwatch.ElapsedMilliseconds);
					}
				}
			}
			catch (Exception ex)
			{
				return FormattingResult.Failed(ex);
			}
			finally
			{
				ComReleaser.Release(ref comObj);
			}
		}

		public FormattingResult ApplyTablesOnly(Document doc, TablePreset preset = null)
		{
			if (doc == null)
			{
				return FormattingResult.Failed(new ArgumentNullException("doc"));
			}
			EnsureEditablePrintView(doc);
			Stopwatch stopwatch = Stopwatch.StartNew();
			Application comObj = null;
			try
			{
				comObj = doc.Application;
				using (new ScreenFreezeScope(comObj))
				{
					using (new SafeUndoScope(comObj, "HNA Văn bản Chuẩn Hóa Bảng Biểu"))
					{
						TablePreset preset2 = preset ?? _ruleEngine.ActiveProfile.TablePreset;
						TableFormatter.FormatTables(doc, preset2);
						stopwatch.Stop();
						return FormattingResult.Succeeded(_ruleEngine.ActiveProfile.RulePack, 0, doc.Tables.Count, stopwatch.ElapsedMilliseconds);
					}
				}
			}
			catch (Exception ex)
			{
				return FormattingResult.Failed(ex);
			}
			finally
			{
				ComReleaser.Release(ref comObj);
			}
		}

		public FormattingResult FixDocumentTables(Document doc, RulePackType? forcedRulePack = null)
		{
			if (forcedRulePack.HasValue)
			{
				_ruleEngine.SetActiveProfile(forcedRulePack.Value);
			}
			return ApplyTablesOnly(doc, _ruleEngine.ActiveProfile.TablePreset);
		}

		public FormattingResult FixDocumentSpacing(Document doc, RulePackType? forcedRulePack = null)
		{
			if (doc == null)
			{
				return FormattingResult.Failed(new ArgumentNullException("doc"));
			}
			Stopwatch stopwatch = Stopwatch.StartNew();
			Application comObj = null;
			try
			{
				comObj = doc.Application;
				using (new ScreenFreezeScope(comObj))
				{
					using (new SafeUndoScope(comObj, "HNA Văn bản Chuẩn Hóa Giãn Dòng & Đoạn"))
					{
						RulePackType rulePackType = (forcedRulePack.HasValue ? forcedRulePack.Value : _ruleEngine.ActiveProfile.RulePack);
						_ruleEngine.SetActiveProfile(rulePackType);
						ProfileModel activeProfile = _ruleEngine.ActiveProfile;
						int paragraphs = FormatAllParagraphs(doc, activeProfile);
						stopwatch.Stop();
						return FormattingResult.Succeeded(rulePackType, paragraphs, 0, stopwatch.ElapsedMilliseconds);
					}
				}
			}
			catch (Exception ex)
			{
				return FormattingResult.Failed(ex);
			}
			finally
			{
				ComReleaser.Release(ref comObj);
			}
		}

		public FormattingResult ApplyPageNumbersOnly(Document doc, PageNumberPreset preset = null)
		{
			if (doc == null)
			{
				return FormattingResult.Failed(new ArgumentNullException("doc"));
			}
			Stopwatch stopwatch = Stopwatch.StartNew();
			Application comObj = null;
			try
			{
				comObj = doc.Application;
				using (new ScreenFreezeScope(comObj))
				{
					using (new SafeUndoScope(comObj, "HNA Văn bản Đánh Số Trang"))
					{
						PageNumberPreset preset2 = preset ?? _ruleEngine.ActiveProfile.PageNumber;
						HeaderFooterFormatter.ApplyPageNumbers(doc, preset2);
						stopwatch.Stop();
						return FormattingResult.Succeeded(_ruleEngine.ActiveProfile.RulePack, 0, 0, stopwatch.ElapsedMilliseconds);
					}
				}
			}
			catch (Exception ex)
			{
				return FormattingResult.Failed(ex);
			}
			finally
			{
				ComReleaser.Release(ref comObj);
			}
		}

		/// <summary>Quy chuẩn ghi trong một mẫu đã lưu; mẫu không ghi mã thì theo quy chuẩn đang dùng (nếu cùng loại).</summary>
		private ProfileModel ProfileForTemplate(RulePackType type, string configId)
		{
			ProfileModel active = _ruleEngine.ActiveProfile;
			if (active != null && active.RulePack == type && (string.IsNullOrEmpty(configId) || string.Equals(active.CustomConfig?.Id, configId, StringComparison.OrdinalIgnoreCase)))
			{
				return active;
			}
			return _ruleEngine.BuildProfileFor(type, configId);
		}

		public Table InsertAgencyHeader(Document doc, AgencyProfile agency, ProfileModel profile = null)
		{
			if (doc == null)
			{
				return null;
			}
			ProfileModel profileModel = profile;
			if (profileModel == null)
			{
				profileModel = ((agency == null) ? _ruleEngine.ActiveProfile : ProfileForTemplate(agency.RulePack, agency.RulePackId));
			}
			Application application = doc.Application;
			using (new ScreenFreezeScope(application))
			{
				using (new SafeUndoScope(application, "HNA Văn bản Chèn Khối Tiêu Đề"))
				{
					return NationalHeaderBuilder.InsertOrUpdateHeaderTable(doc, profileModel, agency);
				}
			}
		}

		public Table InsertSignerBlock(Document doc, SignerProfile signer, RecipientProfile recipient, ProfileModel profile = null)
		{
			if (doc == null)
			{
				return null;
			}
			ProfileModel profileModel = profile;
			if (profileModel == null)
			{
				profileModel = ((signer == null) ? _ruleEngine.ActiveProfile : ProfileForTemplate(signer.RulePack, signer.RulePackId));
			}
			Application application = doc.Application;
			using (new ScreenFreezeScope(application))
			{
				using (new SafeUndoScope(application, "HNA Văn bản Chèn Khối Ký Tên"))
				{
					return SignerBlockBuilder.InsertOrUpdateSignerTable(doc, profileModel, signer, recipient);
				}
			}
		}

		private static string ConvertToUnsigned(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return "";
			}
			string pattern = "\\p{IsCombiningDiacriticalMarks}+";
			return Regex.Replace(text.Normalize(NormalizationForm.FormD), pattern, string.Empty).Replace('đ', 'd').Replace('Đ', 'D');
		}

		public static bool IsBodyStarter(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			string text2 = text.Replace("\r", "").Replace("\n", "").Replace("\a", "")
				.Trim();
			if (text2.Length == 0)
			{
				return false;
			}
			string text3 = ConvertToUnsigned(text2).ToUpperInvariant();
			bool flag = text2.Length > 5 && text2.ToUpperInvariant() == text2;
			if (!flag && (text3.StartsWith("QUA KIEM TRA") || text3.StartsWith("QUA ") || text3.StartsWith("CAN CU") || text3.StartsWith("XET ") || text3.StartsWith("THOI GIAN QUA") || text3.StartsWith("TRONG NHUNG NAM QUA") || text3.StartsWith("TRONG THOI GIAN QUA")))
			{
				return true;
			}
			if (!flag && (text3.StartsWith("THUC HIEN") || text3.StartsWith("NHAM ") || text3.StartsWith("DE ")) && (text2.EndsWith(":") || text3.EndsWith("NHU SAU:") || text3.EndsWith("NHU SAU :") || (text2.Length > 80 && text2.EndsWith("."))))
			{
				return true;
			}
			if (text3.StartsWith("KINH GUI") || text3.StartsWith("DIEU ") || text3.StartsWith("QUYET DINH:") || text3.StartsWith("BAN HANH:") || text3.StartsWith("QUY DINH:") || text3.StartsWith("THONG BAO:") || text3.StartsWith("KET LUAN:") || text3.StartsWith("I. ") || text3.StartsWith("II. ") || text3.StartsWith("III. ") || text3.StartsWith("IV. ") || text3.StartsWith("V. ") || text3.StartsWith("VI. ") || text3.StartsWith("VII. ") || text3.StartsWith("1. ") || text3.StartsWith("2. ") || text3.StartsWith("3. ") || text3.StartsWith("- ") || text3.StartsWith("+ ") || text3.StartsWith("NOI NHAN") || text3.StartsWith("TM.") || text3.StartsWith("KT.") || text3.StartsWith("PHAN ") || text3.StartsWith("CHUONG ") || text3.StartsWith("MUC ") || text3.StartsWith("TIEU MUC "))
			{
				return true;
			}
			if (text3.EndsWith("NHU SAU:") || text3.EndsWith("NHU SAU :") || text3.EndsWith(":"))
			{
				return true;
			}
			if (!char.IsLower(text2[0]) && text2.Length > 200)
			{
				return true;
			}
			return false;
		}

		public static bool IsBareHeadingLabel(string text)
		{
			string text2 = (text ?? "").Trim().TrimEnd('.', ':').Trim();
			if (Regex.IsMatch(text2, "^((Chương|Phần)\\s+([IVXLCDM]+|\\d+)|Phần\\s+thứ\\s+\\p{L}+)$", RegexOptions.IgnoreCase))
			{
				return text2.Length <= 30;
			}
			return false;
		}

		public static bool IsHeadingTitleLine(string text)
		{
			string text2 = (text ?? "").Trim();
			if (text2.Length < 2 || text2.Length > 250)
			{
				return false;
			}
			if (RegexPatterns.ArticleTitle.IsMatch(text2) || RegexPatterns.ChapterHeader.IsMatch(text2) || RegexPatterns.PartHeader.IsMatch(text2) || IsRomanNumeralHeading(text2) || IsClauseHeading(text2) || RegexPatterns.PointLetter.IsMatch(text2))
			{
				return false;
			}
			bool result = false;
			string text3 = text2;
			foreach (char c in text3)
			{
				if (char.IsLetter(c))
				{
					result = true;
					if (char.IsLower(c))
					{
						return false;
					}
				}
			}
			return result;
		}

		public static bool IsRomanNumeralHeading(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			string text2 = text.Trim();
			if (text2.Length < 3)
			{
				return false;
			}
			int num = text2.IndexOf('.');
			int num2 = text2.IndexOf("- ", StringComparison.Ordinal);
			if (num2 >= 1 && num2 <= 6 && (num < 0 || num2 < num))
			{
				num = num2;
			}
			if (num >= 1 && num <= 6)
			{
				string text3 = text2.Substring(0, num).Trim().ToUpperInvariant();
				if (text3 != null)
				{
					switch (text3.Length)
					{
					case 1:
					{
						char c = text3[0];
						if (c != 'I' && c != 'V' && c != 'X')
						{
							break;
						}
						goto IL_0153;
					}
					case 2:
					{
						char c = text3[1];
						if (c != 'I')
						{
							if (c != 'V')
							{
								if (c != 'X' || !(text3 == "IX"))
								{
									break;
								}
							}
							else if (!(text3 == "IV"))
							{
								break;
							}
						}
						else if (!(text3 == "II") && !(text3 == "VI"))
						{
							break;
						}
						goto IL_0153;
					}
					case 3:
					{
						char c = text3[0];
						if (c != 'I')
						{
							if (c != 'V' || !(text3 == "VII"))
							{
								break;
							}
						}
						else if (!(text3 == "III"))
						{
							break;
						}
						goto IL_0153;
					}
					case 4:
						{
							if (!(text3 == "VIII"))
							{
								break;
							}
							goto IL_0153;
						}
						IL_0153:
						return true;
					}
				}
			}
			return false;
		}

		public static bool IsTitledClause(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			string text2 = text.Replace("\r", "").Replace("\a", "").Trim();
			if (text2.Length == 0 || text2.Length > 240)
			{
				return false;
			}
			char c = text2[text2.Length - 1];
			if (c == '.' || c == ';' || c == ',')
			{
				return false;
			}
			if (Regex.Replace(Regex.Replace(text2, "^(?:\\d+|[A-Za-zĐđ])\\.\\s*", ""), "“[^”]*”|\"[^\"]*\"", "").IndexOfAny(new char[4] { '.', ';', '!', '?' }) >= 0)
			{
				return false;
			}
			return true;
		}

		public static int GetYouthMultiLevelDepth(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return 0;
			}
			Match match = YouthMultiLevelNumber.Match(text);
			if (!match.Success)
			{
				return 0;
			}
			return match.Groups[1].Value.Split('.').Length;
		}

		private static void ApplyYouthMultiLevelStyle(Paragraph p, string cleanTxt)
		{
			int youthMultiLevelDepth = GetYouthMultiLevelDepth(cleanTxt);
			if (youthMultiLevelDepth < 2 || p == null)
			{
				return;
			}
			int bold = ((youthMultiLevelDepth == 2) ? (-1) : 0);
			int italic = ((youthMultiLevelDepth <= 3) ? (-1) : 0);
			try
			{
				if (IsTitledClause(YouthMultiLevelNumber.Replace(cleanTxt, "").Trim().TrimEnd(':')))
				{
					p.Range.Font.Bold = bold;
					p.Range.Font.Italic = italic;
					p.Format.KeepWithNext = 0;
					p.Format.KeepTogether = 0;
					return;
				}
				string input = p.Range.Text ?? "";
				Match match = YouthMultiLevelNumber.Match(input);
				if (match.Success && p.Range.Fields.Count == 0)
				{
					p.Range.Font.Bold = 0;
					p.Range.Font.Italic = 0;
					Range comObj = p.Range.Duplicate;
					comObj.SetRange(p.Range.Start, p.Range.Start + match.Length);
					comObj.Font.Bold = bold;
					comObj.Font.Italic = italic;
					ComReleaser.Release(ref comObj);
				}
			}
			catch
			{
			}
		}

		public static bool IsClauseHeading(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			string text2 = text.Trim();
			if (text2.Length < 3)
			{
				return false;
			}
			int num = text2.IndexOf('.');
			if (num >= 1 && num <= 4 && int.TryParse(text2.Substring(0, num).Trim(), out var result) && result >= 1 && result <= 99)
			{
				return true;
			}
			return false;
		}

		public static bool IsLetterHeading(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			string text2 = text.Trim();
			if (text2.Length < 3 || text2.Length > 80)
			{
				return false;
			}
			if (char.IsLetter(text2[0]) && text2[1] == '.' && (text2[2] == ' ' || text2[2] == '\t' || text2[2] == '\u00a0'))
			{
				char c = char.ToUpperInvariant(text2[0]);
				if ((c >= 'A' && c <= 'Z') || c == 'Đ')
				{
					return true;
				}
			}
			return false;
		}

		public static bool IsLeadInSentence(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			return LeadInEnding.IsMatch(text.Replace("\r", "").Replace("\a", "").Trim());
		}

		/// <summary>only: chỉ dọn các đoạn này (chuẩn hoá vùng chọn); bỏ trống là cả văn bản.</summary>
		private static int CleanupInlineSpacing(Document doc, Paragraphs only = null)
		{
			try
			{
				string input = (only == null ? doc.Content.Text : null) ?? "";
				if (only == null && !MultiSpaceRun.IsMatch(input) && !SpaceBeforePunct.IsMatch(input) && !SpaceAfterOpenParen.IsMatch(input) && !MissingSpaceAfterPunct.IsMatch(input))
				{
					return 0;
				}
			}
			catch
			{
			}
			int num = 0;
			Paragraphs comObj = only ?? doc.Paragraphs;
			int count = comObj.Count;
			for (int i = 1; i <= count; i++)
			{
				OperationProgress.Step();
				Paragraph comObj2 = null;
				try
				{
					comObj2 = comObj[i];
					Range comObj3 = comObj2.Range;
					string text = comObj3.Text ?? "";
					// Đoạn có tab vẫn dọn: ba mẫu dưới không bao giờ khớp khoảng trắng nằm sát tab, còn dãy 4 dấu cách trở lên được giữ.
					if (text.Length < 3 || (!MultiSpaceRun.IsMatch(text) && !SpaceBeforePunct.IsMatch(text) && !SpaceAfterOpenParen.IsMatch(text) && !MissingSpaceAfterPunct.IsMatch(text)) || comObj3.Fields.Count > 0)
					{
						continue;
					}
					bool flag = comObj3.Tables.Count > 0;
					bool[] array = new bool[text.Length];
					foreach (Match item in MultiSpaceRun.Matches(text))
					{
						if (!IsManualFillGap(text, item.Index, item.Index + item.Length) && (item.Length < 4 || flag))
						{
							for (int j = item.Index + 1; j < item.Index + item.Length; j++)
							{
								array[j] = true;
							}
						}
					}
					foreach (Match item2 in SpaceBeforePunct.Matches(text))
					{
						if (IsManualFillGap(text, item2.Index, item2.Index + item2.Length) || (item2.Length >= 4 && !flag))
						{
							continue;
						}
						int num2 = item2.Index + item2.Length;
						if (text[num2] != '.' || num2 + 1 >= text.Length || !char.IsDigit(text[num2 + 1]))
						{
							for (int k = item2.Index; k < num2; k++)
							{
								array[k] = true;
							}
						}
					}
					foreach (Match item3 in SpaceAfterOpenParen.Matches(text))
					{
						if (item3.Length < 4 || flag)
						{
							for (int l = item3.Index; l < item3.Index + item3.Length; l++)
							{
								array[l] = true;
							}
						}
					}
					int start = comObj3.Start;
					int num3 = text.Length - 1;
					while (num3 >= 0)
					{
						if (!array[num3])
						{
							num3--;
							continue;
						}
						int num4 = num3;
						while (num4 - 1 >= 0 && array[num4 - 1])
						{
							num4--;
						}
						object Start = start + num4;
						object End = start + num3 + 1;
						Range comObj4 = doc.Range(ref Start, ref End);
						string text2 = comObj4.Text ?? "";
						if (text2.Length == num3 - num4 + 1 && text2.Trim(' ', '\u00a0').Length == 0)
						{
							Range range = comObj4;
							object Unit = Missing.Value;
							object Count = Missing.Value;
							range.Delete(ref Unit, ref Count);
							num++;
						}
						ComReleaser.Release(ref comObj4);
						num3 = num4 - 1;
					}
					// Thêm dấu cách còn thiếu sau dấu câu, từ cuối đoạn lên để vị trí phía trước không đổi.
					text = comObj3.Text ?? "";
					start = comObj3.Start;
					MatchCollection missing = MissingSpaceAfterPunct.Matches(text);
					for (int m = missing.Count - 1; m >= 0; m--)
					{
						Match match = missing[m];
						if (IsInUrlOrEmail(text, match.Index))
						{
							continue;
						}
						object Start2 = start + match.Index;
						object End2 = start + match.Index + 1;
						Range comObj5 = doc.Range(ref Start2, ref End2);
						if (comObj5.Text == match.Value)
						{
							comObj5.InsertAfter(" ");
							num++;
						}
						ComReleaser.Release(ref comObj5);
					}
					ComReleaser.Release(ref comObj3);
				}
				catch
				{
				}
				finally
				{
					ComReleaser.Release(ref comObj2);
				}
			}
			if (only == null)
			{
				ComReleaser.Release(ref comObj);
			}
			return num;
		}

		private static bool IsBlankOrBreakText(string t)
		{
			if (t == null)
			{
				return true;
			}
			foreach (char c in t)
			{
				if (c != '\r' && c != '\n' && c != '\a' && c != '\f' && c != '\v' && c != '\t' && c != ' ' && c != '\u00a0')
				{
					return false;
				}
			}
			return true;
		}

		private static int RemoveTrailingBlankPages(Document doc)
		{
			int num = 0;
			int count = doc.Sections.Count;
			for (int i = 0; i < 500; i++)
			{
				int count2 = doc.Paragraphs.Count;
				if (count2 < 2)
				{
					break;
				}
				Range range = doc.Paragraphs[count2].Range;
				Range range2 = doc.Paragraphs[count2 - 1].Range;
				if (range.Tables.Count > 0 || !IsBlankOrBreakText(range.Text) || range2.Tables.Count > 0 || !IsBlankOrBreakText(range2.Text) || range2.InlineShapes.Count > 0 || range2.Fields.Count > 0)
				{
					break;
				}
				try
				{
					if (range2.ShapeRange.Count > 0)
					{
						break;
					}
				}
				catch
				{
				}
				if (range2.Sections[1].Index != count)
				{
					break;
				}
				object Start = range2.Start;
				object End = range.Start;
				Range range3 = doc.Range(ref Start, ref End);
				object Unit = Missing.Value;
				object Count = Missing.Value;
				range3.Delete(ref Unit, ref Count);
				num++;
			}
			try
			{
				int count3 = doc.Paragraphs.Count;
				Range range4 = doc.Paragraphs[count3].Range;
				string text = range4.Text ?? "";
				if (range4.Tables.Count == 0 && IsBlankOrBreakText(text) && text.IndexOf('\f') >= 0 && range4.Sections[1].Index == doc.Sections.Count && doc.Sections.Count == count)
				{
					for (int num2 = text.Length - 1; num2 >= 0; num2--)
					{
						if (text[num2] == '\f')
						{
							object Start2 = range4.Start + num2;
							object End2 = range4.Start + num2 + 1;
							Range range5 = doc.Range(ref Start2, ref End2);
							object Unit2 = Missing.Value;
							object Count2 = Missing.Value;
							range5.Delete(ref Unit2, ref Count2);
							num++;
						}
					}
				}
			}
			catch
			{
			}
			return num;
		}

		private static void StripLeadingTabs(Paragraph p, ref string text)
		{
			if (string.IsNullOrEmpty(text) || (text[0] != '\t' && text[0] != ' ' && text[0] != '\u00a0'))
			{
				return;
			}
			try
			{
				int i;
				for (i = 0; i < text.Length && (text[i] == '\t' || text[i] == ' ' || text[i] == '\u00a0') && text[i] != '\r' && text[i] != '\n'; i++)
				{
				}
				if (i > 0 && i < text.Length)
				{
					Range comObj = p.Range.Duplicate;
					comObj.End = comObj.Start + i;
					Range range = comObj;
					object Unit = Missing.Value;
					object Count = Missing.Value;
					range.Delete(ref Unit, ref Count);
					ComReleaser.Release(ref comObj);
					text = text.Substring(i);
				}
			}
			catch
			{
			}
		}

		private static void StripLeadingTabs(Paragraph p)
		{
			try
			{
				string text = p.Range.Text;
				StripLeadingTabs(p, ref text);
			}
			catch
			{
			}
		}

		private static int ConvertBodyAutoNumbering(Document doc, int bodyStart)
		{
			try
			{
				if (doc.Lists.Count == 0)
				{
					return 0;
				}
			}
			catch
			{
			}
			int num = 0;
			ListParagraphs comObj = null;
			try
			{
				comObj = doc.ListParagraphs;
				List<Paragraph> list = new List<Paragraph>();
				foreach (Paragraph item in comObj)
				{
					list.Add(item);
				}
				list.Sort((Paragraph a, Paragraph b) => b.Range.Start.CompareTo(a.Range.Start));
				foreach (Paragraph item2 in list)
				{
					try
					{
						if (item2.Range.Start < bodyStart || item2.Range.Tables.Count > 0)
						{
							continue;
						}
						int num2 = 1;
						WdListType listType = WdListType.wdListNoNumbering;
						float num3 = 0f;
						try
						{
							listType = item2.Range.ListFormat.ListType;
							num2 = item2.Range.ListFormat.ListLevelNumber;
						}
						catch
						{
						}
						try
						{
							num3 = item2.Format.LeftIndent;
						}
						catch
						{
						}
						int listLevel = ((num2 >= 2 || (num2 == 1 && num3 >= 54f)) ? 2 : num2);
						string text = ResolveAutoNumberPrefix((item2.Range.ListFormat.ListString ?? "").Trim(), listType, listLevel);
						if (text == null)
						{
							continue;
						}
						string text2 = (item2.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
						if (text2.Length == 0)
						{
							continue;
						}
						bool num4 = text2.StartsWith("- ") || text2.StartsWith("+ ") || Regex.IsMatch(text2, "^\\d{1,2}[.)]\\s+");
						ListFormat listFormat = item2.Range.ListFormat;
						object NumberType = WdNumberType.wdNumberParagraph;
						listFormat.RemoveNumbers(ref NumberType);
						if (!num4)
						{
							int start = item2.Range.Start;
							item2.Range.InsertBefore(text);
							if (text == "- " || text == "+ ")
							{
								Range comObj2 = item2.Range.Duplicate;
								try
								{
									comObj2.SetRange(start, start + text.Length);
									comObj2.Font.Bold = 0;
									comObj2.Font.Italic = 0;
									comObj2.Font.Underline = WdUnderline.wdUnderlineNone;
								}
								finally
								{
									ComReleaser.Release(ref comObj2);
								}
							}
						}
						item2.Format.LeftIndent = 0f;
						num++;
					}
					catch
					{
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
			return num;
		}

		private static string ResolveAutoNumberPrefix(string listString, WdListType listType, int listLevel)
		{
			string text = (listString ?? "").Trim();
			Match match = Regex.Match(text, "^(\\d{1,2})([.)]?)$");
			if (match.Success)
			{
				return match.Groups[1].Value + ". ";
			}
			if (text != null)
			{
				int length = text.Length;
				if (length == 1)
				{
					switch (text[0])
					{
					case '-':
					case '–':
					case '−':
					case '\uf02d':
						return "- ";
					case '+':
					case '\uf02b':
						return "+ ";
					case '*':
					case '·':
					case '•':
					case '‣':
					case '⁃':
					case '∙':
					case '■':
					case '□':
					case '▪':
					case '▫':
					case '○':
					case '●':
					case '◦':
					case '◾':
					case '✓':
					case '✔':
					case '➢':
					case '\uf06e':
					case '\uf071':
					case '\uf075':
					case '\uf076':
					case '\uf0a7':
					case '\uf0a8':
					case '\uf0b0':
					case '\uf0b2':
					case '\uf0b7':
					case '\uf0d8':
					case '\uf0fc':
					case '\uf0fe':
						if (listLevel < 2)
						{
							return "- ";
						}
						return "+ ";
					case 'O':
					case 'o':
						if (listType == WdListType.wdListBullet || listLevel >= 2)
						{
							if (listLevel < 2)
							{
								return "- ";
							}
							return "+ ";
						}
						return null;
					}
				}
			}
			if (listType == WdListType.wdListBullet && (text.Length == 0 || !Regex.IsMatch(text, "^[\\p{L}\\d]")))
			{
				if (listLevel < 2)
				{
					return "- ";
				}
				return "+ ";
			}
			return null;
		}

		private int FormatAllParagraphs(Document doc, ProfileModel profile, Action<int, int> onProgress = null, bool applyFontAndSize = true, bool applyParagraphSpacing = true, bool applyTitleAndSubject = true)
		{
			int num = 0;
			int num2 = 0;
			List<KeyValuePair<int, int>> list = new List<KeyValuePair<int, int>>();
			try
			{
				Table table = HeaderRebuilder.FindExistingHeaderTable(doc);
				int num3 = table?.Range.Start ?? (-1);
				int num4 = table?.Range.End ?? 0;
				int count = doc.Tables.Count;
				for (int i = 1; i <= count; i++)
				{
					try
					{
						Table table2 = doc.Tables[i];
						int start = table2.Range.Start;
						int end = table2.Range.End;
						list.Add(new KeyValuePair<int, int>(start, end));
						if (table != null && start == num3 && start < 300)
						{
							num2 = num4;
						}
					}
					catch
					{
					}
				}
				num = ((num2 <= 0) ? SemanticComponentFormatter.RawHeaderEnd(doc) : 0);
				ConvertBodyAutoNumbering(doc, Math.Max(num, num2));
			}
			catch
			{
			}
			Paragraphs comObj = doc.Paragraphs;
			int count2 = comObj.Count;
			int num5 = 0;
			bool flag = profile.RulePack == RulePackType.HD05_VPTW;
			_ = profile.RulePack;
			bool flag2 = RulePackTraits.IsYouthUnion(profile.RulePack);
			bool flag3 = false;
			int num6 = 0;
			bool flag4 = false;
			bool flag5 = false;
			string documentType = ((_lastDetectedDocType != null) ? _lastDetectedDocType : DetectPrimaryDocumentType(doc));
			bool flag6 = false;
			SemanticRole? semanticRole = null;
			int num7 = 0;
			foreach (Paragraph item in comObj)
			{
				Paragraph comObj2 = item;
				Range comObj3 = null;
				num7++;
				OperationProgress.Step();
				if (onProgress != null && (num7 % 5 == 0 || num7 == count2))
				{
					try
					{
						onProgress(num7, count2);
					}
					catch
					{
					}
				}
				try
				{
					comObj3 = comObj2.Range;
					int start2 = comObj3.Start;
					if (num2 > 0 && start2 < num2)
					{
						continue;
					}
					bool flag7 = false;
					for (int j = 0; j < list.Count; j++)
					{
						if (start2 >= list[j].Key && start2 < list[j].Value)
						{
							flag7 = true;
							break;
						}
					}
					if (!flag7)
					{
						if (_lastTitleZoneStart < 0 || _lastTitleZoneEnd <= _lastTitleZoneStart)
						{
							goto IL_022a;
						}
						int end2 = comObj3.End;
						if (start2 < _lastTitleZoneStart || end2 > _lastTitleZoneEnd + 2)
						{
							goto IL_022a;
						}
						num5++;
					}
					goto end_IL_0179;
					IL_022a:
					string text = comObj3.Text;
					if (string.IsNullOrEmpty(text) || text.Trim().Length == 0 || (num > 0 && start2 < num))
					{
						continue;
					}
					StripLeadingTabs(comObj2, ref text);
					string text2 = text.Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim();
					string text3 = ConvertToUnsigned(text2).ToUpperInvariant();
					if (!flag6 && num7 >= Math.Max(1, count2 - 20) && (SignatureRebuilder.HasStrongSignatureAnchor(text2) || RegexPatterns.IsStandaloneSignPosition(text2)))
					{
						flag6 = true;
					}
					if (flag6)
					{
						num5++;
						continue;
					}
					try
					{
						string input = text ?? "";
						Match match = MissingSpaceAfterMarker.Match(input);
						if (match.Success && comObj2.Range.Fields.Count == 0)
						{
							Range comObj4 = comObj2.Range.Duplicate;
							comObj4.SetRange(comObj2.Range.Start + match.Length, comObj2.Range.Start + match.Length);
							comObj4.InsertAfter(" ");
							ComReleaser.Release(ref comObj4);
							text = comObj2.Range.Text;
							text2 = text.Replace("\r", "").Replace("\n", "").Replace("\a", "")
								.Trim();
							text3 = ConvertToUnsigned(text2).ToUpperInvariant();
						}
					}
					catch
					{
					}
					SemanticRole semanticRole2 = _ruleEngine.ClassifyParagraph(text, num7, count2, isInTable: false);
					if ((semanticRole2 == SemanticRole.SignTitle && !RegexPatterns.IsStandaloneSignPosition(text2)) || (semanticRole2 == SemanticRole.SignRankName && !RegexPatterns.IsStandaloneMilitaryRankName(text2)) || (semanticRole2 == SemanticRole.SignAuthority && !RegexPatterns.IsStandaloneSignAuthority(text2)))
					{
						semanticRole2 = SemanticRole.BodyText;
					}
					if (semanticRole2 == SemanticRole.DocumentType && !IsLikelyDocumentTitle(text2, num7, flag5))
					{
						semanticRole2 = SemanticRole.BodyText;
					}
					if ((semanticRole2 == SemanticRole.NationalHeader || semanticRole2 == SemanticRole.Motto || semanticRole2 == SemanticRole.PartyHeader) && !HnaVB.Core.Rules.RuleEngine.IsStandaloneHeaderLine(text2))
					{
						semanticRole2 = SemanticRole.BodyText;
					}
					if (HeaderRebuilder.IsSeparatorLine(text2))
					{
						flag3 = false;
						comObj2.Range.ParagraphFormat.KeepWithNext = 0;
						comObj2.Range.ParagraphFormat.WidowControl = 0;
						comObj2.Range.ParagraphFormat.KeepTogether = 0;
						comObj2.Range.ParagraphFormat.PageBreakBefore = 0;
						comObj2.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						comObj2.Range.ParagraphFormat.FirstLineIndent = 0f;
						comObj2.Range.ParagraphFormat.LeftIndent = 0f;
						comObj2.Range.ParagraphFormat.RightIndent = 0f;
						comObj2.Range.ParagraphFormat.SpaceBefore = 2f;
						comObj2.Range.ParagraphFormat.SpaceAfter = 6f;
						comObj2.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						comObj2.Range.Font.Name = "Times New Roman";
						comObj2.Range.Font.Size = ((flag || flag2) ? 14f : 10f);
						comObj2.Range.Font.Bold = ((!flag2) ? (-1) : 0);
						comObj2.Range.Font.Italic = 0;
						comObj2.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						try
						{
							comObj2.Range.ParagraphFormat.Borders.Enable = 0;
						}
						catch
						{
						}
						num5++;
						continue;
					}
					if (flag3)
					{
						bool flag8 = false;
						if (text3.StartsWith("CAN CU") || RegexPatterns.LegalGround.IsMatch(text2))
						{
							flag8 = true;
						}
						else if (text3.StartsWith("KINH GUI") || text2.StartsWith("Kính gửi", StringComparison.OrdinalIgnoreCase) || RegexPatterns.DirectRecipient.IsMatch(text2))
						{
							flag8 = true;
						}
						else if ((text3.StartsWith("THUC HIEN") || text3.StartsWith("NHAM ") || text3.StartsWith("DE ") || text3.StartsWith("THEO ")) && (num6 > 0 || IsBodyStarter(text2)))
						{
							flag8 = true;
						}
						else if (IsRomanNumeralHeading(text2) || IsClauseHeading(text2) || IsLetterHeading(text2))
						{
							flag8 = true;
						}
						else if (text3.EndsWith("NHU SAU:") || text3.EndsWith("NHU SAU :") || (text2.EndsWith(":") && (num6 > 0 || text2.Length > 80 || IsBodyStarter(text2))))
						{
							flag8 = true;
						}
						else if (IsAbstractBodyBoundary(comObj2, text2))
						{
							flag8 = true;
						}
						else if (num6 >= 4)
						{
							flag8 = true;
						}
						if (flag8)
						{
							flag3 = false;
						}
						else
						{
							semanticRole2 = SemanticRole.SubjectExcerpt;
							num6++;
						}
					}
					if (!flag3 && IsLikelyDocumentTitle(text2, num7, flag5))
					{
						flag3 = true;
						num6 = 0;
						semanticRole2 = SemanticRole.DocumentType;
						string text4 = ConvertToUnsigned(text2).ToUpperInvariant();
						if (text4.Contains("QUYET DINH") || text4.Contains("NGHI QUYET") || text4.Contains("QUY CHE") || text4.Contains("QUY DINH"))
						{
							documentType = text2;
						}
					}
					else if (!flag3 && !flag5 && num5 == 0 && text2.Length >= 3 && text2.Length <= 120 && !text2.EndsWith(".") && !text2.EndsWith(";") && !text2.EndsWith(":") && !text3.StartsWith("KINH GUI") && !text3.StartsWith("CAN CU") && !IsRomanNumeralHeading(text2) && !IsClauseHeading(text2) && !IsLetterHeading(text2) && SignatureRebuilder.IsAllUpperText(text2))
					{
						semanticRole2 = SemanticRole.DocumentType;
					}
					if (!flag3)
					{
						if (IsRomanNumeralHeading(text2))
						{
							semanticRole2 = SemanticRole.SectionHeader;
							flag5 = true;
						}
						else if (IsLetterHeading(text2))
						{
							semanticRole2 = (char.IsLower(text2[0]) ? SemanticRole.PointText : SemanticRole.SectionHeader);
							flag5 = true;
						}
						else if (IsClauseHeading(text2))
						{
							semanticRole2 = SemanticRole.ClauseText;
							flag5 = true;
						}
						else if (RegexPatterns.ArticleTitle.IsMatch(text2))
						{
							semanticRole2 = SemanticRole.ArticleTitle;
							flag5 = true;
						}
						else if (RegexPatterns.PartHeader.IsMatch(text2))
						{
							semanticRole2 = SemanticRole.PartHeader;
							flag5 = true;
						}
						else if (RegexPatterns.ChapterHeader.IsMatch(text2))
						{
							semanticRole2 = SemanticRole.ChapterHeader;
							flag5 = true;
						}
						else if (RegexPatterns.SectionHeader.IsMatch(text2))
						{
							semanticRole2 = SemanticRole.SectionHeader;
							flag5 = true;
						}
						else if (RegexPatterns.PointLetter.IsMatch(text2))
						{
							semanticRole2 = SemanticRole.PointText;
							flag5 = true;
						}
						else if (text3 == "QUYET DINH:" || text3.StartsWith("QUYET DINH:") || text3 == "QUYET NGHI:" || text3.StartsWith("QUYET NGHI:") || text3 == "YEU CAU:" || text3.StartsWith("YEU CAU:") || text2.EndsWith("như sau:") || text2.EndsWith("như sau :"))
						{
							flag5 = true;
						}
					}
					if (RegexPatterns.RecipientHeader.IsMatch(text2))
					{
						flag4 = true;
						semanticRole2 = SemanticRole.RecipientHeader;
					}
					else if (flag4)
					{
						if (text2.StartsWith("-") || text2.StartsWith("+"))
						{
							semanticRole2 = SemanticRole.RecipientItem;
						}
						else
						{
							flag4 = false;
						}
					}
					else if (semanticRole2 == SemanticRole.RecipientItem || (!flag4 && !flag3 && semanticRole2 == SemanticRole.BodyText && (text2.StartsWith("- ") || text2.StartsWith("+ "))))
					{
						semanticRole2 = SemanticRole.PointText;
					}
					if (!flag5 && !flag4 && (text3.StartsWith("CAN CU") || RegexPatterns.LegalGround.IsMatch(text2)))
					{
						semanticRole2 = SemanticRole.LegalGround;
						if (flag)
						{
							if (!text2.StartsWith("-"))
							{
								comObj2.Range.InsertBefore("- ");
								text2 = "- " + text2;
							}
						}
						else if (text2.StartsWith("- ") || text2.StartsWith("-"))
						{
							Range comObj5 = comObj2.Range.Duplicate;
							comObj5.End = comObj5.Start + ((!text2.StartsWith("- ")) ? 1 : 2);
							Range range = comObj5;
							object Unit = Missing.Value;
							object Count = Missing.Value;
							range.Delete(ref Unit, ref Count);
							ComReleaser.Release(ref comObj5);
						}
						try
						{
							string input2 = comObj2.Range.Text ?? "";
							Match match2 = Regex.Match(input2, "^(?:-\\s*)?Căn\\s+cứ\\s+(?:vào\\s+)?([a-zà-ỹ])", RegexOptions.IgnoreCase);
							if (match2.Success && !LegalGroundDocTypeAfterCanCu.IsMatch(input2))
							{
								match2 = Match.Empty;
							}
							if (match2.Success)
							{
								Group obj6 = match2.Groups[1];
								string value = obj6.Value;
								string text5 = value.ToUpper(CultureInfo.CurrentCulture);
								if (value != text5)
								{
									int index = obj6.Index;
									Range comObj6 = comObj2.Range.Duplicate;
									comObj6.Start = comObj2.Range.Start + index;
									comObj6.End = comObj6.Start + 1;
									comObj6.Text = text5;
									ComReleaser.Release(ref comObj6);
								}
							}
						}
						catch
						{
						}
					}
					else if (flag5 && semanticRole2 == SemanticRole.LegalGround)
					{
						semanticRole2 = SemanticRole.BodyText;
					}
					if (semanticRole.HasValue && !flag4 && IsHeadingTitleLine(text2) && (semanticRole2 == SemanticRole.BodyText || semanticRole2 == SemanticRole.SubjectExcerpt || semanticRole2 == SemanticRole.DocumentType))
					{
						semanticRole2 = semanticRole.Value;
						flag3 = false;
					}
					if (semanticRole2 == SemanticRole.ChapterHeader && !flag && !flag2 && IsBareHeadingLabel(text2))
					{
						try
						{
							if ((comObj2.Range.Text ?? "").StartsWith("CHƯƠNG", StringComparison.Ordinal) && comObj2.Range.Fields.Count == 0)
							{
								Range comObj7 = comObj2.Range.Duplicate;
								comObj7.SetRange(comObj2.Range.Start, comObj2.Range.Start + 6);
								comObj7.Text = "Chương";
								ComReleaser.Release(ref comObj7);
								comObj2.Range.Font.AllCaps = 0;
							}
						}
						catch
						{
						}
					}
					if (!applyTitleAndSubject && (semanticRole2 == SemanticRole.DocumentType || semanticRole2 == SemanticRole.SubjectExcerpt))
					{
						num5++;
						continue;
					}
					semanticRole = (((semanticRole2 == SemanticRole.ChapterHeader || semanticRole2 == SemanticRole.PartHeader) && IsBareHeadingLabel(text2)) ? new SemanticRole?(semanticRole2) : ((SemanticRole?)null));
					bool flag9 = false;
					int num8 = 0;
					int num9 = 0;
					if (semanticRole2 == SemanticRole.SubjectExcerpt)
					{
						try
						{
							flag9 = comObj2.Format.Alignment == WdParagraphAlignment.wdAlignParagraphCenter;
							_ = comObj2.Range.Font.Size;
							num8 = comObj2.Range.Font.Bold;
							num9 = comObj2.Range.Font.Italic;
						}
						catch
						{
						}
					}
					ComponentStyle componentStyle = DocumentStyleResolver.Resolve(profile, semanticRole2, documentType);
					bool flag10 = semanticRole2 == SemanticRole.SubjectExcerpt && flag9 && (num9 == -1 || num9 == 9999999 || num8 == 9999999);
					ParagraphFormatter.FormatParagraph(comObj2, componentStyle, profile.Typography, applyFontAndSize && applyParagraphSpacing, applyFontAndSize && !flag10, applyParagraphSpacing);
					if (flag10 && applyFontAndSize)
					{
						comObj2.Range.Font.Name = "Times New Roman";
						comObj2.Range.Font.Size = componentStyle?.SizePt ?? 14f;
					}
					if (num5 == 0 && num2 > 0 && comObj2.Format.SpaceBefore < 12f)
					{
						comObj2.Format.SpaceBefore = 12f;
					}
					if (semanticRole2 == SemanticRole.DocumentType || semanticRole2 == SemanticRole.SubjectExcerpt)
					{
						comObj2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						comObj2.Format.FirstLineIndent = 0f;
						comObj2.Format.LeftIndent = 0f;
						comObj2.Format.RightIndent = 0f;
					}
					if (semanticRole2 == SemanticRole.SubjectExcerpt && ((text2.StartsWith("(") && (text3.Contains("BAN HANH") || text3.Contains("KEM THEO"))) || SignatureRebuilder.IsAttachedDecisionIndicatorLine(text2)))
					{
						comObj2.Range.Font.Bold = 0;
						comObj2.Range.Font.Italic = -1;
					}
					else if (semanticRole2 == SemanticRole.SubjectExcerpt)
					{
						if (applyFontAndSize)
						{
							comObj2.Range.Font.Size = componentStyle?.SizePt ?? 14f;
						}
						if (flag9 && (num9 == -1 || num9 == 9999999))
						{
							switch (num8)
							{
							case -1:
							case 0:
								comObj2.Range.Font.Bold = num8;
								break;
							default:
								comObj2.Range.Font.Bold = ((componentStyle != null && componentStyle.Bold) ? (-1) : 0);
								break;
							case 9999999:
								break;
							}
							if (num9 == -1)
							{
								comObj2.Range.Font.Italic = -1;
							}
						}
						else if (flag9 && num8 == 9999999)
						{
							if (componentStyle != null && componentStyle.Italic)
							{
								comObj2.Range.Font.Italic = -1;
							}
						}
						else
						{
							comObj2.Range.Font.Bold = ((componentStyle == null || componentStyle.Bold) ? (-1) : 0);
							comObj2.Range.Font.Italic = ((componentStyle != null && componentStyle.Italic) ? (-1) : 0);
						}
					}
					if ((semanticRole2 == SemanticRole.BodyText || semanticRole2 == SemanticRole.ClauseText || semanticRole2 == SemanticRole.PointText) && comObj2.Range.Font.Italic != 0)
					{
						comObj2.Range.Font.Italic = 0;
					}
					if (semanticRole2 == SemanticRole.BodyText && comObj2.Range.Font.Bold == -1 && (text2.Length > 80 || IsBodyStarter(text2)))
					{
						comObj2.Range.Font.Bold = 0;
					}
					if ((semanticRole2 == SemanticRole.SectionHeader || semanticRole2 == SemanticRole.PartHeader) && (IsRomanNumeralHeading(text2) || IsLetterHeading(text2)))
					{
						comObj2.Range.Font.Bold = -1;
						comObj2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
						if (IsRomanNumeralHeading(text2))
						{
							float firstLineIndent = ((profile?.Typography != null && profile.Typography.FirstLineIndentMm > 0f) ? profile.Typography.FirstLineIndentPt : UnitConverter.MmToPt(10f));
							comObj2.Format.FirstLineIndent = firstLineIndent;
						}
						else
						{
							comObj2.Format.FirstLineIndent = 0f;
						}
						comObj2.Format.LeftIndent = 0f;
						comObj2.Format.KeepWithNext = 0;
						comObj2.Format.KeepTogether = 0;
					}
					if ((semanticRole2 == SemanticRole.SectionHeader || semanticRole2 == SemanticRole.PartHeader) && IsRomanNumeralHeading(text2) && text2.Length <= 200 && IsTitledClause(Regex.Replace(text2, "^\\s*[IVXivx]{1,4}\\s*[.\\-]\\s*", "")))
					{
						try
						{
							string text6 = comObj2.Range.Text ?? "";
							int num10 = text6.Length;
							while (num10 > 0 && (text6[num10 - 1] == '\r' || text6[num10 - 1] == '\a' || text6[num10 - 1] == '\n'))
							{
								num10--;
							}
							if (num10 > 0 && comObj2.Range.Fields.Count == 0)
							{
								string text7 = text6.Substring(0, num10);
								string text8 = text7.ToUpper(new CultureInfo("vi-VN"));
								if (text8 != text7)
								{
									Range comObj8 = comObj2.Range.Duplicate;
									comObj8.SetRange(comObj2.Range.Start, comObj2.Range.Start + num10);
									comObj8.Text = text8;
									ComReleaser.Release(ref comObj8);
									comObj2.Range.Font.Bold = -1;
								}
							}
							comObj2.Range.Font.AllCaps = 0;
						}
						catch
						{
						}
					}
					if (semanticRole2 == SemanticRole.PointText && IsLetterHeading(text2) && IsTitledClause(text2.TrimEnd(':')))
					{
						comObj2.Range.Font.Bold = -1;
						comObj2.Format.KeepWithNext = 0;
						comObj2.Format.KeepTogether = 0;
					}
					if (semanticRole2 == SemanticRole.PointText && RegexPatterns.PointLetter.IsMatch(text2) && text2.Length <= 160 && !IsLeadInSentence(text2) && IsTitledClause(Regex.Replace(text2, "^\\s*[a-zđA-ZĐ]\\)\\s*", "").TrimEnd(':')))
					{
						try
						{
							Match match3 = Regex.Match(comObj2.Range.Text ?? "", "^\\s*[a-zđ]\\)\\s+(\\p{Ll})");
							if (match3.Success && comObj2.Range.Fields.Count == 0)
							{
								Range comObj9 = comObj2.Range.Duplicate;
								int num11 = comObj2.Range.Start + match3.Groups[1].Index;
								comObj9.SetRange(num11, num11 + 1);
								comObj9.Text = match3.Groups[1].Value.ToUpper(CultureInfo.CurrentCulture);
								ComReleaser.Release(ref comObj9);
							}
						}
						catch
						{
						}
						comObj2.Range.Font.Bold = -1;
						comObj2.Format.KeepWithNext = 0;
						comObj2.Format.KeepTogether = 0;
					}
					if (semanticRole2 == SemanticRole.ClauseText)
					{
						string text9 = comObj2.Range.Text ?? "";
						if (text9.Length > 2 && char.IsDigit(text9[0]))
						{
							int num12 = text9.IndexOf('.');
							if (num12 > 0 && num12 <= 3)
							{
								int num13 = num12 + 1;
								int k;
								for (k = 0; num13 + k < text9.Length && (text9[num13 + k] == ' ' || text9[num13 + k] == '\t' || text9[num13 + k] == '\u00a0'); k++)
								{
								}
								if (k > 1 || (k == 1 && (text9[num13] == '\t' || text9[num13] == '\u00a0')))
								{
									try
									{
										Range comObj10 = comObj2.Range.Duplicate;
										comObj10.End = comObj10.Start + num13 + k;
										comObj10.Text = text9.Substring(0, num13) + " ";
										ComReleaser.Release(ref comObj10);
										text2 = text9.Substring(0, num13) + " " + text9.Substring(num13 + k).Replace("\r", "").Replace("\a", "")
											.Trim();
									}
									catch
									{
									}
								}
							}
						}
						int num14 = text2.IndexOf(':');
						if (IsLeadInSentence(text2))
						{
							try
							{
								comObj2.Range.Font.Bold = 0;
							}
							catch
							{
							}
						}
						else if (num14 > 0 && num14 < 120)
						{
							try
							{
								Range comObj11 = comObj2.Range.Duplicate;
								comObj11.End = comObj11.Start + num14 + 1;
								comObj11.Font.Bold = -1;
								comObj11.Font.Italic = 0;
								ComReleaser.Release(ref comObj11);
							}
							catch
							{
							}
						}
						else if (IsTitledClause(text2))
						{
							comObj2.Range.Font.Bold = -1;
							comObj2.Format.KeepWithNext = 0;
							comObj2.Format.KeepTogether = 0;
						}
					}
					if (semanticRole2 == SemanticRole.ArticleTitle && !IsTitledClause(Regex.Replace(text2, "^\\s*Điều\\s+\\d+\\s*\\.?\\s*", "", RegexOptions.IgnoreCase)))
					{
						Match articleHead = Regex.Match(comObj2.Range.Text ?? "", "^\\s*Điều\\s+\\d+\\s*\\.?", RegexOptions.IgnoreCase);
						if (articleHead.Success)                    // sau «Điều N.» là nội dung, không phải tiêu đề: chỉ đậm phần «Điều N.»
						{
							Range rest = comObj2.Range.Duplicate;
							rest.Start += articleHead.Length;
							rest.Font.Bold = 0;
							ComReleaser.Release(ref rest);
						}
					}
					if (RulePackTraits.IsYouthUnion(profile.RulePack))
					{
						ApplyYouthMultiLevelStyle(comObj2, text2);
					}
					if (semanticRole2 == SemanticRole.DirectRecipient || RegexPatterns.DirectRecipient.IsMatch(text2) || text3.StartsWith("KINH GUI") || text2.StartsWith("Kính gửi", StringComparison.OrdinalIgnoreCase))
					{
						try
						{
							if (comObj2.Range.Tables.Count == 0)
							{
								comObj2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
								comObj2.Format.FirstLineIndent = 0f;
								comObj2.Format.LeftIndent = 0f;
								comObj2.Format.RightIndent = 0f;
								comObj2.Range.Font.Bold = 0;
								comObj2.Range.Font.Size = GetComponentSizeOrDefault(profile, SemanticRole.DirectRecipient, 14f);
							}
							if (RulePackTraits.IsYouthUnion(profile.RulePack))
							{
								int num15 = text2.IndexOf(':');
								int num16 = ((num15 > 0) ? (num15 + 1) : Math.Min(text2.Length, 9));
								Range comObj12 = comObj2.Range.Duplicate;
								comObj12.End = comObj12.Start + num16;
								comObj12.Font.Bold = -1;
								comObj12.Font.Italic = -1;
								ComReleaser.Release(ref comObj12);
								if (text2.Length > num16)
								{
									Range comObj13 = comObj2.Range.Duplicate;
									comObj13.Start += num16;
									comObj13.Font.Bold = -1;
									comObj13.Font.Italic = 0;
									ComReleaser.Release(ref comObj13);
								}
							}
							else if (profile.RulePack == RulePackType.HD05_VPTW)
							{
								int num17 = text2.IndexOf(':');
								int num18 = ((num17 > 0) ? (num17 + 1) : Math.Min(text2.Length, 9));
								Range comObj14 = comObj2.Range.Duplicate;
								comObj14.End = comObj14.Start + num18;
								comObj14.Font.Bold = 0;
								comObj14.Font.Italic = -1;
								ComReleaser.Release(ref comObj14);
								if (text2.Length > num18)
								{
									Range comObj15 = comObj2.Range.Duplicate;
									comObj15.Start += num18;
									comObj15.Font.Bold = 0;
									comObj15.Font.Italic = 0;
									ComReleaser.Release(ref comObj15);
								}
							}
							else
							{
								comObj2.Range.Font.Italic = 0;
							}
						}
						catch
						{
						}
					}
					if (semanticRole2 == SemanticRole.DocumentType || semanticRole2 == SemanticRole.SubjectExcerpt)
					{
						try
						{
							comObj2.Range.ParagraphFormat.Borders.Enable = 0;
							comObj2.Range.Font.Underline = WdUnderline.wdUnderlineNone;
							comObj2.Range.Underline = WdUnderline.wdUnderlineNone;
						}
						catch
						{
						}
					}
					if (componentStyle != null && componentStyle.UnderlineRule != UnderlineRuleType.None && semanticRole2 != SemanticRole.DocumentType && semanticRole2 != SemanticRole.SubjectExcerpt)
					{
						UnderlineFormatter.ApplyUnderlineRule(comObj2, componentStyle.UnderlineRule);
					}
					num5++;
					end_IL_0179:;
				}
				catch
				{
				}
				finally
				{
					ComReleaser.Release(ref comObj3);
					ComReleaser.Release(ref comObj2);
				}
			}
			ComReleaser.Release(ref comObj);
			return num5;
		}

		private static string DescribeOutcome(string component, ComponentOutcome outcome)
		{
			switch (outcome)
			{
			case ComponentOutcome.Rebuilt:
				return component + ": đã tái tạo theo quy chuẩn.";
			case ComponentOutcome.Converted:
				return component + ": đã chuyển khối thô thành bảng chuẩn.";
			case ComponentOutcome.InsertedTemplate:
				return component + ": đã chèn khối mẫu (cần điền thông tin).";
			case ComponentOutcome.AppendixEnding:
				return component + ": văn bản kèm theo, kết thúc bằng dấu ./.";
			case ComponentOutcome.KeptRawBlock:
				return component + ": giữ nguyên khối hiện có.";
			case ComponentOutcome.Missing:
				return component + ": không tìm thấy, đã giữ nguyên.";
			default:
				return component + ": đã chuẩn hóa khối hiện có.";
			}
		}

		private static string DetectPrimaryDocumentType(Document doc)
		{
			if (doc == null)
			{
				return "";
			}
			for (int i = 1; i <= Math.Min(doc.Paragraphs.Count, 50); i++)
			{
				Paragraph comObj = null;
				try
				{
					comObj = doc.Paragraphs[i];
					string text = (comObj.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
					if (RegexPatterns.LegalGround.IsMatch(text))
					{
						break;
					}
					if (IsLikelyDocumentTitle(text, i, hasEnteredBodyStructure: false))
					{
						return text;
					}
					continue;
				}
				finally
				{
					ComReleaser.Release(ref comObj);
				}
			}
			return "";
		}

		private static float GetComponentSizeOrDefault(ProfileModel profile, SemanticRole role, float fallback)
		{
			try
			{
				if (profile != null)
				{
					ComponentStyle componentStyle = profile.GetComponentStyle(role);
					if (componentStyle != null && componentStyle.SizePt > 0f)
					{
						return componentStyle.SizePt;
					}
				}
			}
			catch
			{
			}
			return fallback;
		}

		private ProfileModel PrepareProfile(RulePackType? forcedRulePack, out RulePackType rulePack)
		{
			rulePack = (forcedRulePack.HasValue ? forcedRulePack.Value : _ruleEngine.ActiveProfile.RulePack);
			_ruleEngine.SetActiveProfile(rulePack);
			return _ruleEngine.ActiveProfile;
		}

		private static List<Tuple<Range, string>> CaptureSymbolFontRuns(Document doc)
		{
			List<Tuple<Range, string>> list = new List<Tuple<Range, string>>();
			if (doc == null)
			{
				return list;
			}
			string[] symbolFontNames = SymbolFontNames;
			string[] array;
			try
			{
				string name = doc.Content.Font.Name;
				if (!string.IsNullOrEmpty(name))
				{
					bool flag = false;
					array = symbolFontNames;
					foreach (string b in array)
					{
						if (string.Equals(name, b, StringComparison.OrdinalIgnoreCase))
						{
							flag = true;
							break;
						}
					}
					if (!flag)
					{
						return list;
					}
				}
			}
			catch
			{
			}
			array = symbolFontNames;
			foreach (string text in array)
			{
				try
				{
					Range content = doc.Content;
					Find find = content.Find;
					find.ClearFormatting();
					find.Text = "";
					find.Replacement.Text = "";
					find.Format = true;
					find.MatchWildcards = false;
					find.Forward = true;
					find.Wrap = WdFindWrap.wdFindStop;
					find.Font.Name = text;
					int num = 0;
					int num2 = -1;
					while (true)
					{
						object FindText = Missing.Value;
						object MatchCase = Missing.Value;
						object MatchWholeWord = Missing.Value;
						object MatchWildcards = Missing.Value;
						object MatchSoundsLike = Missing.Value;
						object MatchAllWordForms = Missing.Value;
						object Forward = Missing.Value;
						object Wrap = Missing.Value;
						object Format = Missing.Value;
						object ReplaceWith = Missing.Value;
						object Replace = Missing.Value;
						object MatchKashida = Missing.Value;
						object MatchDiacritics = Missing.Value;
						object MatchAlefHamza = Missing.Value;
						object MatchControl = Missing.Value;
						if (find.Execute(ref FindText, ref MatchCase, ref MatchWholeWord, ref MatchWildcards, ref MatchSoundsLike, ref MatchAllWordForms, ref Forward, ref Wrap, ref Format, ref ReplaceWith, ref Replace, ref MatchKashida, ref MatchDiacritics, ref MatchAlefHamza, ref MatchControl) && num++ < 5000 && content.Start > num2 && content.End > content.Start)
						{
							num2 = content.Start;
							list.Add(Tuple.Create(content.Duplicate, text));
							object Direction = WdCollapseDirection.wdCollapseEnd;
							content.Collapse(ref Direction);
							continue;
						}
						break;
					}
				}
				catch
				{
				}
			}
			return list;
		}

		private static void RestoreSymbolFontRuns(Document doc, List<Tuple<Range, string>> runs)
		{
			if (doc == null || runs == null)
			{
				return;
			}
			foreach (Tuple<Range, string> run in runs)
			{
				try
				{
					Range item = run.Item1;
					if (item.End > item.Start)
					{
						item.Font.Name = run.Item2;
					}
				}
				catch
				{
				}
			}
		}

		private ComponentOutcome FormatHeaderComponent(Document doc, RulePackType rulePack, ProfileModel profile, bool requireAnchors, bool allowTemplateInsert)
		{
			Table table = HeaderRebuilder.FindExistingHeaderTable(doc);
			if (table != null)
			{
				if (HeaderRebuilder.NeedsRebuild(table, rulePack))
				{
					HeaderData headerData = ComponentDataExtractor.ExtractHeaderData(doc, table, rulePack);
					if (headerData != null && (headerData.HasExtractedAgency || !string.IsNullOrEmpty(headerData.DocNumber) || !string.IsNullOrEmpty(headerData.DateText) || !string.IsNullOrEmpty(headerData.IssuingAgency)))
					{
						HeaderRebuilder.RebuildHeaderCleanly(doc, headerData, rulePack, table, profile);
						return ComponentOutcome.Rebuilt;
					}
				}
				HeaderRebuilder.FormatExistingHeaderTable(table, rulePack, profile);
				return ComponentOutcome.Formatted;
			}
			try
			{
				int end = doc.Content.End;
				object Start = 0;
				object End = Math.Min(600, end);
				string[] array = (doc.Range(ref Start, ref End).Text ?? "").Split(new char[4] { '\r', '\n', '\a', '\v' }, StringSplitOptions.RemoveEmptyEntries);
				string text = "";
				for (int i = 0; i < array.Length; i++)
				{
					string text2 = array[i].Trim();
					if (text2.Length > 0)
					{
						text = text2;
						break;
					}
				}
				if (text.Length > 0 && HeaderRebuilder.IsDocumentTitle(text))
				{
					string text3 = ConvertToUnsigned(text).ToUpperInvariant();
					if (!(text3 == "DON") && !text3.StartsWith("DON ") && !text3.StartsWith("BAN CAM KET") && !text3.StartsWith("BAN TUONG TRINH") && !text3.StartsWith("GIAY UY QUYEN") && !text3.StartsWith("GIAY XIN"))
					{
						if (allowTemplateInsert)
						{
							HeaderRebuilder.AutoInsertMissingHeader(doc, rulePack, profile, _ruleEngine.Personalization);
							return ComponentOutcome.InsertedTemplate;
						}
						return ComponentOutcome.Missing;
					}
				}
			}
			catch
			{
			}
			HeaderRebuilder.SplitOneLineAgency(doc, profile?.CustomConfig);
			if (HeaderRebuilder.IsPersonalDocument(doc) || HeaderRebuilder.HasStandaloneNationalHeaderOnly(doc))
			{
				HeaderRebuilder.FormatPersonalDocumentHeader(doc, rulePack, profile);
				return ComponentOutcome.Formatted;
			}
			if (HeaderRebuilder.ConvertRawHeaderToTable(doc, rulePack, profile))
			{
				return ComponentOutcome.Converted;
			}
			HeaderData headerData2 = ComponentDataExtractor.ExtractHeaderData(doc, null, rulePack, allowPlaceholders: false);
			if (headerData2 != null && (headerData2.HasExtractedAgency || !string.IsNullOrEmpty(headerData2.DocNumber)) && IsHeaderRebuildSafe(doc, null, rulePack))
			{
				HeaderRebuilder.RebuildHeaderCleanly(doc, headerData2, rulePack, null, profile);
				return ComponentOutcome.Rebuilt;
			}
			if (allowTemplateInsert)
			{
				HeaderRebuilder.AutoInsertMissingHeader(doc, rulePack, profile, _ruleEngine.Personalization);
				return ComponentOutcome.InsertedTemplate;
			}
			return ComponentOutcome.Missing;
		}

		private ComponentOutcome FormatSignatureComponent(Document doc, RulePackType rulePack, bool cautious, bool allowTemplateInsert)
		{
			Table table = SignatureRebuilder.FindExistingSignatureTable(doc);
			bool flag = SignatureRebuilder.IsDocumentAttachedToDecision(doc);
			Table table2 = (flag ? table : null);
			if (table2 != null)
			{
				SignatureRebuilder.PlaceEndMarkBeforeSignature(doc, table2);
			}
			else if (flag)
			{
				try
				{
					Range content = doc.Content;
					object Direction = WdCollapseDirection.wdCollapseEnd;
					content.Collapse(ref Direction);
					string text = (content.Paragraphs.Last.Range.Text ?? "").Trim();
					if (!text.EndsWith("./.") && !text.EndsWith("/."))
					{
						content.InsertAfter("\r\n./.");
					}
				}
				catch
				{
				}
				return ComponentOutcome.AppendixEnding;
			}
			if (table == null)
			{
				try
				{
					int end = doc.Content.End;
					object Start = Math.Max(0, end - 1200);
					object End = end;
					if (!SignatureRebuilder.HasStrictSignatureAnchorLine(doc.Range(ref Start, ref End).Text ?? ""))
					{
						if (allowTemplateInsert)
						{
							SignatureRebuilder.AutoInsertMissingSignature(doc, rulePack, _ruleEngine.ActiveProfile, _ruleEngine.Personalization, skipExistingChecks: true);
							return ComponentOutcome.InsertedTemplate;
						}
						return ComponentOutcome.Missing;
					}
				}
				catch
				{
				}
			}
			SignatureRebuilder.CleanDuplicatePlaceholderSignatures(doc);
			if (table == null)
			{
				table = SignatureRebuilder.FindExistingSignatureTable(doc);
			}
			ComponentOutcome result;
			if (table != null)
			{
				result = ComponentOutcome.Formatted;
				if (SignatureRebuilder.NeedsRebuild(table))
				{
					SignatureData signatureData = ComponentDataExtractor.ExtractSignatureData(doc, table, rulePack);
					if (signatureData != null && (signatureData.Recipients.Count > 0 || !string.IsNullOrEmpty(signatureData.Title) || !string.IsNullOrEmpty(signatureData.SignerName)))
					{
						SignatureRebuilder.RebuildSignatureCleanly(doc, signatureData, rulePack, table, null, _ruleEngine.ActiveProfile);
						result = ComponentOutcome.Rebuilt;
					}
					else
					{
						SignatureRebuilder.FormatExistingSignatureTable(table, rulePack, _ruleEngine.ActiveProfile);
					}
				}
				else
				{
					SignatureRebuilder.FormatExistingSignatureTable(table, rulePack, _ruleEngine.ActiveProfile);
				}
			}
			else
			{
				Table table3 = SignatureRebuilder.FindMultiSignerTable(doc);
				if (table3 != null)
				{
					SignatureRebuilder.FormatMultiSignerTable(table3, _ruleEngine.ActiveProfile);
					result = ComponentOutcome.Formatted;
				}
				else if (SignatureRebuilder.ConvertRawSignatureToTable(doc, rulePack, _ruleEngine.ActiveProfile))
				{
					result = ComponentOutcome.Converted;
				}
				else if (SignatureRebuilder.IsDocEndingWithSignatureBlock(doc))
				{
					SemanticComponentFormatter.Apply(doc, _ruleEngine.ActiveProfile, null, reflowTables: false, signatureOnly: true);
					result = ComponentOutcome.KeptRawBlock;
				}
				else
				{
					SignatureData signatureData2 = (cautious ? null : ComponentDataExtractor.ExtractSignatureData(doc, null, rulePack, allowPlaceholders: false));
					if (signatureData2 != null && signatureData2.HasExtractedSignature && (!string.IsNullOrEmpty(signatureData2.SignerName) || !string.IsNullOrEmpty(signatureData2.Title) || !string.IsNullOrEmpty(signatureData2.Authority) || signatureData2.Recipients.Count > 0))
					{
						SignatureRebuilder.RebuildSignatureCleanly(doc, signatureData2, rulePack, null, null, _ruleEngine.ActiveProfile);
						result = ComponentOutcome.Rebuilt;
					}
					else if (allowTemplateInsert)
					{
						SignatureRebuilder.AutoInsertMissingSignature(doc, rulePack, _ruleEngine.ActiveProfile, _ruleEngine.Personalization);
						result = ComponentOutcome.InsertedTemplate;
					}
					else
					{
						result = ComponentOutcome.Missing;
					}
				}
			}
			SignatureRebuilder.CleanDuplicatePlaceholderSignatures(doc);
			return result;
		}

		private void EnforceSignatureSectionFontSize14(Document doc, RulePackType rulePackType, ProfileModel activeProfile)
		{
			if (doc == null)
			{
				return;
			}
			try
			{
				float size = 14f;
				if (activeProfile != null)
				{
					ComponentStyle componentStyle = activeProfile.GetComponentStyle(SemanticRole.SignerName);
					if (componentStyle != null && componentStyle.SizePt >= 13f && componentStyle.SizePt <= 15f)
					{
						size = componentStyle.SizePt;
					}
				}
				if (doc.Tables.Count > 0)
				{
					for (int i = 1; i <= doc.Tables.Count; i++)
					{
						Table table = doc.Tables[i];
						string text = table.Range.Text ?? "";
						if (!SignatureRebuilder.HasStrongSignatureAnchor(text) && !SignatureRebuilder.IsMultiSignerTable(table) && (!((double)table.Range.Start > (double)doc.Content.End * 0.3) || !text.ToUpperInvariant().Contains("NOI NHAN")))
						{
							continue;
						}
						int num = ((table.Columns.Count < 2) ? 1 : 2);
						for (int j = 1; j <= table.Rows.Count; j++)
						{
							if (table.Rows[j].Cells.Count < num)
							{
								continue;
							}
							foreach (Paragraph paragraph3 in table.Rows[j].Cells[num].Range.Paragraphs)
							{
								if ((paragraph3.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim()
									.Length > 0)
								{
									paragraph3.Range.Font.Name = "Times New Roman";
									paragraph3.Range.Font.Size = size;
									paragraph3.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
								}
							}
						}
					}
				}
				int count = doc.Paragraphs.Count;
				for (int k = Math.Max(1, count - 15); k <= count; k++)
				{
					Paragraph paragraph2 = doc.Paragraphs[k];
					if (paragraph2.Range.Tables.Count > 0)
					{
						continue;
					}
					string text2 = (paragraph2.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
					if (text2.Length != 0)
					{
						string text3 = SignatureRebuilder.ConvertToUnsigned(text2).ToUpperInvariant();
						if (RegexPatterns.IsStandaloneSignAuthority(text2) || RegexPatterns.IsStandaloneSignPosition(text2) || RegexPatterns.IsStandaloneMilitaryRankName(text2) || (text2.Length <= 85 && SignatureRebuilder.StrongSignatureLine.IsMatch(text3)) || (k >= count - 4 && text2.Split(new char[1] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Length <= 6 && !text2.StartsWith("-") && !text2.StartsWith("+") && !text3.StartsWith("LUU") && !text3.StartsWith("NOI NHAN")))
						{
							paragraph2.Range.Font.Name = "Times New Roman";
							paragraph2.Range.Font.Size = size;
						}
					}
				}
			}
			catch
			{
			}
		}

		private static bool IsSeparatorParagraph(Paragraph p, string text = null)
		{
			if (p == null)
			{
				return false;
			}
			string text2 = text;
			if (text2 == null)
			{
				try
				{
					text2 = (p.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim();
				}
				catch
				{
					return false;
				}
			}
			if (HeaderRebuilder.IsSeparatorLine(text2))
			{
				return true;
			}
			if (!string.IsNullOrEmpty(text2) && text2.Replace("-", "").Replace("_", "").Replace("=", "")
				.Replace("*", "")
				.Replace("–", "")
				.Replace("—", "")
				.Replace("―", "")
				.Replace("─", "")
				.Replace("~", "")
				.Replace(".", "")
				.Replace("\u00a0", "")
				.Replace(" ", "")
				.Length == 0)
			{
				return true;
			}
			try
			{
				if (p.Range.InlineShapes != null && p.Range.InlineShapes.Count > 0)
				{
					foreach (InlineShape inlineShape in p.Range.InlineShapes)
					{
						if (inlineShape.Type == WdInlineShapeType.wdInlineShapeHorizontalLine || inlineShape.Height <= 4f)
						{
							return true;
						}
					}
				}
			}
			catch
			{
			}
			try
			{
				if (string.IsNullOrWhiteSpace(text2) && p.Range.Font.Underline != WdUnderline.wdUnderlineNone)
				{
					return true;
				}
			}
			catch
			{
			}
			try
			{
				if (string.IsNullOrWhiteSpace(text2) && (p.Borders[WdBorderType.wdBorderBottom].LineStyle != WdLineStyle.wdLineStyleNone || p.Borders[WdBorderType.wdBorderTop].LineStyle != WdLineStyle.wdLineStyleNone))
				{
					return true;
				}
			}
			catch
			{
			}
			return false;
		}

		private static void RemoveStrayLinesInTitleZone(Document doc, int titleParagraphIndex)
		{
			if (doc == null)
			{
				return;
			}
			int start;
			int end;
			try
			{
				start = doc.Paragraphs[titleParagraphIndex].Range.Start;
				int index = Math.Min(doc.Paragraphs.Count, titleParagraphIndex + 7);
				end = doc.Paragraphs[index].Range.End;
			}
			catch
			{
				return;
			}
			try
			{
				int num = Math.Min(doc.Paragraphs.Count, titleParagraphIndex + 6);
				for (int i = titleParagraphIndex; i <= num; i++)
				{
					try
					{
						Paragraph paragraph = doc.Paragraphs[i];
						if (paragraph.Range.Tables.Count > 0)
						{
							break;
						}
						paragraph.Range.Underline = WdUnderline.wdUnderlineNone;
						paragraph.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						paragraph.Range.ParagraphFormat.Borders.Enable = 0;
						try
						{
							paragraph.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						try
						{
							paragraph.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						try
						{
							paragraph.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						continue;
					}
					catch
					{
						continue;
					}
				}
			}
			catch
			{
			}
			try
			{
				if (doc.Shapes != null && doc.Shapes.Count > 0)
				{
					for (int num2 = doc.Shapes.Count; num2 >= 1; num2--)
					{
						try
						{
							Shapes shapes = doc.Shapes;
							object Index = num2;
							dynamic val = shapes[ref Index];
							string text = "";
							try
							{
								text = (string)val.Name;
							}
							catch
							{
							}
							if (string.IsNullOrEmpty(text) || !HnaVB.WordEngine.Interop.DocMark.IsOwn(text))
							{
								int num3 = (int)val.Type;
								float num4 = 0f;
								try
								{
									num4 = (float)val.Height;
								}
								catch
								{
								}
								switch (num3)
								{
								case 1:
								case 2:
									if (num4 <= 4f)
									{
										break;
									}
									goto end_IL_015f;
								case 9:
									break;
								default:
									goto end_IL_015f;
								}
								Range range = null;
								try
								{
									range = val.Anchor;
								}
								catch
								{
								}
								if (range != null && range.Tables.Count <= 0 && range.Start >= start - 200 && range.Start <= end + 300)
								{
									val.Delete();
								}
							}
							end_IL_015f:;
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
				if (doc.InlineShapes == null || doc.InlineShapes.Count <= 0)
				{
					return;
				}
				object Start = start;
				object End = end;
				Range range2 = doc.Range(ref Start, ref End);
				for (int num5 = range2.InlineShapes.Count; num5 >= 1; num5--)
				{
					try
					{
						InlineShape inlineShape = range2.InlineShapes[num5];
						if (inlineShape.Range.Tables.Count <= 0 && (inlineShape.Type == WdInlineShapeType.wdInlineShapeHorizontalLine || inlineShape.Height <= 4f))
						{
							inlineShape.Delete();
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

		public FormattingResult ManualFormatHeader(Document doc, RulePackType? forcedRulePack = null, bool allowTemplateInsert = false)
		{
			if (doc == null)
			{
				return FormattingResult.Failed(new ArgumentNullException("doc"));
			}
			FormattingResult formattingResult = CheckLegacyEncoding(doc, forcedRulePack);
			if (formattingResult != null)
			{
				return formattingResult;
			}
			SafelyExitTableSelection(doc);
			EnsureEditablePrintView(doc);
			Stopwatch stopwatch = Stopwatch.StartNew();
			Application application = doc.Application;
			try
			{
				using (new ScreenFreezeScope(application))
				{
					using (new SafeUndoScope(application, "HNA Văn bản Chuẩn Hóa Tiêu Đề Đầu Trang"))
					{
						using (new SymbolFontScope(doc))
						{
							try
							{
								UserPersonalization userPersonalization = new JsonProfileRepository().LoadPersonalization();
								if (userPersonalization != null)
								{
									_ruleEngine.UpdatePersonalization(userPersonalization);
								}
							}
							catch
							{
							}
							RulePackType rulePack;
							ProfileModel profile = PrepareProfile(forcedRulePack, out rulePack);
							ComponentOutcome componentOutcome = FormatHeaderComponent(doc, rulePack, profile, requireAnchors: true, allowTemplateInsert);
							stopwatch.Stop();
							if (componentOutcome == ComponentOutcome.Missing)
							{
								return FormattingResult.NotApplied(rulePack, "Không tìm thấy đủ thành phần tiêu đề (Quốc hiệu/Tiêu đề Đảng, tên cơ quan, số ký hiệu) để chuẩn hóa an toàn. HNA Văn bản đã giữ nguyên văn bản.", canInsertTemplate: true);
							}
							FormattingResult formattingResult2 = FormattingResult.Succeeded(rulePack, 0, 1, stopwatch.ElapsedMilliseconds);
							formattingResult2.HeaderStatus = DescribeOutcome("Tiêu đề", componentOutcome);
							formattingResult2.Message = formattingResult2.HeaderStatus;
							return formattingResult2;
						}
					}
				}
			}
			catch (Exception ex)
			{
				return FormattingResult.Failed(ex);
			}
		}

		public FormattingResult ManualFormatTitle(Document doc, RulePackType? forcedRulePack = null)
		{
			if (doc == null)
			{
				return FormattingResult.Failed(new ArgumentNullException("doc"));
			}
			FormattingResult formattingResult = CheckLegacyEncoding(doc, forcedRulePack);
			if (formattingResult != null)
			{
				return formattingResult;
			}
			SafelyExitTableSelection(doc);
			EnsureEditablePrintView(doc);
			Stopwatch stopwatch = Stopwatch.StartNew();
			Application application = doc.Application;
			try
			{
				using (new ScreenFreezeScope(application))
				{
					using (new SafeUndoScope(application, "HNA Văn bản Chuẩn Hóa Tên Loại & Trích Yếu"))
					{
						using (new SymbolFontScope(doc))
						{
							PrepareProfile(forcedRulePack, out var rulePack);
							bool num = StandardizeTitleAndAbstract(doc, rulePack);
							stopwatch.Stop();
							if (!num)
							{
								return FormattingResult.NotApplied(rulePack, "Không tìm thấy Tên loại văn bản (QUYẾT ĐỊNH, BÁO CÁO, KẾ HOẠCH...) trong phần đầu văn bản. Nếu đây là Công văn, trích yếu \"V/v...\" được chuẩn hóa bằng nút Tiêu đề Đầu trang.", canInsertTemplate: false);
							}
							return FormattingResult.Succeeded(rulePack, 1, 0, stopwatch.ElapsedMilliseconds);
						}
					}
				}
			}
			catch (Exception ex)
			{
				return FormattingResult.Failed(ex);
			}
		}

		public FormattingResult ManualFormatBody(Document doc, RulePackType? forcedRulePack = null)
		{
			if (doc == null)
			{
				return FormattingResult.Failed(new ArgumentNullException("doc"));
			}
			FormattingResult formattingResult = CheckLegacyEncoding(doc, forcedRulePack);
			if (formattingResult != null)
			{
				return formattingResult;
			}
			SafelyExitTableSelection(doc);
			EnsureEditablePrintView(doc);
			Stopwatch stopwatch = Stopwatch.StartNew();
			Application application = doc.Application;
			try
			{
				using (new ScreenFreezeScope(application))
				{
					using (new SafeUndoScope(application, "HNA Văn bản Chuẩn Hóa Đề Mục & Thân Bài"))
					{
						using (new SymbolFontScope(doc))
						{
							RulePackType rulePackType = forcedRulePack ?? _ruleEngine.ActiveProfile.RulePack;
							try
							{
								UserPersonalization userPersonalization = new JsonProfileRepository().LoadPersonalization();
								if (userPersonalization != null)
								{
									_ruleEngine.UpdatePersonalization(userPersonalization);
								}
							}
							catch
							{
							}
							_ruleEngine.SetActiveProfile(rulePackType);
							ProfileModel activeProfile = _ruleEngine.ActiveProfile;
							try
							{
								doc.Content.ParagraphFormat.WidowControl = 0;
								doc.Content.ParagraphFormat.KeepWithNext = 0;
								doc.Content.ParagraphFormat.KeepTogether = 0;
								doc.Content.ParagraphFormat.PageBreakBefore = 0;
							}
							catch
							{
							}
							int paragraphs = FormatAllParagraphs(doc, activeProfile, delegate(int cur, int tot)
							{
								int current = ((tot > 0) ? ((int)Math.Round((double)cur / (double)tot * 100.0)) : cur);
								ReportProgress(current, 100, $"Đang chuẩn hóa đoạn {cur}/{tot}...");
							});
							try
							{
								doc.Content.ParagraphFormat.WidowControl = 0;
								doc.Content.ParagraphFormat.KeepWithNext = 0;
								doc.Content.ParagraphFormat.KeepTogether = 0;
								doc.Content.ParagraphFormat.PageBreakBefore = 0;
							}
							catch
							{
							}
							stopwatch.Stop();
							return FormattingResult.Succeeded(rulePackType, paragraphs, 0, stopwatch.ElapsedMilliseconds);
						}
					}
				}
			}
			catch (Exception ex)
			{
				return FormattingResult.Failed(ex);
			}
		}

		public FormattingResult ManualFormatSignature(Document doc, RulePackType? forcedRulePack = null, bool allowTemplateInsert = false)
		{
			if (doc == null)
			{
				return FormattingResult.Failed(new ArgumentNullException("doc"));
			}
			FormattingResult formattingResult = CheckLegacyEncoding(doc, forcedRulePack);
			if (formattingResult != null)
			{
				return formattingResult;
			}
			SafelyExitTableSelection(doc);
			EnsureEditablePrintView(doc);
			Stopwatch stopwatch = Stopwatch.StartNew();
			Application application = doc.Application;
			try
			{
				using (new ScreenFreezeScope(application))
				{
					using (new SafeUndoScope(application, "HNA Văn bản Chuẩn Hóa Chữ Ký & Nơi Nhận"))
					{
						using (new SymbolFontScope(doc))
						{
							try
							{
								UserPersonalization userPersonalization = new JsonProfileRepository().LoadPersonalization();
								if (userPersonalization != null)
								{
									_ruleEngine.UpdatePersonalization(userPersonalization);
								}
							}
							catch
							{
							}
							PrepareProfile(forcedRulePack, out var rulePack);
							ComponentOutcome componentOutcome = FormatSignatureComponent(doc, rulePack, cautious: false, allowTemplateInsert);
							try
							{
								EnforceSignatureSectionFontSize14(doc, rulePack, _ruleEngine.ActiveProfile);
							}
							catch
							{
							}
							stopwatch.Stop();
							if (componentOutcome == ComponentOutcome.Missing)
							{
								return FormattingResult.NotApplied(rulePack, "Không tìm thấy khối Nơi nhận / Chữ ký ở cuối văn bản. HNA Văn bản đã giữ nguyên văn bản.", canInsertTemplate: true);
							}
							FormattingResult formattingResult2 = FormattingResult.Succeeded(rulePack, 0, 1, stopwatch.ElapsedMilliseconds);
							formattingResult2.SignatureStatus = DescribeOutcome("Chữ ký & Nơi nhận", componentOutcome);
							formattingResult2.Message = formattingResult2.SignatureStatus;
							return formattingResult2;
						}
					}
				}
			}
			catch (Exception ex)
			{
				return FormattingResult.Failed(ex);
			}
		}

		private static Range InsertSeparatorParagraph(Document doc, Paragraph paragraph, string separator)
		{
			int num = Math.Max(paragraph.Range.Start, paragraph.Range.End - 1);
			object Start = num;
			object End = num;
			Range comObj = doc.Range(ref Start, ref End);
			comObj.Text = "\r" + separator;
			ComReleaser.Release(ref comObj);
			object Start2 = num + 1;
			object End2 = num + 1 + separator.Length;
			return doc.Range(ref Start2, ref End2);
		}

		private static bool IsAbstractBodyBoundary(Paragraph paragraph, string text)
		{
			try
			{
				if (paragraph != null && paragraph.Range.ListFormat.ListType != WdListType.wdListNoNumbering)
				{
					return true;
				}
			}
			catch
			{
			}
			string text2 = (text ?? "").Trim();
			if (text2.Length == 0)
			{
				return false;
			}
			if (char.IsLower(text2[0]))
			{
				return false;
			}
			string text3 = ConvertToUnsigned(text2).ToUpperInvariant();
			if (RegexPatterns.ArticleTitle.IsMatch(text2) || RegexPatterns.ChapterHeader.IsMatch(text2) || RegexPatterns.SectionHeader.IsMatch(text2) || Regex.IsMatch(text3, "^(DIEU\\s+\\d+|PHAN\\s+[IVXLCDM\\d]+)\\b"))
			{
				return true;
			}
			if (text3.StartsWith("CAN CU ") || text3.StartsWith("CAN CU:") || text3.StartsWith("KINH GUI") || text3.StartsWith("NOI NHAN") || text3.StartsWith("TM.") || text3.StartsWith("KT.") || text3.StartsWith("TL.") || text3.StartsWith("TUQ.") || SignatureRebuilder.IsSignatureOrRecipientBlock(text2))
			{
				return true;
			}
			bool num = paragraph != null && paragraph.Range.ParagraphFormat.Alignment == WdParagraphAlignment.wdAlignParagraphCenter;
			bool flag = paragraph != null && paragraph.Range.Font.Bold == -1;
			if (!num && !flag)
			{
				// trích yếu không kết thúc bằng dấu chấm: câu thường có dấu chấm là đoạn nội dung đầu tiên
				return IsBodyStarter(text2) || (text2.Length > 40 && text2.EndsWith("."));
			}
			return false;
		}

		private static void NormalizeSoftBreaksInTitleZone(Document doc)
		{
			if (doc == null)
			{
				return;
			}
			try
			{
				if ((doc.Content.Text ?? "").IndexOf('\v') < 0)
				{
					return;
				}
				int num = Math.Min(doc.Paragraphs.Count, 30);
				for (int i = 1; i <= num; i++)
				{
					Paragraph paragraph = doc.Paragraphs[i];
					if (paragraph.Range.Tables.Count > 0)
					{
						continue;
					}
					string text = paragraph.Range.Text ?? "";
					if (!text.Contains("\v"))
					{
						continue;
					}
					string[] array = text.Split(new char[3] { '\v', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
					if (array.Length == 0)
					{
						continue;
					}
					string text2 = array[0].Trim();
					if (!HeaderRebuilder.IsDocumentTitle(text2) && !RegexPatterns.DocumentType.IsMatch(text2))
					{
						continue;
					}
					int start = paragraph.Range.Start;
					for (int num2 = text.Length - 1; num2 >= 0; num2--)
					{
						if (text[num2] == '\v')
						{
							try
							{
								object Start = start + num2;
								object End = start + num2 + 1;
								Range comObj = doc.Range(ref Start, ref End);
								if (comObj.Text == "\v")
								{
									comObj.Text = "\r";
								}
								ComReleaser.Release(ref comObj);
							}
							catch
							{
							}
						}
					}
					num = Math.Min(doc.Paragraphs.Count, 30);
				}
			}
			catch
			{
			}
		}

		private bool StandardizeTitleAndAbstract(Document doc, RulePackType rulePack, bool preserveLayout = false)
		{
			if (doc == null)
			{
				return false;
			}
			_lastTitleZoneStart = -1;
			_lastTitleZoneEnd = -1;
			_lastDetectedDocType = "";
			NormalizeSoftBreaksInTitleZone(doc);
			int count = doc.Paragraphs.Count;
			int num = 0;
			int num2 = 0;
			try
			{
				Table table = HeaderRebuilder.FindExistingHeaderTable(doc);
				if (table != null && table.Range.Start < 300)
				{
					num2 = table.Range.End;
				}
			}
			catch
			{
			}
			RulePackConfig rulePackConfig = _ruleEngine.ActiveProfile?.CustomConfig;
			bool flag = rulePackConfig != null && (!rulePackConfig.UnderlineSubject || string.Equals(rulePackConfig.SubjectSeparatorStyle, "None", StringComparison.OrdinalIgnoreCase));
			bool flag2 = RulePackTraits.UsesTextSeparatorBelowExcerpt(rulePack);
			string text = RulePackTraits.GetExcerptSeparatorText(rulePack);
			int num3 = (RulePackTraits.ExcerptSeparatorBold(rulePack) ? (-1) : 0);
			if (rulePackConfig != null && !string.IsNullOrWhiteSpace(rulePackConfig.SubjectSeparatorStyle))
			{
				string a = rulePackConfig.SubjectSeparatorStyle.Trim();
				if (string.Equals(a, "FiveDashes", StringComparison.OrdinalIgnoreCase))
				{
					flag2 = true;
					text = "-----";
					num3 = -1;
				}
				else if (string.Equals(a, "Asterisk", StringComparison.OrdinalIgnoreCase))
				{
					flag2 = true;
					text = "*";
					num3 = -1;
				}
				else if (string.Equals(a, "ThreeAsterisks", StringComparison.OrdinalIgnoreCase))
				{
					flag2 = true;
					text = "***";
					num3 = 0;
				}
				else if (string.Equals(a, "SolidLine", StringComparison.OrdinalIgnoreCase))
				{
					flag2 = false;
				}
			}
			ComponentStyle componentStyle = _ruleEngine.ActiveProfile.GetComponentStyle(SemanticRole.DocumentType);
			ComponentStyle componentStyle2 = _ruleEngine.ActiveProfile.GetComponentStyle(SemanticRole.SubjectExcerpt);
			float sizePt = componentStyle.SizePt;
			float sizePt2 = componentStyle2.SizePt;
			for (int i = 1; i <= count; i++)
			{
				OperationProgress.Step();
				Paragraph paragraph = doc.Paragraphs[i];
				Range range = paragraph.Range;
				if ((num2 > 0 && range.Start < num2) || range.Tables.Count != 0)
				{
					continue;
				}
				if (++num > 25)
				{
					break;
				}
				string text2 = (range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim();
				if (!IsLikelyDocumentTitle(text2, num, hasEnteredBodyStructure: false))
				{
					continue;
				}
				_lastDetectedDocType = text2;
				RemoveStrayLinesInTitleZone(doc, i);
				paragraph = doc.Paragraphs[i];
				_lastTitleZoneStart = paragraph.Range.Start;
				paragraph.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				paragraph.Range.ParagraphFormat.FirstLineIndent = 0f;
				paragraph.Range.ParagraphFormat.LeftIndent = 0f;
				paragraph.Range.ParagraphFormat.RightIndent = 0f;
				paragraph.Range.ParagraphFormat.SpaceBefore = componentStyle.SpacingBeforePt.GetValueOrDefault();
				paragraph.Range.ParagraphFormat.SpaceAfter = componentStyle.SpacingAfterPt.GetValueOrDefault();
				paragraph.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				paragraph.Range.ParagraphFormat.WidowControl = 0;
				paragraph.Range.ParagraphFormat.KeepWithNext = 0;
				paragraph.Range.ParagraphFormat.KeepTogether = 0;
				paragraph.Range.ParagraphFormat.PageBreakBefore = 0;
				paragraph.Range.Font.Name = "Times New Roman";
				paragraph.Range.Font.Size = sizePt;
				paragraph.Range.Font.Bold = ((componentStyle == null) ? (-1) : (componentStyle.Bold ? (-1) : 0));
				paragraph.Range.Font.Italic = ((componentStyle != null) ? (componentStyle.Italic ? (-1) : 0) : 0);
				paragraph.Range.Underline = WdUnderline.wdUnderlineNone;
				paragraph.Range.Font.Underline = WdUnderline.wdUnderlineNone;
				try
				{
					paragraph.Range.ParagraphFormat.Borders.Enable = 0;
				}
				catch
				{
				}
				try
				{
					paragraph.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
				}
				catch
				{
				}
				int num4 = Math.Min(doc.Paragraphs.Count, i + 6);
				int num5 = 0;
				int num6 = i;
				bool flag3 = false;
				int num7 = -1;
				for (int j = i + 1; j <= num4; j++)
				{
					Paragraph paragraph2 = doc.Paragraphs[j];
					if (paragraph2.Range.Tables.Count > 0)
					{
						break;
					}
					string text3 = (paragraph2.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim();
					if (text3.Length == 0)
					{
						continue;
					}
					if (HeaderRebuilder.IsSeparatorLine(text3) || IsSeparatorParagraph(paragraph2, text3))
					{
						if (num5 == 0)
						{
							bool flag4 = false;
							if (j + 1 <= doc.Paragraphs.Count)
							{
								string text4 = (doc.Paragraphs[j + 1].Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
									.Trim();
								string text5 = ConvertToUnsigned(text4).ToUpperInvariant();
								if (text4.Length > 0 && (text5.StartsWith("CAN CU") || RegexPatterns.LegalGround.IsMatch(text4) || text5.StartsWith("KINH GUI") || RegexPatterns.DirectRecipient.IsMatch(text4) || IsRomanNumeralHeading(text4) || IsClauseHeading(text4) || IsLetterHeading(text4)))
								{
									flag4 = true;
								}
							}
							if (!flag4)
							{
								try
								{
									Range range2 = paragraph2.Range;
									object Unit = Missing.Value;
									object Count = Missing.Value;
									range2.Delete(ref Unit, ref Count);
									j--;
									num4--;
								}
								catch
								{
									goto IL_05f8;
								}
								continue;
							}
						}
						flag3 = true;
						num7 = j;
						break;
					}
					goto IL_05f8;
					IL_05f8:
					string text6 = ConvertToUnsigned(text3).ToUpperInvariant();
					if (RegexPatterns.LegalGround.IsMatch(text3) || text6.StartsWith("CAN CU") || text6.StartsWith("KINH GUI") || text3.StartsWith("Kính gửi", StringComparison.OrdinalIgnoreCase) || RegexPatterns.DirectRecipient.IsMatch(text3) || ((text6.StartsWith("THUC HIEN") || text6.StartsWith("NHAM ") || text6.StartsWith("DE ") || text6.StartsWith("THEO ")) && (num5 > 0 || IsBodyStarter(text3))) || text6.StartsWith("NOI NHAN") || text6.StartsWith("TM.") || text6.StartsWith("KT.") || IsRomanNumeralHeading(text3) || IsLetterHeading(text3) || IsClauseHeading(text3) || text6.EndsWith("NHU SAU:") || text6.EndsWith("NHU SAU :") || (text3.EndsWith(":") && (num5 > 0 || text3.Length > 80 || IsBodyStarter(text3))) || SignatureRebuilder.IsSignatureOrRecipientBlock(text3) || IsAbstractBodyBoundary(paragraph2, text3) || num5 >= 4)
					{
						break;
					}
					bool flag5 = false;
					int num8 = 0;
					int num9 = 0;
					try
					{
						flag5 = paragraph2.Range.ParagraphFormat.Alignment == WdParagraphAlignment.wdAlignParagraphCenter;
						_ = paragraph2.Range.Font.Size;
						num8 = paragraph2.Range.Font.Bold;
						num9 = paragraph2.Range.Font.Italic;
					}
					catch
					{
					}
					paragraph2.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					paragraph2.Range.ParagraphFormat.FirstLineIndent = 0f;
					paragraph2.Range.ParagraphFormat.LeftIndent = 0f;
					paragraph2.Range.ParagraphFormat.RightIndent = 0f;
					paragraph2.Range.ParagraphFormat.SpaceBefore = componentStyle2.SpacingBeforePt.GetValueOrDefault();
					paragraph2.Range.ParagraphFormat.SpaceAfter = componentStyle2.SpacingAfterPt.GetValueOrDefault();
					paragraph2.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph2.Range.ParagraphFormat.WidowControl = 0;
					paragraph2.Range.ParagraphFormat.KeepWithNext = 0;
					paragraph2.Range.ParagraphFormat.KeepTogether = 0;
					paragraph2.Range.ParagraphFormat.PageBreakBefore = 0;
					paragraph2.Range.Font.Name = "Times New Roman";
					paragraph2.Range.Font.Size = sizePt2;
					paragraph2.Range.Underline = WdUnderline.wdUnderlineNone;
					paragraph2.Range.Font.Underline = WdUnderline.wdUnderlineNone;
					try
					{
						paragraph2.Range.ParagraphFormat.Borders.Enable = 0;
						paragraph2.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
						paragraph2.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						paragraph2.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
					}
					catch
					{
					}
					if ((text3.StartsWith("(") && (text6.Contains("BAN HANH") || text6.Contains("KEM THEO"))) || SignatureRebuilder.IsAttachedDecisionIndicatorLine(text3))
					{
						paragraph2.Range.Font.Bold = 0;
						paragraph2.Range.Font.Italic = -1;
					}
					else if (flag5 && (num9 == -1 || num9 == 9999999))
					{
						switch (num8)
						{
						case -1:
						case 0:
							paragraph2.Range.Font.Bold = num8;
							break;
						default:
							paragraph2.Range.Font.Bold = ((componentStyle2 == null) ? (-1) : (componentStyle2.Bold ? (-1) : 0));
							break;
						case 9999999:
							break;
						}
						if (num9 == -1)
						{
							paragraph2.Range.Font.Italic = -1;
						}
					}
					else if (flag5 && num8 == 9999999)
					{
						if (componentStyle2 != null && componentStyle2.Italic)
						{
							paragraph2.Range.Font.Italic = -1;
						}
					}
					else
					{
						paragraph2.Range.Font.Bold = ((componentStyle2 == null) ? (-1) : (componentStyle2.Bold ? (-1) : 0));
						paragraph2.Range.Font.Italic = ((componentStyle2 != null) ? (componentStyle2.Italic ? (-1) : 0) : 0);
					}
					num5++;
					num6 = j;
				}
				if (flag)
				{
					if (flag3 && num7 > 0 && num7 <= doc.Paragraphs.Count)
					{
						try
						{
							Range range3 = doc.Paragraphs[num7].Range;
							object Unit2 = Missing.Value;
							object Count2 = Missing.Value;
							range3.Delete(ref Unit2, ref Count2);
							num7 = -1;
						}
						catch
						{
						}
					}
				}
				else if (num5 > 0 && num6 >= 1 && num6 <= doc.Paragraphs.Count)
				{
					try
					{
						Paragraph paragraph3 = doc.Paragraphs[num6];
						paragraph3.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						paragraph3.Range.Underline = WdUnderline.wdUnderlineNone;
						try
						{
							paragraph3.Range.ParagraphFormat.Borders.Enable = 0;
						}
						catch
						{
						}
						try
						{
							paragraph3.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						string text7;
						float size;
						int bold;
						if (flag2)
						{
							text7 = text;
							size = 14f;
							bold = num3;
						}
						else
						{
							string text8 = (paragraph3.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
								.Trim();
							text7 = UnderlineFormatter.CreateSolidSeparator(Math.Max(7, Math.Min(16, (int)Math.Round((double)text8.Length * 0.35))));
							size = 10f;
							bold = -1;
						}
						int num10 = ((flag3 && num7 > num6) ? num7 : (-1));
						if (num10 <= 0)
						{
							for (int k = num6 + 1; k <= Math.Min(doc.Paragraphs.Count, num6 + 4) && doc.Paragraphs[k].Range.Tables.Count <= 0; k++)
							{
								Paragraph paragraph4 = doc.Paragraphs[k];
								string text9 = (paragraph4.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
									.Trim();
								if (IsSeparatorParagraph(paragraph4, text9))
								{
									num10 = k;
									break;
								}
								if (text9.Length > 0 && !HeaderRebuilder.IsSeparatorLine(text9))
								{
									break;
								}
							}
						}
						int num11;
						if (num10 > 0 && num10 <= doc.Paragraphs.Count)
						{
							Paragraph paragraph5 = doc.Paragraphs[num10];
							UnderlineFormatter.SetParagraphTextSafe(paragraph5, text7);
							Range range4 = doc.Paragraphs[num10].Range;
							ParagraphFormat paragraphFormat = range4.ParagraphFormat;
							paragraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
							paragraphFormat.FirstLineIndent = 0f;
							paragraphFormat.LeftIndent = 0f;
							paragraphFormat.RightIndent = 0f;
							paragraphFormat.SpaceBefore = 2f;
							paragraphFormat.SpaceAfter = 6f;
							paragraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
							Font font = range4.Font;
							font.Name = "Times New Roman";
							font.Size = size;
							font.Bold = bold;
							font.Italic = 0;
							font.Underline = WdUnderline.wdUnderlineNone;
							try
							{
								paragraphFormat.Borders.Enable = 0;
							}
							catch
							{
							}
							try
							{
								paragraph5.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
							}
							catch
							{
							}
							try
							{
								paragraph5.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
							}
							catch
							{
							}
							try
							{
								paragraph5.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
							}
							catch
							{
							}
							while (num10 > num6 + 1)
							{
								try
								{
									Paragraph paragraph6 = doc.Paragraphs[num6 + 1];
									if ((paragraph6.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
										.Trim()
										.Length == 0 && paragraph6.Range.Tables.Count == 0)
									{
										Range range5 = paragraph6.Range;
										object Unit3 = Type.Missing;
										object Count3 = Type.Missing;
										range5.Delete(ref Unit3, ref Count3);
										num10--;
										continue;
									}
								}
								catch
								{
								}
								break;
							}
							num11 = num10;
						}
						else
						{
							Range range6 = InsertSeparatorParagraph(doc, paragraph3, text7);
							num11 = num6 + 1;
							ParagraphFormat paragraphFormat2 = range6.ParagraphFormat;
							paragraphFormat2.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
							paragraphFormat2.FirstLineIndent = 0f;
							paragraphFormat2.LeftIndent = 0f;
							paragraphFormat2.RightIndent = 0f;
							paragraphFormat2.SpaceBefore = 2f;
							paragraphFormat2.SpaceAfter = 6f;
							paragraphFormat2.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
							Font font2 = range6.Font;
							font2.Name = "Times New Roman";
							font2.Size = size;
							font2.Bold = bold;
							font2.Italic = 0;
							font2.Underline = WdUnderline.wdUnderlineNone;
							try
							{
								paragraphFormat2.Borders.Enable = 0;
							}
							catch
							{
							}
							try
							{
								range6.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
							}
							catch
							{
							}
							try
							{
								range6.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
							}
							catch
							{
							}
							try
							{
								range6.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
							}
							catch
							{
							}
						}
						int num12 = 0;
						while (num11 + 1 <= doc.Paragraphs.Count && ++num12 <= 10)
						{
							Paragraph paragraph7 = doc.Paragraphs[num11 + 1];
							if (paragraph7.Range.Tables.Count > 0)
							{
								break;
							}
							string text10 = (paragraph7.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
								.Trim();
							if (IsSeparatorParagraph(paragraph7, text10))
							{
								try
								{
									Range range7 = paragraph7.Range;
									object Count3 = Type.Missing;
									object Unit3 = Type.Missing;
									range7.Delete(ref Count3, ref Unit3);
								}
								catch
								{
									break;
								}
								continue;
							}
							try
							{
								paragraph7.Range.ParagraphFormat.Borders.Enable = 0;
							}
							catch
							{
							}
							try
							{
								paragraph7.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
							}
							catch
							{
							}
							try
							{
								paragraph7.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
							}
							catch
							{
							}
							try
							{
								paragraph7.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
							}
							catch
							{
							}
							break;
						}
						try
						{
							paragraph3.Range.ParagraphFormat.Borders.Enable = 0;
						}
						catch
						{
						}
						try
						{
							paragraph3.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						try
						{
							paragraph3.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						try
						{
							paragraph3.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						num7 = num11;
					}
					catch
					{
					}
				}
				else if (num5 == 0 && flag3 && num7 > 0 && num7 <= doc.Paragraphs.Count)
				{
					try
					{
						Range range8 = doc.Paragraphs[num7].Range;
						object Unit4 = Missing.Value;
						object Count4 = Missing.Value;
						range8.Delete(ref Unit4, ref Count4);
					}
					catch
					{
					}
				}
				try
				{
					int num13 = ((num7 > 0) ? num7 : Math.Max(i, num6));
					if (num13 >= 1 && num13 <= doc.Paragraphs.Count)
					{
						_lastTitleZoneEnd = doc.Paragraphs[num13].Range.End;
					}
				}
				catch
				{
				}
				return true;
			}
			return false;
		}

		public static bool IsLikelyLegacyEncoded(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			int num = 0;
			int num2 = 0;
			foreach (char c in text)
			{
				if (char.IsLetter(c))
				{
					num2++;
				}
				if ("µ\u00b8¹¶·\u00a8©ª«¬®¦¤¢£¡Þþ−§".IndexOf(c) >= 0)
				{
					num++;
				}
			}
			if (num2 < 50)
			{
				return false;
			}
			if (num >= 15 && num * 100 >= num2)
			{
				return true;
			}
			int count = Regex.Matches(text, "[aeiouyAEIOUYôơưâăêÔƠƯÂĂÊ][øùûõïäöüëØÙÛÕÏ]").Count;
			if (count >= 15)
			{
				return count * 100 >= num2;
			}
			return false;
		}

		private FormattingResult CheckLegacyEncoding(Document doc, RulePackType? forcedRulePack)
		{
			string text = null;
			try
			{
				object Start = 0;
				object End = Math.Min(doc.Content.End, 20000);
				text = doc.Range(ref Start, ref End).Text;
			}
			catch
			{
			}
			if (!IsLikelyLegacyEncoded(text))
			{
				return null;
			}
			return FormattingResult.NotApplied(forcedRulePack ?? RulePackType.ND30_2020, "Văn bản đang dùng bảng mã cũ (TCVN3/.VnTime hoặc VNI). HNA Văn bản đã giữ nguyên văn bản để tránh lỗi font. Hãy chuyển mã sang Unicode trước (nút Chuyển mã Unicode hoặc Unikey), sau đó chuẩn hóa lại.", canInsertTemplate: false);
		}

		private string GetDocumentSampleText(Document doc)
		{
			try
			{
				object Start = 0;
				object End = Math.Min(doc.Content.End, 2500);
				Range comObj = doc.Range(ref Start, ref End);
				object obj = comObj.Text;
				ComReleaser.Release(ref comObj);
				if (obj == null)
				{
					obj = "";
				}
				return (string)obj;
			}
			catch
			{
				return "";
			}
		}
	}
}
