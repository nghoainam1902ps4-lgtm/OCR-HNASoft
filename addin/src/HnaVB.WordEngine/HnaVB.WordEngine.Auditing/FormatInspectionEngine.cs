using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Auditing;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using HnaVB.Core.Rules;
using HnaVB.Core.Serialization;
using HnaVB.WordEngine.Formatters;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine.Auditing
{
	public static class FormatInspectionEngine
	{
		public static FormatInspectionReport InspectDocument(Document doc, RulePackType rulePack, PrintLayoutMode layoutMode = PrintLayoutMode.SingleSided, UserPersonalization personalization = null)
		{
			FormatInspectionReport formatInspectionReport = new FormatInspectionReport
			{
				DocumentName = GetDocTitle(doc),
				RulePack = rulePack,
				RulePackName = GetRulePackTitle(rulePack),
				PrintLayout = layoutMode,
				InspectionTime = DateTime.Now
			};
			if (doc == null)
			{
				return formatInspectionReport;
			}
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
			RuleEngine ruleEngine = new RuleEngine(ND30Rules.CreateProfile(), personalization);
			ruleEngine.SetActiveProfile(rulePack);
			ProfileModel activeProfile = ruleEngine.ActiveProfile;
			formatInspectionReport.RulePackName = activeProfile.CustomConfig?.Name ?? formatInspectionReport.RulePackName;
			FormatInspectionGroup formatInspectionGroup = new FormatInspectionGroup
			{
				GroupType = FormatCheckGroupType.PageSetup,
				GroupName = "1. Khổ giấy & Căn lề",
				IconGlyph = "\ud83d\udcc4"
			};
			InspectPageSetup(doc, activeProfile, personalization, rulePack, formatInspectionGroup);
			formatInspectionReport.Groups.Add(formatInspectionGroup);
			FormatInspectionGroup formatInspectionGroup2 = new FormatInspectionGroup
			{
				GroupType = FormatCheckGroupType.Typography,
				GroupName = "2. Phông chữ & Bảng mã",
				IconGlyph = "\ud83d\udd24"
			};
			InspectTypography(doc, formatInspectionGroup2);
			formatInspectionReport.Groups.Add(formatInspectionGroup2);
			FormatInspectionGroup formatInspectionGroup3 = new FormatInspectionGroup
			{
				GroupType = FormatCheckGroupType.HeaderElements,
				GroupName = "3. Quốc hiệu, Tên cơ quan, Số & Ngày",
				IconGlyph = "\ud83c\udfdb"
			};
			InspectHeaderElements(doc, activeProfile, formatInspectionGroup3);
			formatInspectionReport.Groups.Add(formatInspectionGroup3);
			FormatInspectionGroup formatInspectionGroup4 = new FormatInspectionGroup
			{
				GroupType = FormatCheckGroupType.TitleAndBody,
				GroupName = "4. Tiêu đề, Trích yếu & Đoạn văn",
				IconGlyph = "\ud83d\udcdd"
			};
			InspectTitleAndBody(doc, activeProfile, formatInspectionGroup4);
			formatInspectionReport.Groups.Add(formatInspectionGroup4);
			FormatInspectionGroup formatInspectionGroup5 = new FormatInspectionGroup
			{
				GroupType = FormatCheckGroupType.SignatureAndRecipients,
				GroupName = "5. Chữ ký & Nơi nhận",
				IconGlyph = "✍"
			};
			InspectSignatureAndRecipients(doc, activeProfile, formatInspectionGroup5);
			formatInspectionReport.Groups.Add(formatInspectionGroup5);
			FormatInspectionGroup formatInspectionGroup6 = new FormatInspectionGroup
			{
				GroupType = FormatCheckGroupType.SpacingAndPunctuation,
				GroupName = "6. Khoảng cách, Dấu câu & Dấu thanh",
				IconGlyph = "\ud83e\uddf9"
			};
			InspectSpacingAndToneMarks(doc, formatInspectionGroup6);
			formatInspectionReport.Groups.Add(formatInspectionGroup6);
			FormatInspectionGroup formatInspectionGroup7 = new FormatInspectionGroup
			{
				GroupType = FormatCheckGroupType.PageNumbering,
				GroupName = "7. Đánh số trang",
				IconGlyph = "\ud83d\udd22"
			};
			InspectPageNumbering(doc, activeProfile, formatInspectionGroup7);
			formatInspectionReport.Groups.Add(formatInspectionGroup7);
			return formatInspectionReport;
		}

		private static void InspectPageSetup(Document doc, ProfileModel profile, UserPersonalization personalization, RulePackType rulePack, FormatInspectionGroup group)
		{
			try
			{
				if (doc.Sections.Count != 0)
				{
					PageSetup pageSetup = doc.Sections[1].PageSetup;
					float num = UnitConverter.PtToMm(pageSetup.PageWidth);
					float num2 = UnitConverter.PtToMm(pageSetup.PageHeight);
					bool flag = (Math.Abs(num - 210f) <= 6f && Math.Abs(num2 - 297f) <= 6f) || (Math.Abs(num - 297f) <= 6f && Math.Abs(num2 - 210f) <= 6f);
					group.Items.Add(new FormatInspectionItem
					{
						Id = "PAGE_PAPER_A4",
						GroupType = FormatCheckGroupType.PageSetup,
						GroupName = group.GroupName,
						Title = "Khổ giấy tiêu chuẩn",
						Description = "",
						Status = (flag ? FormatCheckStatus.Passed : FormatCheckStatus.NeedsFix),
						CurrentValue = (flag ? "A4 (210 × 297 mm)" : $"{num:F0} × {num2:F0} mm (Chưa chuẩn A4)"),
						StandardValue = "A4 (210 × 297 mm)",
						RecommendedAction = "",
						IsSelected = !flag
					});
					float num3 = UnitConverter.PtToMm(pageSetup.TopMargin);
					float num4 = UnitConverter.PtToMm(pageSetup.BottomMargin);
					float num5 = UnitConverter.PtToMm(pageSetup.LeftMargin);
					float num6 = UnitConverter.PtToMm(pageSetup.RightMargin);
					float num7 = 20f;
					float num8 = 20f;
					float num9 = 30f;
					float num10 = 20f;
					MarginProfile marginProfile = personalization?.GetActiveMargins(rulePack);
					if (marginProfile != null && marginProfile.MarginTopMm > 0f)
					{
						num7 = marginProfile.MarginTopMm;
						num8 = marginProfile.MarginBottomMm;
						num9 = marginProfile.MarginLeftMm;
						num10 = marginProfile.MarginRightMm;
					}
					bool flag2 = Math.Abs(num3 - num7) <= 2.5f && Math.Abs(num4 - num8) <= 2.5f && Math.Abs(num5 - num9) <= 2.5f && Math.Abs(num6 - num10) <= 2.5f;
					group.Items.Add(new FormatInspectionItem
					{
						Id = "PAGE_MARGINS",
						GroupType = FormatCheckGroupType.PageSetup,
						GroupName = group.GroupName,
						Title = "Căn lề trang in",
						Description = "",
						Status = (flag2 ? FormatCheckStatus.Passed : FormatCheckStatus.NeedsFix),
						CurrentValue = $"Trên {num3:F0} · Dưới {num4:F0} · Trái {num5:F0} · Phải {num6:F0} mm",
						StandardValue = $"Trên {num7:F0} · Dưới {num8:F0} · Trái {num9:F0} · Phải {num10:F0} mm",
						RecommendedAction = "",
						IsSelected = !flag2
					});
				}
			}
			catch
			{
			}
		}

		private static void InspectTypography(Document doc, FormatInspectionGroup group)
		{
			try
			{
				HashSet<string> hashSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
				bool flag = false;
				string text = "";
				try
				{
					text = doc.Content.Text ?? "";
				}
				catch
				{
				}
				if (text.Contains("CéNG HßA") || text.Contains("QUYÕT §ÞNH") || text.Contains("ngµy") || text.Contains("th\u00b8ng"))
				{
					flag = true;
				}
				int num = Math.Min(doc.Paragraphs.Count, 40);
				for (int i = 1; i <= num; i++)
				{
					try
					{
						string name = doc.Paragraphs[i].Range.Font.Name;
						if (!string.IsNullOrEmpty(name) && !name.StartsWith("Times New Roman", StringComparison.OrdinalIgnoreCase))
						{
							hashSet.Add(name);
						}
					}
					catch
					{
					}
				}
				bool flag2 = hashSet.Count == 0;
				group.Items.Add(new FormatInspectionItem
				{
					Id = "FONT_TIMES_NEW_ROMAN",
					GroupType = FormatCheckGroupType.Typography,
					GroupName = group.GroupName,
					Title = "Phông chữ văn bản",
					Description = "",
					Status = (flag2 ? FormatCheckStatus.Passed : FormatCheckStatus.NeedsFix),
					CurrentValue = (flag2 ? "Times New Roman (Unicode)" : ("Đang dùng: " + string.Join(", ", hashSet.Take(3)))),
					StandardValue = "Times New Roman (Unicode)",
					RecommendedAction = "",
					IsSelected = !flag2
				});
				group.Items.Add(new FormatInspectionItem
				{
					Id = "FONT_TCVN3_LEGACY",
					GroupType = FormatCheckGroupType.Typography,
					GroupName = group.GroupName,
					Title = "Bảng mã ký tự",
					Description = "",
					Status = ((!flag) ? FormatCheckStatus.Passed : FormatCheckStatus.NeedsFix),
					CurrentValue = (flag ? "Chứa ký tự mã hóa cũ (TCVN3 / .VnTime)" : "Unicode dựng sẵn"),
					StandardValue = "Unicode dựng sẵn (TCVN 6909:2001)",
					RecommendedAction = "",
					IsSelected = flag
				});
			}
			catch
			{
			}
		}

		private static void InspectHeaderElements(Document doc, ProfileModel profile, FormatInspectionGroup group)
		{
			try
			{
				string text = "";
				try
				{
					text = doc.Content.Text ?? "";
				}
				catch
				{
				}
				bool num = text.Contains("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM") || text.Contains("ĐẢNG CỘNG SẢN VIỆT NAM") || text.Contains("ĐOÀN TNCS HỒ CHÍ MINH") || text.Contains("CONG HOA XA HOI");
				bool flag = text.Contains("Độc lập - Tự do - Hạnh phúc") || text.Contains("Doc lap - Tu do - Hanh phuc");
				bool flag2 = text.Contains("ỦY BAN") || text.Contains("BỘ ") || text.Contains("CÔNG AN") || text.Contains("SỞ ") || text.Contains("PHÒNG ") || text.Contains("TẬP ĐOÀN");
				bool flag3 = Regex.IsMatch(text, "Số\\s*:\\s*\\S+");
				bool flag4 = Regex.IsMatch(text, "(ngày|ngµy)\\s+\\d{1,2}\\s+(tháng|th\\u00b8ng)\\s+\\d{1,2}\\s+(năm|n\\u00a8m)\\s+\\d{4}", RegexOptions.IgnoreCase);
				bool flag5 = num && flag;
				group.Items.Add(new FormatInspectionItem
				{
					Id = "HEADER_NATIONAL_MOTTO",
					GroupType = FormatCheckGroupType.HeaderElements,
					GroupName = group.GroupName,
					Title = "Quốc hiệu & Tiêu ngữ",
					Description = "",
					Status = ((!flag5) ? FormatCheckStatus.Warning : FormatCheckStatus.Passed),
					CurrentValue = (flag5 ? "Đã có Quốc hiệu & Tiêu ngữ" : "Chưa đúng cỡ chữ, in đậm hoặc thiếu đường kẻ dưới"),
					StandardValue = "Quốc hiệu in hoa đậm 12-13pt; Tiêu ngữ đậm 13-14pt có đường kẻ",
					RecommendedAction = "",
					IsSelected = !flag5
				});
				bool flag6 = flag2 && flag3;
				group.Items.Add(new FormatInspectionItem
				{
					Id = "HEADER_ORG_AND_NUMBER",
					GroupType = FormatCheckGroupType.HeaderElements,
					GroupName = group.GroupName,
					Title = "Tên cơ quan & Số văn bản",
					Description = "",
					Status = ((!flag6) ? FormatCheckStatus.Warning : FormatCheckStatus.Passed),
					CurrentValue = (flag6 ? "Đã có tên cơ quan và số văn bản" : "Chưa đúng kiểu in hoa đứng hoặc sai định dạng 'Số: .../...'"),
					StandardValue = "Tên cơ quan in hoa đứng 12-13pt; Số: .../... ngang hàng Quốc hiệu",
					RecommendedAction = "",
					IsSelected = !flag6
				});
				group.Items.Add(new FormatInspectionItem
				{
					Id = "HEADER_DATE_PLACE",
					GroupType = FormatCheckGroupType.HeaderElements,
					GroupName = group.GroupName,
					Title = "Địa danh & Ngày tháng năm",
					Description = "",
					Status = ((!flag4) ? FormatCheckStatus.Warning : FormatCheckStatus.Passed),
					CurrentValue = (flag4 ? "Đã có ngày tháng năm in nghiêng" : "Chưa in nghiêng (Italic) hoặc chưa đúng vị trí dưới Tiêu ngữ"),
					StandardValue = "Chữ in nghiêng 13-14pt, đặt dưới Tiêu ngữ",
					RecommendedAction = "",
					IsSelected = !flag4
				});
			}
			catch
			{
			}
		}

		private static void InspectTitleAndBody(Document doc, ProfileModel profile, FormatInspectionGroup group)
		{
			try
			{
				string fullText = "";
				try
				{
					fullText = doc.Content.Text ?? "";
				}
				catch
				{
				}
				bool flag = new string[10] { "QUYẾT ĐỊNH", "THÔNG BÁO", "KẾ HOẠCH", "BÁO CÁO", "TỜ TRÌNH", "NGHỊ QUYẾT", "CÔNG VĂN", "BIÊN BẢN", "HƯỚNG DẪN", "QUY CHẾ" }.Any((string t) => fullText.Contains(t));
				group.Items.Add(new FormatInspectionItem
				{
					Id = "TITLE_AND_ABSTRACT",
					GroupType = FormatCheckGroupType.TitleAndBody,
					GroupName = group.GroupName,
					Title = "Tên loại văn bản & Trích yếu",
					Description = "",
					Status = ((!flag) ? FormatCheckStatus.Warning : FormatCheckStatus.Passed),
					CurrentValue = (flag ? "Đã có tên loại văn bản hợp lệ" : "Chưa có tên loại in hoa đậm hoặc chưa căn giữa"),
					StandardValue = "Tên loại in hoa đậm 14-15pt căn giữa; Trích yếu 12-14pt",
					RecommendedAction = "",
					IsSelected = !flag
				});
				int num = 0;
				int num2 = 0;
				int num3 = 0;
				int num4 = Math.Min(doc.Paragraphs.Count, 30);
				for (int num5 = 1; num5 <= num4; num5++)
				{
					try
					{
						Paragraph paragraph = doc.Paragraphs[num5];
						if ((paragraph.Range.Text ?? "").Trim().Length > 40)
						{
							num3++;
							if (paragraph.Alignment != WdParagraphAlignment.wdAlignParagraphJustify)
							{
								num++;
							}
							if (Math.Abs(paragraph.FirstLineIndent - UnitConverter.MmToPt(10f)) > 8f && Math.Abs(paragraph.FirstLineIndent - UnitConverter.MmToPt(12.7f)) > 8f && paragraph.FirstLineIndent <= 0f)
							{
								num2++;
							}
						}
					}
					catch
					{
					}
				}
				bool flag2 = num3 == 0 || (num <= 1 && num2 <= 1);
				group.Items.Add(new FormatInspectionItem
				{
					Id = "BODY_PARAGRAPHS",
					GroupType = FormatCheckGroupType.TitleAndBody,
					GroupName = group.GroupName,
					Title = "Căn lề & Thụt dòng nội dung",
					Description = "",
					Status = (flag2 ? FormatCheckStatus.Passed : FormatCheckStatus.NeedsFix),
					CurrentValue = (flag2 ? "Đã căn đều 2 lề và thụt dòng chuẩn" : $"{num} đoạn chưa căn đều (Justify), {num2} đoạn chưa thụt lề 1cm"),
					StandardValue = "Căn đều 2 lề (Justify), thụt dòng 1 - 1.27 cm, dãn đoạn 6pt",
					RecommendedAction = "",
					IsSelected = !flag2
				});
			}
			catch
			{
			}
		}

		private static void InspectSignatureAndRecipients(Document doc, ProfileModel profile, FormatInspectionGroup group)
		{
			try
			{
				string text = "";
				try
				{
					text = doc.Content.Text ?? "";
				}
				catch
				{
				}
				bool flag = text.Contains("GIÁM ĐỐC") || text.Contains("CHỦ TỊCH") || text.Contains("TRƯỞNG PHÒNG") || text.Contains("HIỆU TRƯỞNG") || text.Contains("THỦ TRƯỞNG") || text.Contains("KT. ") || text.Contains("TL. ");
				bool flag2 = text.Contains("Nơi nhận") || text.Contains("Nơi nhận:") || text.Contains("NOI NHAN");
				group.Items.Add(new FormatInspectionItem
				{
					Id = "SIGNATURE_BLOCK",
					GroupType = FormatCheckGroupType.SignatureAndRecipients,
					GroupName = group.GroupName,
					Title = "Khối chức vụ & Người ký",
					Description = "",
					Status = ((!flag) ? FormatCheckStatus.Warning : FormatCheckStatus.Passed),
					CurrentValue = (flag ? "Đã có chức vụ và người ký" : "Chưa in hoa đậm chức vụ hoặc sai vị trí"),
					StandardValue = ((profile.RulePack == RulePackType.HD05_VPTW) ? "Quyền hạn ký (T/M, K/T) in hoa đậm, chức vụ ký chữ đứng in thường 14pt; Họ tên in đậm đặt góc phải" : "Chức vụ in hoa đậm 13-14pt; Họ tên in đậm đặt góc phải"),
					RecommendedAction = "",
					IsSelected = !flag
				});
				group.Items.Add(new FormatInspectionItem
				{
					Id = "RECIPIENTS_BLOCK",
					GroupType = FormatCheckGroupType.SignatureAndRecipients,
					GroupName = group.GroupName,
					Title = "Khối Nơi nhận",
					Description = "",
					Status = ((!flag2) ? FormatCheckStatus.Warning : FormatCheckStatus.Passed),
					CurrentValue = (flag2 ? "Đã có khối Nơi nhận" : "Từ 'Nơi nhận:' chưa đúng định dạng hoặc sai vị trí"),
					StandardValue = ((profile.RulePack == RulePackType.HD05_VPTW) ? "'Nơi nhận:' cỡ 14pt đứng gạch chân; Danh sách nhận cỡ 12pt (sau mỗi mục dấu phẩy, kết thúc dấu chấm)" : "'Nơi nhận:' in đậm nghiêng 12pt; Danh sách nhận cỡ 11pt đặt góc trái"),
					RecommendedAction = "",
					IsSelected = !flag2
				});
			}
			catch
			{
			}
		}

		private static void InspectSpacingAndToneMarks(Document doc, FormatInspectionGroup group)
		{
			try
			{
				string fullText = "";
				try
				{
					fullText = doc.Content.Text ?? "";
				}
				catch
				{
				}
				string input = Regex.Replace(Regex.Replace(Regex.Replace(fullText, "(Số\\s*:\\s{2,}\\/|Số\\s*:\\s{2,}[\\/\\-A-Za-z0-9_\\.]+|Số\\s{2,}[\\/\\-A-Za-z0-9_\\.]+)", "Số: /"), "(ngày\\s{2,}tháng(\\s{2,}năm|\\s+\\d{4})?|tháng\\s{2,}năm|ngày\\s{2,})", "ngày tháng"), "___VF_[A-Z0-9_]+___", "");
				int count = Regex.Matches(input, "[^\\r\\n ]  +[^\\r\\n ]").Count;
				int count2 = Regex.Matches(input, "\\s+[,\\.\\:;\\?\\!]").Count;
				int count3 = Regex.Matches(input, "(\\(\\s+|\\s+\\)|\\[\\s+|\\s+\\])").Count;
				bool flag = count + count2 + count3 == 0;
				group.Items.Add(new FormatInspectionItem
				{
					Id = "SPACING_AND_PUNCTUATION",
					GroupType = FormatCheckGroupType.SpacingAndPunctuation,
					GroupName = group.GroupName,
					Title = "Khoảng trắng thừa & Dấu câu",
					Description = "",
					Status = (flag ? FormatCheckStatus.Passed : FormatCheckStatus.NeedsFix),
					CurrentValue = (flag ? "Không có lỗi khoảng trắng thừa hoặc dấu câu" : $"{count} khoảng trắng kép, {count2} dấu cách trước dấu câu"),
					StandardValue = "Dấu cách đơn; Viết liền trước dấu chấm, phẩy, hai chấm",
					RecommendedAction = "",
					IsSelected = !flag
				});
				List<string> list = new string[21]
				{
					"hoà", "toà", "thuỷ", "uỷ", "thoả", "xoá", "khoá", "hoá", "toả", "doạ",
					"toạ", "hoạ", "loà", "loá", "tuỳ", "tuý", "nhuỵ", "luỵ", "thuỳ", "qủan",
					"Qúy"
				}.Where((string w) => fullText.IndexOf(w, StringComparison.Ordinal) >= 0).ToList();
				bool flag2 = list.Count == 0;
				group.Items.Add(new FormatInspectionItem
				{
					Id = "TONE_MARKS_NEW_STANDARD",
					GroupType = FormatCheckGroupType.SpacingAndPunctuation,
					GroupName = group.GroupName,
					Title = "Dấu thanh tiếng Việt kiểu mới",
					Description = "",
					Status = (flag2 ? FormatCheckStatus.Passed : FormatCheckStatus.NeedsFix),
					CurrentValue = (flag2 ? "Dấu thanh đã chuẩn mới" : ("Dùng dấu kiểu cũ (" + string.Join(", ", list.Take(4)) + ")")),
					StandardValue = "Đặt ở âm chính: hòa, tòa, thủy, ủy, quản, Quý...",
					RecommendedAction = "",
					IsSelected = !flag2
				});
			}
			catch
			{
			}
		}

		private static void InspectPageNumbering(Document doc, ProfileModel profile, FormatInspectionGroup group)
		{
			try
			{
				int num = 1;
				try
				{
					object IncludeFootnotesAndEndnotes = Type.Missing;
					num = doc.ComputeStatistics(WdStatistic.wdStatisticPages, ref IncludeFootnotesAndEndnotes);
				}
				catch
				{
				}
				bool flag = false;
				try
				{
					foreach (Section section in doc.Sections)
					{
						HeaderFooter headerFooter = section.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary];
						if (headerFooter != null && headerFooter.PageNumbers != null && headerFooter.PageNumbers.Count > 0)
						{
							flag = true;
							break;
						}
					}
				}
				catch
				{
				}
				bool flag2 = num <= 1 || flag;
				group.Items.Add(new FormatInspectionItem
				{
					Id = "PAGE_NUMBERING",
					GroupType = FormatCheckGroupType.PageNumbering,
					GroupName = group.GroupName,
					Title = "Đánh số trang",
					Description = "",
					Status = ((!flag2) ? FormatCheckStatus.Warning : FormatCheckStatus.Passed),
					CurrentValue = (flag2 ? "Đã có số trang hợp lệ" : "Chưa có số trang hoặc sai vị trí giữa lề trên"),
					StandardValue = "Số trang tự động ở giữa lề trên, cỡ 13-14pt (ẩn trang 1)",
					RecommendedAction = "",
					IsSelected = !flag2
				});
			}
			catch
			{
			}
		}

		public static int ApplySelectedFixes(Document doc, RulePackType rulePack, PrintLayoutMode layoutMode, HashSet<string> selectedItemIds, UserPersonalization personalization, Action<int, string> onProgress = null)
		{
			if (doc == null || selectedItemIds == null || selectedItemIds.Count == 0)
			{
				return 0;
			}
			int num = 0;
			Application application = doc.Application;
			WordFormatEngine.SafelyExitTableSelection(doc);
			using (new ScreenFreezeScope(application))
			{
				using (new SafeUndoScope(application, "HNA Văn bản - Áp Dụng Sửa Thể Thức Theo Kiểm Tra"))
				{
					WordFormatEngine wordFormatEngine = new WordFormatEngine();
					RuleEngine ruleEngine = new RuleEngine(ND30Rules.CreateProfile(), personalization);
					ruleEngine.SetActiveProfile(rulePack);
					ProfileModel activeProfile = ruleEngine.ActiveProfile;
					if (selectedItemIds.Contains("FONT_TIMES_NEW_ROMAN") || selectedItemIds.Contains("FONT_TCVN3_LEGACY"))
					{
						onProgress?.Invoke(15, "Đang đồng nhất phông chữ Times New Roman (Unicode)...");
						WordToolEngine.ConvertOldFontsToUnicode(doc);
						num++;
					}
					if (selectedItemIds.Contains("PAGE_PAPER_A4") || selectedItemIds.Contains("PAGE_MARGINS"))
					{
						onProgress?.Invoke(30, "Đang căn lề trang in và khổ giấy A4 chuẩn...");
						WordToolEngine.ApplyPageSetupA4(doc, rulePack, layoutMode, personalization);
						num++;
					}
					if (selectedItemIds.Contains("HEADER_NATIONAL_MOTTO") || selectedItemIds.Contains("HEADER_ORG_AND_NUMBER") || selectedItemIds.Contains("HEADER_DATE_PLACE"))
					{
						onProgress?.Invoke(45, "Đang chuẩn hóa khối Quốc hiệu, Cơ quan ban hành, Số & Ngày...");
						wordFormatEngine.ManualFormatHeader(doc, rulePack);
						num++;
					}
					if (selectedItemIds.Contains("TITLE_AND_ABSTRACT"))
					{
						onProgress?.Invoke(60, "Đang chuẩn hóa Tên loại văn bản & Trích yếu...");
						wordFormatEngine.ManualFormatTitle(doc, rulePack);
						num++;
					}
					if (selectedItemIds.Contains("BODY_PARAGRAPHS"))
					{
						onProgress?.Invoke(70, "Đang căn đều 2 lề, thụt dòng đầu và giãn dòng đoạn văn...");
						wordFormatEngine.ManualFormatBody(doc, rulePack);
						num++;
					}
					if (selectedItemIds.Contains("SIGNATURE_BLOCK") || selectedItemIds.Contains("RECIPIENTS_BLOCK"))
					{
						onProgress?.Invoke(80, "Đang chuẩn hóa khối Chữ ký, Thẩm quyền & Nơi nhận...");
						wordFormatEngine.ManualFormatSignature(doc, rulePack);
						num++;
					}
					if (selectedItemIds.Contains("SPACING_AND_PUNCTUATION"))
					{
						onProgress?.Invoke(88, "Đang làm sạch khoảng trắng thừa và chuẩn hóa vị trí dấu câu...");
						WordToolEngine.CleanSpacingErrors(doc);
						num++;
					}
					if (selectedItemIds.Contains("TONE_MARKS_NEW_STANDARD"))
					{
						onProgress?.Invoke(94, "Đang chuẩn hóa dấu thanh tiếng Việt theo chuẩn mới...");
						WordToolEngine.StandardizeToneMarks(doc);
						num++;
					}
					if (selectedItemIds.Contains("PAGE_NUMBERING"))
					{
						onProgress?.Invoke(98, "Đang đánh số trang chính giữa lề trên...");
						HeaderFooterFormatter.ApplyPageNumbers(doc, activeProfile.PageNumber, preserveUserContent: true);
						num++;
					}
				}
			}
			return num;
		}

		private static string GetDocTitle(Document doc)
		{
			try
			{
				string name = doc.Name;
				return string.IsNullOrEmpty(name) ? "Tài liệu hiện tại" : name;
			}
			catch
			{
				return "Tài liệu hiện tại";
			}
		}

		private static string GetRulePackTitle(RulePackType rulePack)
		{
			if (rulePack == RulePackType.HD05_VPTW)
			{
				return "2. Văn bản Đảng (HD 05-HD/VPTW)";
			}
			return "1. Văn bản Hành chính (Nghị định 30/2020/NĐ-CP)";
		}
	}
}
