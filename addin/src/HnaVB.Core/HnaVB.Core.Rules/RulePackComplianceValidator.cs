using System;
using System.Globalization;
using System.Text.RegularExpressions;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;

namespace HnaVB.Core.Rules
{
	public static class RulePackComplianceValidator
	{
		private static readonly string[] AdminAgencySepAllowed = new string[2] { "SolidLine", "FullLine" };

		private static readonly string[] AdminSubjectSepAllowed = new string[2] { "SolidLine", "None" };

		private static readonly string[] RightHeaderLineAllowed = new string[2] { "FullWidth", "HalfWidth" };

		public static void SanitizeSafeBounds(RulePackConfig config)
		{
			if (config != null)
			{
				if (string.IsNullOrWhiteSpace(config.FontName))
				{
					config.FontName = "Times New Roman";
				}
				if (string.IsNullOrWhiteSpace(config.PaperSize))
				{
					config.PaperSize = "A4";
				}
				config.MarginTopMm = ClampSafe(config.MarginTopMm, 0f, 100f, 20f);
				config.MarginBottomMm = ClampSafe(config.MarginBottomMm, 0f, 100f, 20f);
				config.MarginLeftMm = ClampSafe(config.MarginLeftMm, 0f, 100f, 30f);
				config.MarginRightMm = ClampSafe(config.MarginRightMm, 0f, 100f, 15f);
				config.MarginGutterMm = ClampSafe(config.MarginGutterMm, 0f, 50f, 0f);
				config.FirstLineIndentCm = ClampSafe(config.FirstLineIndentCm, 0f, 10f, 1f);
				config.SpacingBeforePt = ClampSafe(config.SpacingBeforePt, 0f, 100f, 0f);
				config.SpacingAfterPt = ClampSafe(config.SpacingAfterPt, 0f, 100f, 6f);
				if (config.SignatureBlankLines < 1 || config.SignatureBlankLines > 10)
				{
					config.SignatureBlankLines = Math.Max(1, Math.Min(10, config.SignatureBlankLines));
				}
				if (string.IsNullOrWhiteSpace(config.LineSpacing))
				{
					config.LineSpacing = ((config.BaseType == RulePackType.HD05_VPTW) ? "Exactly 20pt" : "1.15 lines");
				}
				config.FontSize = ClampSafe(config.FontSize, 6f, 72f, 14f);
				config.SizeFootnote = ClampSafe(config.SizeFootnote, 6f, 48f, 10f);
				config.SizeQuocHieu = ClampSafe(config.SizeQuocHieu, 6f, 72f, 13f);
				config.SizeTieuNgu = ClampSafe(config.SizeTieuNgu, 6f, 72f, 13f);
				config.SizeCoQuanCapTren = ClampSafe(config.SizeCoQuanCapTren, 6f, 72f, 13f);
				config.SizeCoQuan = ClampSafe(config.SizeCoQuan, 6f, 72f, 13f);
				config.SizeSoKyHieu = ClampSafe(config.SizeSoKyHieu, 6f, 72f, 14f);
				config.SizeDiaDanh = ClampSafe(config.SizeDiaDanh, 6f, 72f, 14f);
				config.SizeTenLoai = ClampSafe(config.SizeTenLoai, 6f, 72f, 14f);
				config.SizeTrichYeu = ClampSafe(config.SizeTrichYeu, 6f, 72f, 14f);
				config.SizeTrichYeuCongVan = ClampSafe(config.SizeTrichYeuCongVan, 6f, 72f, 12f);
				config.SizeTieuDeNoiNhan = ClampSafe(config.SizeTieuDeNoiNhan, 6f, 72f, 12f);
				config.SizeNoiNhan = ClampSafe(config.SizeNoiNhan, 6f, 72f, 11f);
				config.SizeQuyenHanKy = ClampSafe(config.SizeQuyenHanKy, 6f, 72f, 14f);
				config.SizeChuKy = ClampSafe(config.SizeChuKy, 6f, 72f, 14f);
				if (string.IsNullOrWhiteSpace(config.RecipientHeaderText))
				{
					config.RecipientHeaderText = "Nơi nhận:";
				}
				if (string.IsNullOrWhiteSpace(config.RecipientBulletChar))
				{
					config.RecipientBulletChar = "-";
				}
				if (string.IsNullOrWhiteSpace(config.PageNumberPosition))
				{
					config.PageNumberPosition = "Header";
				}
				if (string.IsNullOrWhiteSpace(config.PageNumberAlign))
				{
					config.PageNumberAlign = "Center";
				}
			}
		}

		private static float ClampSafe(float value, float min, float max, float fallback)
		{
			if (float.IsNaN(value) || float.IsInfinity(value))
			{
				return fallback;
			}
			if (value < min)
			{
				if (!(min > 0f) || !(value <= 0f))
				{
					return min;
				}
				return fallback;
			}
			if (value > max)
			{
				return max;
			}
			return value;
		}

		public static ComplianceCheckResult ValidateAndSanitize(RulePackConfig config, bool applyFix = true)
		{
			ComplianceCheckResult complianceCheckResult = new ComplianceCheckResult();
			if (config == null)
			{
				return complianceCheckResult;
			}
			RulePackType baseType = config.BaseType;
			bool flag = baseType == RulePackType.HD05_VPTW;
			bool flag2 = baseType == RulePackType.HD29_TWDTN;
			bool flag3 = flag || flag2;
			if (!string.Equals(config.FontName?.Trim(), "Times New Roman", StringComparison.OrdinalIgnoreCase))
			{
				complianceCheckResult.Adjustments.Add("Phông chữ '" + config.FontName + "' -> 'Times New Roman'");
				if (applyFix)
				{
					config.FontName = "Times New Roman";
				}
			}
			string text = (config.PaperSize ?? "A4").Trim().ToUpperInvariant();
			if (flag3)
			{
				if (text != "A4" && text != "A5")
				{
					complianceCheckResult.Adjustments.Add("Khổ giấy '" + config.PaperSize + "' -> 'A4'");
					if (applyFix)
					{
						config.PaperSize = "A4";
					}
				}
				else if (applyFix)
				{
					config.PaperSize = text;
				}
			}
			else if (text != "A4" && (!(text == "A3") || config.IsPortrait))
			{
				complianceCheckResult.Adjustments.Add("Khổ giấy '" + config.PaperSize + "' -> 'A4'");
				if (applyFix)
				{
					config.PaperSize = "A4";
				}
			}
			else if (applyFix)
			{
				config.PaperSize = text;
			}
			int num;
			float num2;
			if (flag3)
			{
				num = (string.Equals(text, "A5", StringComparison.OrdinalIgnoreCase) ? 1 : 0);
				if (num != 0)
				{
					num2 = 15f;
					goto IL_01c1;
				}
			}
			else
			{
				num = 0;
			}
			num2 = 20f;
			goto IL_01c1;
			IL_01c1:
			float min = num2;
			float max = ((num != 0) ? 20f : 25f);
			float min2 = ((num != 0) ? 15f : 20f);
			float max2 = ((num != 0) ? 20f : 25f);
			float min3 = ((num != 0) ? 20f : 30f);
			float max3 = ((num != 0) ? 25f : 35f);
			float min4 = 15f;
			float max4 = 20f;
			ClampFloat(complianceCheckResult, applyFix, "Lề trên (mm)", config.MarginTopMm, min, max, delegate(float v)
			{
				config.MarginTopMm = v;
			});
			ClampFloat(complianceCheckResult, applyFix, "Lề dưới (mm)", config.MarginBottomMm, min2, max2, delegate(float v)
			{
				config.MarginBottomMm = v;
			});
			ClampFloat(complianceCheckResult, applyFix, "Lề trái (mm)", config.MarginLeftMm, min3, max3, delegate(float v)
			{
				config.MarginLeftMm = v;
			});
			ClampFloat(complianceCheckResult, applyFix, "Lề phải (mm)", config.MarginRightMm, min4, max4, delegate(float v)
			{
				config.MarginRightMm = v;
			});
			ClampFloat(complianceCheckResult, applyFix, "Lề gáy (mm)", config.MarginGutterMm, 0f, 10f, delegate(float v)
			{
				config.MarginGutterMm = v;
			});
			ClampFloat(complianceCheckResult, applyFix, "Thụt đầu dòng (cm)", config.FirstLineIndentCm, 1f, 1.27f, delegate(float v)
			{
				config.FirstLineIndentCm = v;
			});
			ClampFloat(complianceCheckResult, applyFix, "Khoảng cách trước đoạn (pt)", config.SpacingBeforePt, 0f, 6f, delegate(float v)
			{
				config.SpacingBeforePt = v;
			});
			ClampFloat(complianceCheckResult, applyFix, "Khoảng cách sau đoạn (pt)", config.SpacingAfterPt, 6f, 12f, delegate(float v)
			{
				config.SpacingAfterPt = v;
			});
			if (config.SignatureBlankLines < 3 || config.SignatureBlankLines > 6)
			{
				int num3 = Math.Max(3, Math.Min(6, config.SignatureBlankLines));
				complianceCheckResult.Adjustments.Add($"Số dòng trống ký ({config.SignatureBlankLines}) -> {num3}");
				if (applyFix)
				{
					config.SignatureBlankLines = num3;
				}
			}
			if (!IsValidLineSpacing(config.LineSpacing, out var sanitized))
			{
				string text2 = ((!string.IsNullOrEmpty(sanitized)) ? sanitized : (flag ? "Exactly 20pt" : "1.15 lines"));
				complianceCheckResult.Adjustments.Add("Giãn dòng '" + config.LineSpacing + "' -> '" + text2 + "'");
				if (applyFix)
				{
					config.LineSpacing = text2;
				}
			}
			if (config.BoldThanBai)
			{
				complianceCheckResult.Adjustments.Add("Nội dung chính không được in đậm toàn đoạn");
				if (applyFix)
				{
					config.BoldThanBai = false;
				}
			}
			if (config.ItalicThanBai)
			{
				complianceCheckResult.Adjustments.Add("Nội dung chính không được in nghiêng toàn đoạn");
				if (applyFix)
				{
					config.ItalicThanBai = false;
				}
			}
			ClampRoleSize(complianceCheckResult, applyFix, baseType, (!flag3) ? SemanticRole.NationalHeader : SemanticRole.PartyHeader, "Cỡ Quốc hiệu/Tiêu đề", config.SizeQuocHieu, delegate(float v)
			{
				config.SizeQuocHieu = v;
			});
			if (!flag3 || config.HasTieuNgu)
			{
				ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.Motto, "Cỡ Tiêu ngữ", config.SizeTieuNgu, delegate(float v)
				{
					config.SizeTieuNgu = v;
				});
			}
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.SuperiorAgency, "Cỡ CQ cấp trên", config.SizeCoQuanCapTren, delegate(float v)
			{
				config.SizeCoQuanCapTren = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.IssuingAgency, "Cỡ CQ ban hành", config.SizeCoQuan, delegate(float v)
			{
				config.SizeCoQuan = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.DocumentNumber, "Cỡ Số ký hiệu", config.SizeSoKyHieu, delegate(float v)
			{
				config.SizeSoKyHieu = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.DocumentDate, "Cỡ Địa danh/Ngày", config.SizeDiaDanh, delegate(float v)
			{
				config.SizeDiaDanh = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.DocumentType, "Cỡ Tên loại VB", config.SizeTenLoai, delegate(float v)
			{
				config.SizeTenLoai = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.SubjectExcerpt, "Cỡ Trích yếu", config.SizeTrichYeu, delegate(float v)
			{
				config.SizeTrichYeu = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.DispatchSubject, "Cỡ Trích yếu Công văn", config.SizeTrichYeuCongVan, delegate(float v)
			{
				config.SizeTrichYeuCongVan = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.BodyText, "Cỡ Nội dung chính", config.FontSize, delegate(float v)
			{
				config.FontSize = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.Footnote, "Cỡ Chú thích (Footnote)", config.SizeFootnote, delegate(float v)
			{
				config.SizeFootnote = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.RecipientHeader, "Cỡ Tiêu đề Nơi nhận", config.SizeTieuDeNoiNhan, delegate(float v)
			{
				config.SizeTieuDeNoiNhan = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.RecipientItem, "Cỡ Danh mục Nơi nhận", config.SizeNoiNhan, delegate(float v)
			{
				config.SizeNoiNhan = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.SignAuthority, "Cỡ Quyền hạn ký", config.SizeQuyenHanKy, delegate(float v)
			{
				config.SizeQuyenHanKy = v;
			});
			ClampRoleSize(complianceCheckResult, applyFix, baseType, SemanticRole.SignerName, "Cỡ Họ tên người ký", config.SizeChuKy, delegate(float v)
			{
				config.SizeChuKy = v;
			});
			if (flag)
			{
				EnforceString(complianceCheckResult, applyFix, "Tiêu đề Đảng", config.RightHeaderTitle, "ĐẢNG CỘNG SẢN VIỆT NAM", delegate(string v)
				{
					config.RightHeaderTitle = v;
				});
				if (config.HasTieuNgu)
				{
					complianceCheckResult.Adjustments.Add("Văn bản Đảng không dùng dòng Tiêu ngữ");
					if (applyFix)
					{
						config.HasTieuNgu = false;
					}
				}
				if (!string.IsNullOrEmpty(config.TieuNguText) && applyFix)
				{
					config.TieuNguText = "";
				}
				EnforceString(complianceCheckResult, applyFix, "Đường kẻ dưới cơ quan (HĐ 05)", config.AgencySeparatorStyle, "Asterisk", delegate(string v)
				{
					config.AgencySeparatorStyle = v;
				});
				EnforceString(complianceCheckResult, applyFix, "Đường kẻ dưới trích yếu (HĐ 05)", config.SubjectSeparatorStyle, "FiveDashes", delegate(string v)
				{
					config.SubjectSeparatorStyle = v;
				});
				if (config.BoldTieuDeNoiNhan)
				{
					complianceCheckResult.Adjustments.Add("'Nơi nhận:' HĐ 05 không in đậm");
					if (applyFix)
					{
						config.BoldTieuDeNoiNhan = false;
					}
				}
				if (config.ItalicTieuDeNoiNhan)
				{
					complianceCheckResult.Adjustments.Add("'Nơi nhận:' HĐ 05 không in nghiêng");
					if (applyFix)
					{
						config.ItalicTieuDeNoiNhan = false;
					}
				}
				if (!config.UnderlineTieuDeNoiNhan)
				{
					complianceCheckResult.Adjustments.Add("'Nơi nhận:' HĐ 05 phải gạch chân");
					if (applyFix)
					{
						config.UnderlineTieuDeNoiNhan = true;
					}
				}
				if (config.BoldChucVuKy)
				{
					complianceCheckResult.Adjustments.Add("Chức danh người ký văn bản Đảng (HĐ 05) phải chữ đứng, in thường (không đậm)");
					if (applyFix)
					{
						config.BoldChucVuKy = false;
					}
				}
				EnforceString(complianceCheckResult, applyFix, "Dấu kết thúc nơi nhận (HĐ 05)", config.RecipientItemPunctuation, ",", delegate(string v)
				{
					config.RecipientItemPunctuation = v;
				});
			}
			else if (flag2)
			{
				EnforceString(complianceCheckResult, applyFix, "Tiêu đề Đoàn", config.RightHeaderTitle, "ĐOÀN TNCS HỒ CHÍ MINH", delegate(string v)
				{
					config.RightHeaderTitle = v;
				});
				if (config.HasTieuNgu)
				{
					complianceCheckResult.Adjustments.Add("Văn bản Đoàn không dùng dòng Tiêu ngữ");
					if (applyFix)
					{
						config.HasTieuNgu = false;
					}
				}
				if (!string.IsNullOrEmpty(config.TieuNguText) && applyFix)
				{
					config.TieuNguText = "";
				}
				EnforceString(complianceCheckResult, applyFix, "Đường kẻ dưới cơ quan (HĐ 29)", config.AgencySeparatorStyle, "ThreeAsterisks", delegate(string v)
				{
					config.AgencySeparatorStyle = v;
				});
				if (!config.BoldTieuDeNoiNhan)
				{
					complianceCheckResult.Adjustments.Add("'Nơi nhận:' HĐ 29 phải in đậm");
					if (applyFix)
					{
						config.BoldTieuDeNoiNhan = true;
					}
				}
				if (config.ItalicTieuDeNoiNhan)
				{
					complianceCheckResult.Adjustments.Add("'Nơi nhận:' HĐ 29 chữ đứng");
					if (applyFix)
					{
						config.ItalicTieuDeNoiNhan = false;
					}
				}
				if (config.UnderlineTieuDeNoiNhan)
				{
					complianceCheckResult.Adjustments.Add("'Nơi nhận:' HĐ 29 không gạch chân");
					if (applyFix)
					{
						config.UnderlineTieuDeNoiNhan = false;
					}
				}
			}
			else
			{
				EnforceString(complianceCheckResult, applyFix, "Quốc hiệu", config.RightHeaderTitle, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", delegate(string v)
				{
					config.RightHeaderTitle = v;
				});
				if (!config.HasTieuNgu)
				{
					complianceCheckResult.Adjustments.Add("Văn bản Nhà nước bắt buộc có Tiêu ngữ");
					if (applyFix)
					{
						config.HasTieuNgu = true;
					}
				}
				EnforceString(complianceCheckResult, applyFix, "Tiêu ngữ", config.TieuNguText, "Độc lập - Tự do - Hạnh phúc", delegate(string v)
				{
					config.TieuNguText = v;
				});
				EnforceOneOf(complianceCheckResult, applyFix, "Đường kẻ dưới Quốc hiệu", config.RightHeaderLineStyle, RightHeaderLineAllowed, "FullWidth", delegate(string v)
				{
					config.RightHeaderLineStyle = v;
				});
				EnforceOneOf(complianceCheckResult, applyFix, "Đường kẻ dưới cơ quan", config.AgencySeparatorStyle, AdminAgencySepAllowed, "SolidLine", delegate(string v)
				{
					config.AgencySeparatorStyle = v;
				});
				EnforceOneOf(complianceCheckResult, applyFix, "Đường kẻ dưới trích yếu", config.SubjectSeparatorStyle, AdminSubjectSepAllowed, "SolidLine", delegate(string v)
				{
					config.SubjectSeparatorStyle = v;
				});
				if (!config.BoldTieuDeNoiNhan)
				{
					complianceCheckResult.Adjustments.Add("'Nơi nhận:' NĐ 30 phải in đậm");
					if (applyFix)
					{
						config.BoldTieuDeNoiNhan = true;
					}
				}
				if (!config.ItalicTieuDeNoiNhan)
				{
					complianceCheckResult.Adjustments.Add("'Nơi nhận:' NĐ 30 phải in nghiêng");
					if (applyFix)
					{
						config.ItalicTieuDeNoiNhan = true;
					}
				}
				if (config.UnderlineTieuDeNoiNhan)
				{
					complianceCheckResult.Adjustments.Add("'Nơi nhận:' NĐ 30 không gạch chân");
					if (applyFix)
					{
						config.UnderlineTieuDeNoiNhan = false;
					}
				}
			}
			if (string.IsNullOrWhiteSpace(config.RecipientHeaderText))
			{
				complianceCheckResult.Adjustments.Add("Tiêu đề Nơi nhận trống -> 'Nơi nhận:'");
				if (applyFix)
				{
					config.RecipientHeaderText = "Nơi nhận:";
				}
			}
			if (string.IsNullOrWhiteSpace(config.RecipientBulletChar))
			{
				complianceCheckResult.Adjustments.Add("Ký tự đầu dòng Nơi nhận trống -> '-'");
				if (applyFix)
				{
					config.RecipientBulletChar = "-";
				}
			}
			complianceCheckResult.IsCompliant = complianceCheckResult.Adjustments.Count == 0;
			return complianceCheckResult;
		}

		public static string GetLegalGuidanceSummary(RulePackType type)
		{
			switch (type)
			{
			case RulePackType.HD05_VPTW:
				return "HD 05-HD/VPTW (Đảng): A4 (lề 20-20-30-15mm) hoặc A5; Times New Roman 14–15pt; Tên loại 15–16pt; Trích yếu 14–15pt + '-----'; CQ ban hành 14pt + '*'; Nơi nhận 14pt gạch chân, mục 12pt kết thúc ','/'.'.";
			case RulePackType.HD29_TWDTN:
				return "HD 29-HD/TWĐTN (Đoàn): A4 (lề 20-20-30-20mm) hoặc A5; Times New Roman 14pt; Tiêu đề Đoàn 15pt; CQ ban hành 14pt + '***'; Địa danh 13pt nghiêng; Tên loại 16pt; Nơi nhận 13pt đậm, mục 11pt.";
			case RulePackType.TT68_2023_BQP:
				return "TT 68/2023/TT-BQP (Quân đội): A4 (20-20-30-15mm); Quốc hiệu & Tiêu ngữ 13pt; Số & Ngày 13pt; Nội dung 14pt; Ký ghi quân hàm trước họ tên; Nơi nhận 12pt đậm nghiêng, mục 11pt.";
			case RulePackType.CAND_TT26_BCA:
				return "TT 26/2019/TT-BCA (CAND): A4 (20-20-30-15mm); Quốc hiệu & CQ 12–13pt; Nội dung 13–14pt; Ký ghi cấp bậc trước họ tên; Nơi nhận 12pt đậm nghiêng, mục 11pt.";
			case RulePackType.CONGDOAN_QD933_TLD:
				return "QĐ 933/QĐ-TLĐ (Công đoàn): A4 (20-20-30-15mm); Quốc hiệu & Tiêu ngữ 13pt; Nội dung 13–14pt; Căn cứ đứng; Ký TM. Ban Chấp hành / BTV; Nơi nhận 12pt đậm nghiêng, mục 11pt.";
			default:
				return "Nghị định 30/2020/NĐ-CP: A4 (Trên/Dưới 20–25mm, Trái 30–35mm, Phải 15–20mm); Times New Roman 13–14pt; Quốc hiệu 12–13pt; Tiêu ngữ 13–14pt; Nơi nhận 12pt đậm nghiêng, mục 11pt; Footnote 10–11pt.";
			}
		}

		private static void ClampRoleSize(ComplianceCheckResult result, bool applyFix, RulePackType type, SemanticRole role, string label, float current, Action<float> setter)
		{
			LegalFontSizeRange legalRange = LegalFontSizeStandards.GetLegalRange(type, role);
			if (current < (float)legalRange.Min - 0.01f || current > (float)legalRange.Max + 0.01f)
			{
				float num = legalRange.Clamp((current <= 0f) ? ((float)legalRange.Default) : current);
				result.Adjustments.Add($"{label} ({current:0.##}pt ngoài dải {legalRange.Min}–{legalRange.Max}pt) -> {num:0.##}pt");
				if (applyFix)
				{
					setter(num);
				}
			}
		}

		private static void ClampFloat(ComplianceCheckResult result, bool applyFix, string label, float current, float min, float max, Action<float> setter)
		{
			if (float.IsNaN(current) || float.IsInfinity(current) || current < min - 0.01f || current > max + 0.01f)
			{
				float num = ((float.IsNaN(current) || float.IsInfinity(current)) ? min : Math.Max(min, Math.Min(max, current)));
				result.Adjustments.Add($"{label} ({current:0.##} ngoài [{min:0.##}–{max:0.##}]) -> {num:0.##}");
				if (applyFix)
				{
					setter(num);
				}
			}
		}

		private static void EnforceString(ComplianceCheckResult result, bool applyFix, string label, string current, string expected, Action<string> setter)
		{
			if (!string.Equals((current ?? "").Trim(), expected, StringComparison.Ordinal))
			{
				result.Adjustments.Add(label + " -> '" + expected + "'");
				if (applyFix)
				{
					setter(expected);
				}
			}
		}

		private static void EnforceOneOf(ComplianceCheckResult result, bool applyFix, string label, string current, string[] allowed, string fallback, Action<string> setter)
		{
			string a = (current ?? "").Trim();
			foreach (string text in allowed)
			{
				if (string.Equals(a, text, StringComparison.OrdinalIgnoreCase))
				{
					if (applyFix && !string.Equals(current, text, StringComparison.Ordinal))
					{
						setter(text);
					}
					return;
				}
			}
			result.Adjustments.Add(label + " '" + current + "' -> '" + fallback + "'");
			if (applyFix)
			{
				setter(fallback);
			}
		}

		private static bool IsValidLineSpacing(string value, out string sanitized)
		{
			sanitized = null;
			if (string.IsNullOrWhiteSpace(value))
			{
				return false;
			}
			string text = value.Trim();
			if (string.Equals(text, "Single", StringComparison.OrdinalIgnoreCase))
			{
				sanitized = "Single";
				return true;
			}
			Match match = Regex.Match(text, "^(?:(Exactly)\\s+)?(\\d+(?:[.,]\\d+)?)\\s*(pt|lines?)?$", RegexOptions.IgnoreCase);
			if (!match.Success || !float.TryParse(match.Groups[2].Value.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var result))
			{
				return false;
			}
			if (match.Groups[1].Success || match.Groups[3].Value.Equals("pt", StringComparison.OrdinalIgnoreCase))
			{
				if (result >= 18f && result <= 22f)
				{
					sanitized = "Exactly " + result.ToString("0.##", CultureInfo.InvariantCulture) + "pt";
					return true;
				}
				sanitized = "Exactly " + Math.Max(18f, Math.Min(22f, result)).ToString("0.##", CultureInfo.InvariantCulture) + "pt";
				return false;
			}
			if (result >= 1f && result <= 1.5f)
			{
				sanitized = ((Math.Abs(result - 1f) < 0.01f) ? "Single" : (result.ToString("0.##", CultureInfo.InvariantCulture) + " lines"));
				return true;
			}
			sanitized = Math.Max(1.15f, Math.Min(1.5f, result)).ToString("0.##", CultureInfo.InvariantCulture) + " lines";
			return false;
		}
	}
}
