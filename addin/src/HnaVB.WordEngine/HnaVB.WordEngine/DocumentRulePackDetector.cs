using System;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine
{
	public static class DocumentRulePackDetector
	{
		private static readonly Regex PartyNumberRegex = new Regex("-(?:KH|QĐ|NQ|CT|TB|HD|CV|BC|PA|KL)/(?:ĐU|TW|TU|HU|ĐUCA|CB)\\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

		private static readonly Regex AdminNumberRegex = new Regex("/\\b(?:QĐ|KH|BC|CV|TB|TT|NĐ|CT)-[A-ZĐ0-9-]+\\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

		private static readonly Regex YouthUnionNumberRegex = new Regex("-(?:TWĐTN|UBKTTWĐ|TĐTN|ĐTNK|ĐTNCA|BCSĐ|ĐTN|CĐCS)\\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

		public static DocumentDetectionResult Detect(Document doc)
		{
			if (doc == null)
			{
				return new DocumentDetectionResult
				{
					RulePack = RulePackType.ND30_2020,
					Confidence = 0,
					BadgeText = "Tự động: Hành chính (NĐ 30)",
					Reason = "Tài liệu trống, dùng quy chuẩn mặc định NĐ 30"
				};
			}
			string headerTableText = "";
			string signerTableText = "";
			string topText = "";
			string bottomText = "";
			try
			{
				int num = 0;
				try
				{
					num = doc.Tables.Count;
				}
				catch
				{
				}
				if (num > 0)
				{
					try
					{
						headerTableText = doc.Tables[1].Range.Text ?? "";
					}
					catch
					{
					}
					if (num > 1)
					{
						try
						{
							signerTableText = doc.Tables[num].Range.Text ?? "";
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
				int num2 = 0;
				try
				{
					num2 = doc.Content.End;
				}
				catch
				{
				}
				if (num2 > 0)
				{
					int num3 = Math.Min(num2, 3500);
					object Start = 0;
					object End = num3;
					try
					{
						Range comObj = doc.Range(ref Start, ref End);
						topText = comObj.Text ?? "";
						ComReleaser.Release(ref comObj);
					}
					catch
					{
					}
					if (num2 > 3000)
					{
						object Start2 = Math.Max(0, num2 - 2000);
						object End2 = num2;
						try
						{
							Range comObj2 = doc.Range(ref Start2, ref End2);
							bottomText = comObj2.Text ?? "";
							ComReleaser.Release(ref comObj2);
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
			return DetectFromExtractedText(headerTableText, signerTableText, topText, bottomText);
		}

		public static DocumentDetectionResult DetectFromExtractedText(string headerTableText, string signerTableText, string topText, string bottomText)
		{
			DocumentDetectionResult documentDetectionResult = new DocumentDetectionResult();
			string text = (headerTableText + "\n" + topText).Trim();
			string text2 = (signerTableText + "\n" + bottomText).Trim();
			string text3 = (text + "\n" + text2).Trim();
			if (string.IsNullOrWhiteSpace(text3))
			{
				documentDetectionResult.RulePack = RulePackType.ND30_2020;
				documentDetectionResult.Confidence = 0;
				documentDetectionResult.BadgeText = "Tự động: Hành chính (NĐ 30)";
				documentDetectionResult.Reason = "Không có nội dung nhận diện, áp dụng mặc định NĐ 30";
				return documentDetectionResult;
			}
			string text4 = ConvertToUnsigned(text).ToUpperInvariant();
			string text5 = ConvertToUnsigned(text2).ToUpperInvariant();
			string text6 = ConvertToUnsigned(text3).ToUpperInvariant();
			int num = 0;
			int num2 = 0;
			int num3 = 0;
			int num4 = 0;
			int num5 = 0;
			bool flag = RegexPatterns.PartyHeader.IsMatch(text) || text4.Contains("DANG CONG SAN VIET NAM");
			if (flag)
			{
				num += 150;
				documentDetectionResult.Evidence.Add("Có tiêu đề 'ĐẢNG CỘNG SẢN VIỆT NAM'");
			}
			bool flag2 = text4.Contains("DANG BO") || text4.Contains("DANG UY") || text4.Contains("CHI BO") || text4.Contains("CHI UY") || text4.Contains("TINH UY") || text4.Contains("HUYEN UY") || text4.Contains("THANH UY") || text4.Contains("QUAN UY") || text4.Contains("THI UY") || text4.Contains("BAN CHAP HANH") || text4.Contains("BAN THUONG VU") || text4.Contains("BAN BI THU") || text4.Contains("BO CHINH TRI") || text4.Contains("BAN TO CHUC") || text4.Contains("BAN TUYEN GIAO") || text4.Contains("UY BAN KIEM TRA") || text4.Contains("VAN PHONG TRUNG UONG DANG") || text4.Contains("DOAN CONG TAC");
			if (flag2)
			{
				num += 45;
				documentDetectionResult.Evidence.Add("Có tên cơ quan/tổ chức Đảng");
			}
			bool flag3 = PartyNumberRegex.IsMatch(text) || text4.Contains("-KH/DU") || text4.Contains("-QD/DU") || text4.Contains("-NQ/DU") || text4.Contains("-CT/DU") || text4.Contains("-TB/DU") || text4.Contains("-HD/DU") || text4.Contains("-CV/DU") || text4.Contains("/DUCA") || text4.Contains("/TW") || text4.Contains("/TU") || text4.Contains("/HU") || text4.Contains("/CB");
			if (flag3)
			{
				num += 40;
				documentDetectionResult.Evidence.Add("Ký hiệu số văn bản Đảng (-.../ĐU, /TW, /TU...)");
			}
			bool flag4 = text5.Contains("T/M DANG UY") || text5.Contains("TM. DANG UY") || text5.Contains("T/M CHI BO") || text5.Contains("TM. CHI BO") || text5.Contains("T/M BAN THUONG VU") || text5.Contains("T/M BAN CHAP HANH") || text5.Contains("BI THU") || text5.Contains("PHO BI THU");
			if (flag4)
			{
				num += 50;
				documentDetectionResult.Evidence.Add("Chức vụ người ký Đảng (Bí thư, T/M Đảng uỷ)");
			}
			if (text5.Contains("LUU: DANG BO") || text5.Contains("LUU: CHI BO") || text5.Contains("LUU: DU") || text5.Contains("LUU: CB") || text5.Contains("DANG UY") || text5.Contains("CHI BO"))
			{
				num += 25;
				documentDetectionResult.Evidence.Add("Nơi nhận có Đảng bộ/Chi bộ");
			}
			if (text6.Contains("-QD/TW") || text6.Contains("-NQ/TW") || text6.Contains("-KL/TW") || text6.Contains("BO CHINH TRI") || text6.Contains("BAN BI THU") || text6.Contains("DANG VIEN"))
			{
				num += 20;
			}
			bool flag5 = RegexPatterns.NationalHeader.IsMatch(text) || text4.Contains("CONG HOA XA HOI CHU NGHIA VIET NAM");
			if (flag5)
			{
				num2 += 100;
				documentDetectionResult.Evidence.Add("Có Quốc hiệu 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'");
			}
			if (RegexPatterns.Motto.IsMatch(text) || text4.Contains("DOC LAP - TU DO - HANH PHUC") || text4.Contains("DOC LAP - TU DO"))
			{
				num2 += 60;
				documentDetectionResult.Evidence.Add("Có Tiêu ngữ 'Độc lập - Tự do - Hạnh phúc'");
			}
			if ((text4.Contains("UY BAN NHAN DAN") || text4.Contains("UBND") || text4.Contains("HOI DONG NHAN DAN") || text4.Contains("HDND") || text4.Contains("CHINH PHU") || text4.Contains("THU TUONG") || text4.Contains("SO ") || text4.Contains("CUC ") || text4.Contains("CHI CUC ") || text4.Contains("PHONG ") || (Regex.IsMatch(text4, "\\bBO\\s+") && !text4.Contains("DANG BO") && !text4.Contains("CHI BO") && !text4.Contains("BO CHINH TRI"))) && !flag2)
			{
				num2 += 45;
				documentDetectionResult.Evidence.Add("Có cơ quan hành chính Nhà nước");
			}
			if ((AdminNumberRegex.IsMatch(text) || text4.Contains("/QD-UBND") || text4.Contains("/KH-UBND") || text4.Contains("/UBND-") || text4.Contains("/STTTT-") || text4.Contains("/BC-") || text4.Contains("/CV-") || text4.Contains("/TB-")) && !flag3)
			{
				num2 += 35;
				documentDetectionResult.Evidence.Add("Ký hiệu số văn bản hành chính (/...)");
			}
			if ((text5.Contains("TM. UY BAN NHAN DAN") || text5.Contains("CHỦ TỊCH") || text5.Contains("CHU TICH") || text5.Contains("GIAM DOC") || text5.Contains("TRUONG PHONG") || text5.Contains("BO TRUONG") || text5.Contains("THU TRUONG") || text5.Contains("TL. CHU TICH") || text5.Contains("TUQ. CHU TICH")) && !flag4)
			{
				num2 += 40;
				documentDetectionResult.Evidence.Add("Chức vụ người ký hành chính (Chủ tịch, Giám đốc)");
			}
			if (text5.Contains("LUU: VT") || text5.Contains("LUU: VAN THU"))
			{
				num2 += 25;
				documentDetectionResult.Evidence.Add("Nơi nhận 'Lưu: VT'");
			}
			if (text4.Contains("DOAN TNCS HO CHI MINH") || text4.Contains("DOAN THANH NIEN") || YouthUnionNumberRegex.IsMatch(text))
			{
				num3 += 110;
			}
			if (text4.Contains("TONG LIEN DOAN LAO DONG") || text4.Contains("LIEN DOAN LAO DONG") || text4.Contains("CONG DOAN CO SO") || text4.Contains("CDCS"))
			{
				num4 += 110;
			}
			if ((text4.Contains("BO QUOC PHONG") || text4.Contains("BO TONG THAM MUU") || text4.Contains("QUAN KHU") || text4.Contains("BCHQS")) && !flag)
			{
				num5 += 110;
			}
			if (flag)
			{
				documentDetectionResult.RulePack = RulePackType.HD05_VPTW;
				documentDetectionResult.Confidence = 100;
				documentDetectionResult.IsConfident = true;
				documentDetectionResult.BadgeText = "Tự động: Văn bản Đảng (HD 05)";
				documentDetectionResult.Reason = "Phát hiện tiêu đề 'ĐẢNG CỘNG SẢN VIỆT NAM' và cơ cấu tổ chức Đảng";
				return documentDetectionResult;
			}
			if (num3 > 100 && !flag5 && !flag)
			{
				documentDetectionResult.RulePack = RulePackType.HD29_TWDTN;
				documentDetectionResult.Confidence = 95;
				documentDetectionResult.IsConfident = true;
				documentDetectionResult.BadgeText = "Tự động: Đoàn TNCS (HD 29)";
				documentDetectionResult.Reason = "Phát hiện cơ quan và ký hiệu văn bản Đoàn TNCS Hồ Chí Minh";
				return documentDetectionResult;
			}
			if (num4 > 100 && !flag5 && !flag)
			{
				documentDetectionResult.RulePack = RulePackType.CONGDOAN_QD933_TLD;
				documentDetectionResult.Confidence = 95;
				documentDetectionResult.IsConfident = true;
				documentDetectionResult.BadgeText = "Tự động: Công đoàn (QĐ 933)";
				documentDetectionResult.Reason = "Phát hiện cơ quan Tổng Liên đoàn Lao động / Công đoàn";
				return documentDetectionResult;
			}
			if (num5 > 100)
			{
				documentDetectionResult.RulePack = RulePackType.TT68_2023_BQP;
				documentDetectionResult.Confidence = 90;
				documentDetectionResult.IsConfident = true;
				documentDetectionResult.BadgeText = "Tự động: Quân đội (TT 68/BQP)";
				documentDetectionResult.Reason = "Phát hiện cơ quan Quân sự / Bộ Quốc phòng";
				return documentDetectionResult;
			}
			if (num > num2 && num >= 40)
			{
				documentDetectionResult.RulePack = RulePackType.HD05_VPTW;
				documentDetectionResult.Confidence = Math.Min(98, 60 + num / 3);
				documentDetectionResult.IsConfident = true;
				documentDetectionResult.BadgeText = "Tự động: Văn bản Đảng (HD 05)";
				documentDetectionResult.Reason = "Phát hiện dấu hiệu thể thức Đảng: " + string.Join(", ", documentDetectionResult.Evidence);
				return documentDetectionResult;
			}
			documentDetectionResult.RulePack = RulePackType.ND30_2020;
			documentDetectionResult.Confidence = ((num2 > 0) ? Math.Min(98, 60 + num2 / 3) : 50);
			documentDetectionResult.IsConfident = num2 >= 40;
			documentDetectionResult.BadgeText = "Tự động: Hành chính (NĐ 30)";
			documentDetectionResult.Reason = ((documentDetectionResult.Evidence.Count > 0) ? ("Phát hiện thể thức Hành chính: " + string.Join(", ", documentDetectionResult.Evidence)) : "Thể thức văn bản hành chính theo Nghị định 30/2020/NĐ-CP");
			return documentDetectionResult;
		}

		public static string ConvertToUnsigned(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return "";
			}
			string pattern = "\\p{IsCombiningDiacriticalMarks}+";
			return Regex.Replace(text.Normalize(NormalizationForm.FormD), pattern, string.Empty).Replace('đ', 'd').Replace('Đ', 'D');
		}
	}
}
