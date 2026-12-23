using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using HnaVB.Core.Rules;
using HnaVB.Core.Serialization;
using HnaVB.WordEngine.Formatters;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine.Builders
{
	public static class HeaderRebuilder
	{
		private static string ConvertToUnsigned(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return "";
			}
			string pattern = "\\p{IsCombiningDiacriticalMarks}+";
			return Regex.Replace(text.Normalize(NormalizationForm.FormD), pattern, string.Empty).Replace('đ', 'd').Replace('Đ', 'D');
		}

		private static readonly Regex HeaderDateWords = new Regex("\\bNGAY\\b[^A-Z]{0,20}\\bTHANG\\b[^A-Z]{0,20}\\bNAM\\b[^A-Z\\r\\n\\v\\a]*(?=[\\r\\n\\v\\a]|$)");

		/// <summary>Dòng địa danh, ngày tháng của khối tiêu đề («…, ngày 20 tháng 4 năm 2026», «ngày … tháng … năm 20…»): chữ không dấu.
		/// Trích yếu hay câu văn chỉ nhắc tới ngày, năm («V/v hưởng ứng Ngày Pháp luật Việt Nam năm 2026», «… kế hoạch năm 2026, báo cáo
		/// trước ngày 30/4/2026») thì không phải – trước đây bị lấy làm ngày tháng, câu văn dưới khối tiêu đề còn bị xoá.</summary>
		public static bool IsHeaderDateText(string unsigned)
		{
			string text = (unsigned ?? "").ToUpperInvariant().TrimStart();
			return !text.StartsWith("V/V") && HeaderDateWords.IsMatch(text);
		}

		public static bool IsDocumentTitle(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			string text2 = ConvertToUnsigned(text).Trim().ToUpperInvariant();
			if (!(text2 == "QUYET DINH") && !text2.StartsWith("QUYET DINH ") && !text2.StartsWith("QUYET DINH:") && !(text2 == "NGHI QUYET") && !text2.StartsWith("NGHI QUYET ") && !text2.StartsWith("NGHI QUYET:") && !(text2 == "TO TRINH") && !text2.StartsWith("TO TRINH ") && !text2.StartsWith("TO TRINH:") && !(text2 == "KE HOACH") && !text2.StartsWith("KE HOACH ") && !text2.StartsWith("KE HOACH:") && !(text2 == "BAO CAO") && !text2.StartsWith("BAO CAO ") && !text2.StartsWith("BAO CAO:") && !(text2 == "THONG BAO") && !text2.StartsWith("THONG BAO ") && !text2.StartsWith("THONG BAO:") && !(text2 == "CHI THI") && !text2.StartsWith("CHI THI ") && !text2.StartsWith("CHI THI:") && !(text2 == "QUY DINH") && !text2.StartsWith("QUY DINH ") && !text2.StartsWith("QUY DINH:") && !(text2 == "HUONG DAN") && !text2.StartsWith("HUONG DAN ") && !text2.StartsWith("HUONG DAN:") && !(text2 == "CONG DIEN") && !text2.StartsWith("CONG DIEN ") && !(text2 == "GIAY MOI") && !text2.StartsWith("GIAY MOI ") && !(text2 == "BIEN BAN") && !text2.StartsWith("BIEN BAN ") && !(text2 == "GIAY GIOI THIEU") && !text2.StartsWith("GIAY GIOI THIEU ") && !(text2 == "GIAY DI DUONG") && !text2.StartsWith("GIAY DI DUONG ") && !(text2 == "GIAY XAC NHAN") && !text2.StartsWith("GIAY XAC NHAN ") && !(text2 == "GIAY NGHIEP PHAP") && !text2.StartsWith("GIAY NGHI PHEP") && !(text2 == "DON") && !text2.StartsWith("DON ") && !text2.StartsWith("DON:") && !(text2 == "BAN DANG KY") && !text2.StartsWith("BAN DANG KY ") && !text2.StartsWith("BAN DANG KY:") && !(text2 == "BAN CAM KET") && !text2.StartsWith("BAN CAM KET ") && !text2.StartsWith("BAN CAM KET:") && !(text2 == "BAN KIEM DIEM") && !text2.StartsWith("BAN KIEM DIEM ") && !text2.StartsWith("BAN KIEM DIEM:") && !(text2 == "BAN TU KIEM DIEM") && !text2.StartsWith("BAN TU KIEM DIEM ") && !text2.StartsWith("BAN TU KIEM DIEM:") && !(text2 == "BAN TU NHAN XET") && !text2.StartsWith("BAN TU NHAN XET ") && !(text2 == "BAN TUONG TRINH") && !text2.StartsWith("BAN TUONG TRINH ") && !(text2 == "BAN GHI NHO") && !text2.StartsWith("BAN GHI NHO ") && !(text2 == "BAN THOA THUAN") && !text2.StartsWith("BAN THOA THUAN ") && !(text2 == "BAN KHAI") && !text2.StartsWith("BAN KHAI ") && !(text2 == "CHUONG TRINH") && !text2.StartsWith("CHUONG TRINH ") && !text2.StartsWith("CHUONG TRINH:") && !(text2 == "DE AN") && !text2.StartsWith("DE AN ") && !text2.StartsWith("DE AN:") && !(text2 == "DU AN") && !text2.StartsWith("DU AN ") && !text2.StartsWith("DU AN:") && !(text2 == "PHUONG AN") && !text2.StartsWith("PHUONG AN ") && !text2.StartsWith("PHUONG AN:") && !(text2 == "QUY CHE") && !text2.StartsWith("QUY CHE ") && !text2.StartsWith("QUY CHE:") && !(text2 == "THONG CAO") && !text2.StartsWith("THONG CAO ") && !(text2 == "PHIEU DANH GIA") && !text2.StartsWith("PHIEU DANH GIA ") && !(text2 == "PHIEU TRINH") && !text2.StartsWith("PHIEU TRINH ") && !(text2 == "PHIEU XIN Y KIEN") && !text2.StartsWith("PHIEU XIN Y KIEN "))
			{
				return text2.StartsWith("GIAY UY QUYEN");
			}
			return true;
		}

		/// <summary>Tên cơ quan cấp trên và tên đơn vị gõ chung một đoạn ở đầu văn bản («… VIỆT NAM - CHI NHÁNH …»): tách thành các đoạn riêng.</summary>
		public static void SplitOneLineAgency(Document doc, RulePackConfig config)
		{
			try
			{
				for (int i = 1; i <= Math.Min(doc.Paragraphs.Count, 4); i++)
				{
					Range range = doc.Paragraphs[i].Range;
					string text = (range.Text ?? "").TrimEnd('\r');
					if (text.Trim().Length == 0 || text.Length > 160 || text.IndexOfAny(new[] { '\t', '\v', '\a', '\u0001' }) >= 0 || range.Tables.Count > 0)
					{
						continue;
					}
					List<string> lines = new List<string> { text.Trim() };
					int upper = HnaVB.Core.Serialization.KieuBridge.BreakAgency(ref lines, config);
					if (upper > 0 && lines.Count > upper)
					{
						range.End--;
						range.Text = string.Join("\r", lines);
						return;
					}
				}
			}
			catch
			{
			}
		}

		public static bool IsDocNumberLine(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			string text2 = text.Trim();
			string text3 = text2.ToLowerInvariant();
			if (text3.StartsWith("sở ") || text3.StartsWith("sở:") || text3.StartsWith("sở-") || text3.StartsWith("sở -") || text3.StartsWith("văn phòng") || text3.StartsWith("chi nhánh") || text3.StartsWith("ban ") || text3.StartsWith("ủy ban"))
			{
				return false;
			}
			if (text3.StartsWith("số:") || text3.StartsWith("số :") || text3.StartsWith("số.") || text3.StartsWith("so:") || text3.StartsWith("so :"))
			{
				return true;
			}
			string text4 = ConvertToUnsigned(text2).ToUpperInvariant();
			if (text4.StartsWith("SO:") || text4.StartsWith("SO: ") || text4.StartsWith("SO. ") || text4.StartsWith("SO :"))
			{
				return true;
			}
			if (text4.StartsWith("SO ") && (text4.StartsWith("SO /") || text4.StartsWith("SO -") || Regex.IsMatch(text4, "^SO\\s+(\\d+|[A-Z]+)?[\\/\\-]")))
			{
				return true;
			}
			return false;
		}

		public static bool IsMottoLine(string text)
		{
			if (string.IsNullOrWhiteSpace(text))
			{
				return false;
			}
			string text2 = Regex.Replace(ConvertToUnsigned(text).ToUpperInvariant().Replace('–', '-').Replace('—', '-')
				.Replace('―', '-')
				.Replace('─', '-'), "\\s+", " ").Trim();
			if (text2.Contains("DOC LAP"))
			{
				if (!text2.Contains("TU DO"))
				{
					return text2.Contains("HANH PHUC");
				}
				return true;
			}
			return false;
		}

		public static bool IsSeparatorLine(string text)
		{
			if (string.IsNullOrWhiteSpace(text))
			{
				return false;
			}
			string text2 = text.Replace("\r", "").Replace("\n", "").Replace("\a", "")
				.Trim();
			if (text2.Length == 0)
			{
				return false;
			}
			switch (text2)
			{
			case "—":
			case "―":
			case "─":
				return true;
			default:
				if (text2.Length < 2)
				{
					return false;
				}
				if (text2.Replace("-", "").Replace("_", "").Replace("=", "")
					.Replace("*", "")
					.Replace("–", "")
					.Replace("—", "")
					.Replace("―", "")
					.Replace("─", "")
					.Replace("~", "")
					.Replace(".", "")
					.Replace("…", "")
					.Replace("\u00a0", "")
					.Replace(" ", "")
					.Length > 0)
				{
					return false;
				}
				if ((text2.Contains(".") || text2.Contains("…")) && text2.Replace(".", "").Replace("…", "").Replace(" ", "")
					.Length == 0 && text2.Length < 3)
				{
					return false;
				}
				return true;
			}
		}

		internal static bool IsSeparatorOrUnderlineParagraph(Paragraph p)
		{
			if (p == null)
			{
				return false;
			}
			string text = "";
			try
			{
				text = (p.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim();
			}
			catch
			{
				return false;
			}
			if (IsSeparatorLine(text))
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
			if (string.IsNullOrWhiteSpace(text))
			{
				try
				{
					if (p.Range.Font.Underline != WdUnderline.wdUnderlineNone)
					{
						return true;
					}
				}
				catch
				{
				}
				try
				{
					if (p.Borders[WdBorderType.wdBorderBottom].LineStyle != WdLineStyle.wdLineStyleNone || p.Borders[WdBorderType.wdBorderTop].LineStyle != WdLineStyle.wdLineStyleNone)
					{
						return true;
					}
				}
				catch
				{
				}
			}
			return false;
		}

		public static bool IsAsteriskLine(string text)
		{
			return RulePackTraits.IsAsteriskSeparator(text);
		}

		public static bool ContainsOrganizationTitle(string unsignedUpper)
		{
			if (string.IsNullOrEmpty(unsignedUpper))
			{
				return false;
			}
			if (!unsignedUpper.Contains("DANG CONG SAN") && !unsignedUpper.Contains("DOAN TNCS HO CHI MINH"))
			{
				return unsignedUpper.Contains("DOAN THANH NIEN CONG SAN HO CHI MINH");
			}
			return true;
		}

		public static string EmptyNumberPlaceholder(RulePackType rulePack)
		{
			if (RulePackTraits.IsYouthUnion(rulePack))
			{
				return "Số:     -...";
			}
			if (RulePackTraits.IsParty(rulePack))
			{
				return "Số     -...";
			}
			return "Số:      /...";
		}

		public static bool StartsWithSubordinateAgencyKeyword(string text)
		{
			if (string.IsNullOrWhiteSpace(text))
			{
				return false;
			}
			return Regex.IsMatch(ConvertToUnsigned(text.Trim()).ToUpperInvariant(), "^(PHONG|BAN|CHI CUC|TRUNG TAM|DOI|VAN PHONG|THANH TRA|KHOA|VIEN|BENH VIEN|TRAM|CHI BO|DOAN CO SO|LIEN DOI)\\b");
		}

		public static List<string> SplitCompoundAgencyLine(string input)
		{
			List<string> list = new List<string>();
			if (string.IsNullOrWhiteSpace(input))
			{
				return list;
			}
			char[] separator = new char[4] { '\r', '\n', '\v', '\t' };
			string[] array = input.Split(separator, StringSplitOptions.RemoveEmptyEntries);
			List<string> list2 = new List<string>();
			string[] array2 = array;
			for (int i = 0; i < array2.Length; i++)
			{
				string[] array3 = Regex.Split(array2[i], "\\s{2,}");
				for (int j = 0; j < array3.Length; j++)
				{
					string text = array3[j].Trim();
					if (text.Length > 0)
					{
						list2.Add(text);
					}
				}
			}
			foreach (string item in list2)
			{
				string text2 = ConvertToUnsigned(item).Trim().ToUpperInvariant();
				Match match = Regex.Match(text2, "^(CONG AN|BO |SO |UBND|UY BAN|HDND|HOI DONG|TINH UY|THANH UY|HUYEN UY|QUAN UY|THI UY|DANG BO|DANG UY|CUC |TONG CONG TY|CONG TY|TRUONG |HOC VIEN)\\b.*?\\s+(PHONG|BAN|CHI CUC|TRUNG TAM|DOI|VAN PHONG|THANH TRA|KHOA|VIEN|BENH VIEN|TRAM|CHI BO|DOAN CO SO|LIEN DOI)\\b");
				if (match.Success)
				{
					string value = match.Groups[2].Value;
					int num = text2.IndexOf(" " + value, StringComparison.Ordinal);
					if (num > 3 && num + 1 + value.Length <= item.Length)
					{
						string text3 = item.Substring(0, num).Trim();
						string text4 = item.Substring(num + 1).Trim();
						bool flag = Regex.IsMatch(ConvertToUnsigned(text3).Trim().ToUpperInvariant(), "^(?:DANG UY|DANG UY CO SO|DANG BO|DANG BO CO SO|DANG BO BO PHAN|CHI UY|CHI BO|CHI BO CO SO|BAN THUONG VU|BTV|BCH|BCH DANG BO|BAN CHAP HANH|BAN CHAP HANH DANG BO)$");
						if (text3.Length >= 4 && text4.Length >= 4 && !flag)
						{
							list.Add(text3);
							list.Add(text4);
							continue;
						}
					}
				}
				list.Add(item);
			}
			return list;
		}

		public static bool IsSingleAgencySplitInTwo(string lineA, string lineB)
		{
			if (string.IsNullOrWhiteSpace(lineA) || string.IsNullOrWhiteSpace(lineB))
			{
				return false;
			}
			if (StartsWithSubordinateAgencyKeyword(lineB))
			{
				return false;
			}
			string text = ConvertToUnsigned(lineA).Trim().ToUpperInvariant();
			string text2 = ConvertToUnsigned(lineB).Trim().ToUpperInvariant();
			if (text2.StartsWith("VA ") || text2.StartsWith("& ") || text2.StartsWith("- ") || text2.StartsWith("— "))
			{
				return true;
			}
			if (text.EndsWith(" TINH") || text.EndsWith(" THANH PHO") || text.EndsWith(" TP") || text.EndsWith(" TP.") || text.EndsWith(" HUYEN") || text.EndsWith(" QUAN") || text.EndsWith(" THI XA") || text.EndsWith(" TX") || text.EndsWith(" TX.") || text.EndsWith(" XA") || text.EndsWith(" PHUONG") || text.EndsWith(" THI TRAN") || text.EndsWith(" TT") || text.EndsWith(" TT.") || text.EndsWith(" VA") || text.EndsWith(" &") || text.EndsWith(" -"))
			{
				if (StartsWithAgencyKeyword(lineB))
				{
					return false;
				}
				return true;
			}
			if (lineA.Trim().EndsWith(",") || lineA.Trim().EndsWith(";") || lineA.Trim().EndsWith(" -") || lineA.Trim().EndsWith("-"))
			{
				return true;
			}
			if (text2.StartsWith("TRUYEN HINH") || text2.StartsWith("PHAT THANH") || text2.StartsWith("THONG TAN") || text2.StartsWith("BAO CHI"))
			{
				return true;
			}
			bool flag = text2.StartsWith("XA ") || text2.StartsWith("XA.") || text2.StartsWith("XA:") || text2.StartsWith("PHUONG ") || text2.StartsWith("PHUONG.") || text2.StartsWith("THI TRAN ") || text2.StartsWith("TT ") || text2.StartsWith("TT.") || text2.StartsWith("HUYEN ") || text2.StartsWith("QUAN ") || text2.StartsWith("THI XA ") || text2.StartsWith("TX ") || text2.StartsWith("TX.") || text2.StartsWith("TINH ") || text2.StartsWith("THANH PHO ") || text2.StartsWith("TP ") || text2.StartsWith("TP.") || text2.StartsWith("KHU VUC ") || text2.StartsWith("CO SO ") || text2.StartsWith("DOANH NGHIEP ") || text2.StartsWith("CONG TY ") || text2.StartsWith("CHI NHANH ") || text2.StartsWith("...") || text2.StartsWith("......") || text2.Contains(".....");
			int num;
			switch (text)
			{
			default:
				if (!text.StartsWith("BAN CHI HUY") && !text.StartsWith("UY BAN"))
				{
					num = (text.StartsWith("HOI DONG") ? 1 : 0);
					break;
				}
				goto case "BAN CHQS";
			case "BAN CHQS":
			case "BCH BDBP":
			case "HOC VIEN":
			case "PHONG TN&MT":
			case "TRUONG THPT":
			case "BCH QUAN SU":
			case "TRUONG THCS":
			case "PHONG GD&DT":
			case "PHONG TC-KH":
			case "BO CHQS":
			case "CONG AN":
			case "DANG UY":
			case "UY BAN NHAN DAN":
			case "TRUONG TIEU HOC":
			case "TRUONG CAO DANG":
			case "LIEN DOI TRUONG":
			case "BDBP":
			case "HDND":
			case "UBND":
			case "CHI BO":
			case "TRUONG":
			case "CHI UY":
			case "TRUNG TAM Y TE":
			case "TRUONG DAI HOC":
			case "TRUONG MAM NON":
			case "LIEN DOI TRUONG THCS":
			case "LIEN DOI TRUONG THPT":
			case "BENH VIEN":
			case "TRAM Y TE":
			case "PHONG TAI CHINH - KE HOACH":
			case "PHONG VAN HOA VA THONG TIN":
			case "PHONG KINH TE":
			case "PHONG TU PHAP":
			case "BAN CHI HUY QUAN SU":
			case "BCHQS":
			case "BO CHI HUY QUAN SU":
			case "HOI DONG NHAN DAN":
			case "BO CHI HUY BIEN PHONG":
			case "LIEN DOI TRUONG TIEU HOC":
			case "TRUONG TRUNG CAP":
			case "PHONG GIAO DUC VA DAO TAO":
			case "PHONG TAI NGUYEN VA MOI TRUONG":
			case "PHONG NOI VU":
			case "PHONG LAO DONG - THUONG BINH VA XA HOI":
			case "PHONG Y TE":
				num = 1;
				break;
			}
			bool flag2 = (byte)num != 0;
			Match match = RegexPatterns.YouthUnionAgency.Match(lineB.Trim());
			if (match.Success && match.Index == 0)
			{
				return false;
			}
			if (flag)
			{
				return true;
			}
			if (flag2 && !ContainsLocality(text))
			{
				return true;
			}
			return false;
		}

		private static bool ContainsLocality(string uText)
		{
			if (string.IsNullOrEmpty(uText))
			{
				return false;
			}
			if (!uText.Contains("TINH ") && !uText.Contains("THANH PHO ") && !uText.Contains("TP.") && !uText.Contains("TP ") && !uText.Contains("HUYEN ") && !uText.Contains("QUAN ") && !uText.Contains("THI XA ") && !uText.Contains("TX ") && !uText.Contains("XA ") && !uText.Contains("PHUONG ") && !uText.Contains("THI TRAN ") && !uText.Contains("TT."))
			{
				return uText.Contains("...");
			}
			return true;
		}

		public static bool StartsWithAgencyKeyword(string text)
		{
			if (string.IsNullOrWhiteSpace(text))
			{
				return false;
			}
			return Regex.IsMatch(ConvertToUnsigned(text.Trim()).ToUpperInvariant(), "^(UBND|UY BAN|HDND|HOI DONG|BO |SO |PHONG |BAN |CUC |CHI CUC|TRUNG TAM|VAN PHONG|TRUONG |HOC VIEN|VIEN |BENH VIEN|TRAM |CONG AN|DANG UY|TINH UY|THANH UY|HUYEN UY|QUAN UY|THI UY|CHI BO|CHI UY|BCH |DOAN |TINH DOAN|THANH DOAN|HUYEN DOAN|LIEN DOAN|CONG DOAN|HOI |DOI |HAT |KHO BAC|BAO HIEM|NGAN HANG|TONG CONG TY|CONG TY|CHI NHANH)\\b");
		}

		public static List<string> ConsolidateAgencyLinesToTwo(List<string> lines)
		{
			if (lines == null || lines.Count == 0)
			{
				return lines ?? new List<string>();
			}
			List<string> list = new List<string>();
			foreach (string line in lines)
			{
				List<string> list2 = SplitCompoundAgencyLine(line);
				if (list2 != null && list2.Count > 0)
				{
					list.AddRange(list2);
					continue;
				}
				string text = Regex.Replace((line ?? "").Replace("\r", " ").Replace("\n", " ").Replace("\v", " "), "\\s{2,}", " ").Trim();
				if (text.Length > 0)
				{
					list.Add(text);
				}
			}
			if (list.Count <= 1)
			{
				return list;
			}
			List<string> list3 = list;
			if (list3.Count == 2)
			{
				if (IsSingleAgencySplitInTwo(list3[0], list3[1]) && list3[0].Length + list3[1].Length + 1 <= 32)
				{
					return new List<string> { list3[0] + " " + list3[1] };
				}
				return list3;
			}
			if (list3.Count == 3 || list3.Count == 4)
			{
				return list3;
			}
			if (list3.Count >= 5)
			{
				if (!StartsWithAgencyKeyword(list3[list3.Count - 1]) || IsSingleAgencySplitInTwo(list3[list3.Count - 2], list3[list3.Count - 1]))
				{
					string item = list3[list3.Count - 2] + " " + list3[list3.Count - 1];
					string item2 = string.Join(" ", list3.GetRange(0, list3.Count - 2).ToArray());
					return new List<string> { item2, item };
				}
				string item3 = list3[list3.Count - 1];
				string item4 = string.Join(" ", list3.GetRange(0, list3.Count - 1).ToArray());
				return new List<string> { item4, item3 };
			}
			return list3;
		}

		public static HashSet<int> IdentifyIssuingAgencyParaIndices(Cell c1, List<int> agencyIndices, List<bool> originalBoldFlags = null)
		{
			HashSet<int> hashSet = new HashSet<int>();
			if (agencyIndices == null || agencyIndices.Count == 0)
			{
				return hashSet;
			}
			if (agencyIndices.Count == 1)
			{
				hashSet.Add(agencyIndices[0]);
				return hashSet;
			}
			if (originalBoldFlags != null && originalBoldFlags.Count == agencyIndices.Count)
			{
				bool flag = false;
				bool flag2 = false;
				for (int i = 0; i < originalBoldFlags.Count; i++)
				{
					if (originalBoldFlags[i])
					{
						flag = true;
					}
					else
					{
						flag2 = true;
					}
				}
				if (flag && flag2 && originalBoldFlags[originalBoldFlags.Count - 1])
				{
					for (int j = 0; j < originalBoldFlags.Count; j++)
					{
						if (originalBoldFlags[j])
						{
							hashSet.Add(agencyIndices[j]);
						}
					}
					return hashSet;
				}
				if (flag && !flag2 && originalBoldFlags.Count >= 2 && originalBoldFlags.Count <= 4)
				{
					for (int k = 0; k < originalBoldFlags.Count; k++)
					{
						hashSet.Add(agencyIndices[k]);
					}
					return hashSet;
				}
			}
			List<string> list = new List<string>();
			for (int l = 0; l < agencyIndices.Count; l++)
			{
				list.Add((c1.Range.Paragraphs[agencyIndices[l]].Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim());
			}
			if (agencyIndices.Count == 2)
			{
				if (IsSingleAgencySplitInTwo(list[0], list[1]))
				{
					hashSet.Add(agencyIndices[0]);
					hashSet.Add(agencyIndices[1]);
				}
				else
				{
					hashSet.Add(agencyIndices[1]);
				}
				return hashSet;
			}
			if (agencyIndices.Count == 3)
			{
				if (IsSingleAgencySplitInTwo(list[0], list[1]))
				{
					hashSet.Add(agencyIndices[2]);
					return hashSet;
				}
				if (!StartsWithAgencyKeyword(list[2]) || IsSingleAgencySplitInTwo(list[1], list[2]))
				{
					hashSet.Add(agencyIndices[1]);
					hashSet.Add(agencyIndices[2]);
					return hashSet;
				}
				hashSet.Add(agencyIndices[2]);
				return hashSet;
			}
			if (agencyIndices.Count == 4)
			{
				if (IsSingleAgencySplitInTwo(list[0], list[1]))
				{
					if (!StartsWithAgencyKeyword(list[3]) || IsSingleAgencySplitInTwo(list[2], list[3]))
					{
						hashSet.Add(agencyIndices[2]);
						hashSet.Add(agencyIndices[3]);
						return hashSet;
					}
					hashSet.Add(agencyIndices[3]);
					return hashSet;
				}
				if (!StartsWithAgencyKeyword(list[3]) || IsSingleAgencySplitInTwo(list[2], list[3]))
				{
					if (!StartsWithAgencyKeyword(list[2]))
					{
						hashSet.Add(agencyIndices[1]);
						hashSet.Add(agencyIndices[2]);
						hashSet.Add(agencyIndices[3]);
						return hashSet;
					}
					hashSet.Add(agencyIndices[2]);
					hashSet.Add(agencyIndices[3]);
					return hashSet;
				}
				hashSet.Add(agencyIndices[3]);
				return hashSet;
			}
			string lineA = list[agencyIndices.Count - 2];
			string lineB = list[agencyIndices.Count - 1];
			if (IsSingleAgencySplitInTwo(lineA, lineB))
			{
				hashSet.Add(agencyIndices[agencyIndices.Count - 2]);
				hashSet.Add(agencyIndices[agencyIndices.Count - 1]);
				return hashSet;
			}
			hashSet.Add(agencyIndices[agencyIndices.Count - 1]);
			return hashSet;
		}

		public static string NormalizeDocNumber(string rawNum, RulePackType rulePack)
		{
			if (RulePackTraits.IsYouthUnion(rulePack))
			{
				Match match = Regex.Match((rawNum ?? "").Trim(), "^(?:S[ốoÔôỐ]\\s*[:.]?\\s*)?(\\d{0,4})\\s*/\\s*([A-ZĐ]{1,6})\\s*$", RegexOptions.IgnoreCase);
				if (match.Success)
				{
					string text = match.Groups[1].Value;
					if (text.Length == 1)
					{
						text = "0" + text;
					}
					return "Số: " + ((text.Length == 0) ? "     " : text) + "/" + match.Groups[2].Value.ToUpperInvariant();
				}
				string text2 = NormalizeDocNumber(rawNum, RulePackType.HD05_VPTW);
				if (string.IsNullOrEmpty(text2))
				{
					return text2;
				}
				if (text2.StartsWith("Số "))
				{
					return "Số: " + text2.Substring(3);
				}
				return text2;
			}
			string text3 = (rawNum ?? "").Trim();
			bool flag = rulePack == RulePackType.HD05_VPTW;
			if (string.IsNullOrEmpty(text3))
			{
				return "";
			}
			string text4 = (flag ? "Số " : "Số: ");
			string text5 = null;
			Match match2 = Regex.Match(text3, "^(?i)\\s*S[oôóốòồỏổõỗọộ]\\s*[:.]?(\\x20{2,})");
			if (match2.Success)
			{
				text5 = match2.Groups[1].Value;
			}
			string text6 = text3;
			string text7 = ConvertToUnsigned(text6).ToUpperInvariant();
			if (text7.StartsWith("SO: ") || text7.StartsWith("SO. ") || text7.StartsWith("SO : "))
			{
				text6 = text6.Substring(4).TrimStart();
			}
			else if (text7.StartsWith("SO:") || text7.StartsWith("SO "))
			{
				text6 = text6.Substring(3).TrimStart();
			}
			if (text5 == null)
			{
				while (text6.Contains("  "))
				{
					text6 = text6.Replace("  ", " ");
				}
			}
			text6 = Regex.Replace(text6, "(\\d)\\s+/\\s*", "$1/");
			if (flag)
			{
				string text8 = text6.TrimStart();
				if (text8.StartsWith("/") || text8.StartsWith("-"))
				{
					string text9 = text8.TrimStart('/', '-', ' ').Trim();
					if (text9.Contains("-") && !text9.Contains("/"))
					{
						int num = text9.IndexOf('-');
						text9 = text9.Substring(0, num) + "/" + text9.Substring(num + 1);
					}
					if (string.IsNullOrEmpty(text9))
					{
						text9 = "...";
					}
					return "Số     -" + text9;
				}
				int num2 = text6.IndexOf('-');
				int num3 = text6.IndexOf('/');
				int num4 = -1;
				if (num2 >= 0 && num3 >= 0)
				{
					num4 = Math.Min(num2, num3);
				}
				else if (num2 >= 0)
				{
					num4 = num2;
				}
				else if (num3 >= 0)
				{
					num4 = num3;
				}
				if (num4 > 0)
				{
					string text10 = text6.Substring(0, num4).Trim();
					string text11 = text6.Substring(num4 + 1).Trim();
					if (text11.Contains("-") && !text11.Contains("/"))
					{
						int num5 = text11.IndexOf('-');
						text11 = text11.Substring(0, num5) + "/" + text11.Substring(num5 + 1);
					}
					if (string.IsNullOrEmpty(text11))
					{
						text11 = "...";
					}
					if (int.TryParse(text10, out var result) && result >= 1 && result <= 9 && text10.Length == 1)
					{
						text10 = "0" + result;
					}
					if (string.IsNullOrEmpty(text10) || text10 == "..." || !Regex.IsMatch(text10, "\\d"))
					{
						return "Số     -" + text11;
					}
					return "Số " + text10 + "-" + text11;
				}
				if (int.TryParse(text6, out var result2) && result2 >= 1 && result2 <= 9 && text6.Length == 1)
				{
					text6 = "0" + result2;
				}
				if (string.IsNullOrEmpty(text6) || text6 == "...")
				{
					return "Số     -...";
				}
				if (Regex.IsMatch(text6, "^\\d+$"))
				{
					return "Số " + text6 + "-...";
				}
				return "Số     -" + text6.TrimStart('/', '-', ' ');
			}
			string text12 = text6.TrimStart();
			if (text12.StartsWith("/") || text12.StartsWith("-"))
			{
				string text13 = text12.TrimStart('/', '-', ' ').Trim();
				return text4 + (text5 ?? "      ") + "/" + text13;
			}
			int num6 = text6.IndexOf('/');
			if (num6 > 0)
			{
				string text14 = text6.Substring(0, num6);
				string text15 = text6.Substring(num6 + 1).Trim();
				text14 = ((!string.IsNullOrWhiteSpace(text14)) ? text14.Trim() : (text5 ?? ((text14.Length >= 2) ? text14 : "      ")));
				if (string.IsNullOrEmpty(text15))
				{
					text15 = "...";
				}
				return text4 + text14 + "/" + text15;
			}
			if (string.IsNullOrWhiteSpace(text6) && text5 != null)
			{
				return text4 + text5;
			}
			return text4 + text6;
		}

		public static string NormalizeDocDate(string rawDate)
		{
			string text = (rawDate ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
				.Replace("\v", "")
				.Trim();
			if (string.IsNullOrEmpty(text))
			{
				return "..., ngày     tháng     năm 20...";
			}
			string text2 = ConvertToUnsigned(text).ToUpperInvariant();
			int num = text2.IndexOf("NGAY");
			if (num < 0)
			{
				return text;
			}
			string text3 = text.Substring(0, num).Trim();
			if (text3.EndsWith(","))
			{
				text3 = text3.Substring(0, text3.Length - 1).Trim();
			}
			if (string.IsNullOrEmpty(text3))
			{
				text3 = "...";
			}
			int num2 = text2.IndexOf("THANG", num + 4);
			if (num2 < 0)
			{
				string text4 = text.Substring(num + 4).Trim();
				return (text3 + ", ngày " + text4).Trim();
			}
			string text5 = text.Substring(num + 4, num2 - (num + 4));
			string text6;
			if (text5.Contains(".") || text5.Contains("…"))
			{
				text6 = " " + text5.Trim() + " ";
			}
			else
			{
				Match match = Regex.Match(text5, "\\d+");
				text6 = ((!match.Success || !int.TryParse(match.Value, out var result) || result < 1 || result > 31) ? ((text5.Length >= 2 && string.IsNullOrWhiteSpace(text5)) ? text5 : "     ") : (" " + result.ToString("D2") + " "));
			}
			int num3 = text2.IndexOf("NAM", num2 + 5);
			if (num3 < 0)
			{
				string text7 = text.Substring(num2 + 5).Trim();
				return (text3 + ", ngày" + text6 + "tháng " + text7).TrimEnd();
			}
			string text8 = text.Substring(num2 + 5, num3 - (num2 + 5));
			string text9;
			if (text8.Contains(".") || text8.Contains("…"))
			{
				text9 = " " + text8.Trim() + " ";
			}
			else
			{
				Match match2 = Regex.Match(text8, "\\d+");
				if (match2.Success && int.TryParse(match2.Value, out var result2) && result2 >= 1 && result2 <= 12)
				{
					string text10 = ((result2 <= 2) ? result2.ToString("D2") : result2.ToString());
					text9 = " " + text10 + " ";
				}
				else
				{
					text9 = ((text8.Length >= 2 && string.IsNullOrWhiteSpace(text8)) ? text8 : "     ");
				}
			}
			string text11 = text.Substring(num3 + 3);
			string text12 = ((!string.IsNullOrWhiteSpace(text11)) ? (" " + text11.Trim()) : ((text11.Length >= 2) ? text11 : " 20..."));
			return (text3 + ", ngày" + text6 + "tháng" + text9 + "năm" + text12).TrimEnd();
		}

		public static Table FindExistingHeaderTable(Document doc)
		{
			if (doc == null)
			{
				return null;
			}
			int count;
			try
			{
				count = doc.Tables.Count;
				if (count == 0)
				{
					return null;
				}
			}
			catch
			{
				return null;
			}
			int num = Math.Min(count, 2);
			for (int i = 1; i <= num; i++)
			{
				try
				{
					Table table = doc.Tables[i];
					if (table.Range.Start >= 600)
					{
						break;
					}
					if (SignatureRebuilder.HasAtLeastTwoColumns(table))
					{
						if (HnaVB.WordEngine.Interop.DocMark.Is(table.Title, "HNA_HeaderTemplate"))
						{
							return table;
						}
						string text = ConvertToUnsigned(table.Range.Text).ToUpperInvariant();
						// Bảng số liệu ở đầu phụ lục cũng hay có chữ «số», «ngày»: có kẻ khung mà không có quốc hiệu, tiêu ngữ thì không phải khối tiêu đề.
						if (IsFramed(table) && !text.Contains("CONG HOA XA HOI") && !ContainsOrganizationTitle(text) && !IsMottoLine(text))
						{
							continue;
						}
						if (text.Contains("CONG HOA XA HOI") || ContainsOrganizationTitle(text) || IsMottoLine(text) || (text.Contains("SO ") && text.Contains("NGAY ")) || (text.Contains("UBND") && (text.Contains("SO:") || text.Contains("SO "))))
						{
							return table;
						}
					}
					continue;
				}
				catch
				{
					continue;
				}
			}
			return null;
		}

		private static bool IsFramed(Table table)
		{
			try
			{
				return table.Borders.InsideLineStyle != WdLineStyle.wdLineStyleNone;
			}
			catch
			{
				return false;
			}
		}

		public static bool NeedsRebuild(Table tbl, RulePackType rulePack)
		{
			if (tbl == null)
			{
				return false;
			}
			try
			{
				if (tbl.Rows.Count != 2)
				{
					return true;
				}
				int num = 0;
				int num2 = 0;
				try
				{
					num = tbl.Rows[1].Cells.Count;
				}
				catch
				{
				}
				try
				{
					num2 = tbl.Rows[2].Cells.Count;
				}
				catch
				{
				}
				if (num != 2 || num2 != 2)
				{
					return true;
				}
				for (int i = 1; i <= 2; i++)
				{
					for (int j = 1; j <= 2; j++)
					{
						try
						{
							if (tbl.Rows[i].Cells[j].Tables.Count > 0)
							{
								return true;
							}
						}
						catch
						{
						}
					}
				}
				string text = ConvertToUnsigned((tbl.Cell(1, 1).Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim()).ToUpperInvariant();
				if (text.Contains("CONG HOA XA HOI") || ContainsOrganizationTitle(text) || IsMottoLine(text))
				{
					return true;
				}
				string text2 = ConvertToUnsigned((tbl.Cell(1, 2).Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim()).ToUpperInvariant();
				if (RulePackTraits.UsesOrganizationHeader(rulePack))
				{
					if (text2.Contains("DANG CONG SAN") || text2.Contains("DOAN TNCS") || text2.Contains("DOAN THANH NIEN"))
					{
						return false;
					}
					if (text2.Contains("CONG HOA") || IsMottoLine(text2))
					{
						return true;
					}
				}
				else if (RulePackTraits.UsesNationalHeader(rulePack))
				{
					if (text2.Contains("CONG HOA") || IsMottoLine(text2))
					{
						return false;
					}
					if (text2.Contains("DANG CONG SAN") || text2.Contains("DOAN TNCS") || text2.Contains("DOAN THANH NIEN"))
					{
						return true;
					}
				}
				return false;
			}
			catch
			{
				return false;
			}
		}

		public static bool IsPersonalDocument(Document doc)
		{
			if (doc == null || doc.Paragraphs.Count == 0)
			{
				return false;
			}
			Table table = FindExistingHeaderTable(doc);
			if (table != null)
			{
				string text = ConvertToUnsigned(table.Range.Text ?? "").ToUpperInvariant();
				if (text.Contains("UBND") || text.Contains("BO ") || text.Contains("SO ") || ContainsOrganizationTitle(text) || text.Contains("BAN ") || text.Contains("DOAN ") || text.Contains("CUC "))
				{
					return false;
				}
			}
			int num = Math.Min(doc.Paragraphs.Count, 10);
			bool flag = false;
			bool flag2 = false;
			bool flag3 = false;
			for (int i = 1; i <= num; i++)
			{
				Paragraph paragraph = doc.Paragraphs[i];
				if (paragraph.Range.Tables.Count > 0)
				{
					continue;
				}
				string text2 = (paragraph.Range.Text ?? "").Trim();
				if (text2.Length != 0)
				{
					string text3 = ConvertToUnsigned(text2).ToUpperInvariant();
					if (text3.Contains("CONG HOA XA HOI") || IsMottoLine(text3))
					{
						flag = true;
					}
					if (text3.StartsWith("DON ") || text3 == "DON" || text3.StartsWith("BAN TUONG TRINH") || text3.StartsWith("BAN CAM KET") || text3.StartsWith("GIAY UY QUYEN") || text3.StartsWith("GIAY XIN ") || text3.Contains("DON XIN ") || text3.Contains("DON DE NGHI") || text3.Contains("DON KHIEU NAI") || text3.Contains("DON TO CAO"))
					{
						flag2 = true;
					}
					if (RegexPatterns.AdminAgency.IsMatch(text2) || RegexPatterns.PartyAgency.IsMatch(text2) || text3.StartsWith("SO:") || text3.StartsWith("SO :") || text3.Contains("UBND ") || text3.Contains("TINH UY"))
					{
						flag3 = true;
					}
				}
			}
			if (flag2 && !flag3)
			{
				return true;
			}
			if (flag && !flag3 && flag2)
			{
				return true;
			}
			return false;
		}

		public static bool HasStandaloneNationalHeaderOnly(Document doc)
		{
			if (doc == null || doc.Paragraphs.Count == 0)
			{
				return false;
			}
			if (FindExistingHeaderTable(doc) != null)
			{
				return false;
			}
			int num = Math.Min(doc.Paragraphs.Count, 10);
			bool flag = false;
			bool flag2 = false;
			for (int i = 1; i <= num; i++)
			{
				Paragraph paragraph = doc.Paragraphs[i];
				if (paragraph.Range.Tables.Count > 0)
				{
					continue;
				}
				string text = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim();
				if (text.Length == 0 || IsSeparatorLine(text))
				{
					continue;
				}
				string text2 = ConvertToUnsigned(text).ToUpperInvariant();
				if (IsDocumentTitle(text2) || text2.StartsWith("KINH GUI") || text2.StartsWith("CAN CU"))
				{
					break;
				}
				if (text.Contains("\t") || text.Contains("   "))
				{
					string[] array = Regex.Split(text, "\t+|\\s{3,}");
					if (array.Length >= 2)
					{
						string text3 = array[0].Trim();
						string text4 = array[1].Trim();
						if ((IsHeaderPiece(text3) && !IsNationalOrMottoText(ConvertToUnsigned(text3).ToUpperInvariant())) || (IsHeaderPiece(text4) && !IsNationalOrMottoText(ConvertToUnsigned(text4).ToUpperInvariant())))
						{
							flag2 = true;
						}
					}
				}
				if (IsNationalOrMottoText(text2))
				{
					flag = true;
				}
				else if (!IsHeaderDateText(text2))
				{
					if (IsDocNumberLine(text) || RegexPatterns.AdminAgency.IsMatch(text) || RegexPatterns.PartyAgency.IsMatch(text) || RegexPatterns.MilitaryAgency.IsMatch(text) || RegexPatterns.YouthUnionAgency.IsMatch(text) || text2.StartsWith("SO:") || text2.StartsWith("SO :") || text2.StartsWith("V/V"))
					{
						flag2 = true;
						break;
					}
					if (flag && text.Length <= 65 && !text.EndsWith("."))
					{
						flag2 = true;
						break;
					}
				}
			}
			if (flag)
			{
				return !flag2;
			}
			return false;
		}

		public static void FormatPersonalDocumentHeader(Document doc)
		{
			FormatPersonalDocumentHeader(doc, RulePackType.ND30_2020);
		}

		public static void FormatPersonalDocumentHeader(Document doc, RulePackType rulePack, ProfileModel profile = null)
		{
			if (doc == null || doc.Paragraphs.Count == 0)
			{
				return;
			}
			int num = Math.Min(doc.Paragraphs.Count, 10);
			int num2 = -1;
			int num3 = -1;
			int num4 = -1;
			for (int i = 1; i <= num; i++)
			{
				Paragraph paragraph = doc.Paragraphs[i];
				if (paragraph.Range.Tables.Count > 0)
				{
					continue;
				}
				string text = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim();
				if (text.Length != 0)
				{
					string text2 = ConvertToUnsigned(text).ToUpperInvariant();
					if (IsDocumentTitle(text2) || text2.StartsWith("KINH GUI") || text2.StartsWith("CAN CU"))
					{
						break;
					}
					if ((text2.Contains("CONG HOA XA HOI") || ContainsOrganizationTitle(text2)) && num2 < 0)
					{
						num2 = i;
					}
					else if (IsMottoLine(text2) && num3 < 0)
					{
						num3 = i;
					}
					else if (IsHeaderDateText(text2) && num4 < 0)
					{
						num4 = i;
					}
				}
			}
			RulePackConfig rulePackConfig = profile?.CustomConfig;
			float size = ((rulePackConfig != null && rulePackConfig.SizeQuocHieu > 0f) ? rulePackConfig.SizeQuocHieu : (profile?.GetComponentStyle(SemanticRole.NationalHeader)?.SizePt ?? 13f));
			float size2 = ((rulePackConfig != null && rulePackConfig.SizeTieuNgu > 0f) ? rulePackConfig.SizeTieuNgu : (profile?.GetComponentStyle(SemanticRole.Motto)?.SizePt ?? 13f));
			float size3 = profile?.GetComponentStyle(SemanticRole.DocumentDate)?.SizePt ?? ((rulePack == RulePackType.TT68_2023_BQP || RulePackTraits.IsYouthUnion(rulePack)) ? 13f : 14f);
			if (num3 > 0)
			{
				for (int j = 0; j < 3; j++)
				{
					if (num3 + 1 > doc.Paragraphs.Count)
					{
						break;
					}
					Paragraph paragraph2 = doc.Paragraphs[num3 + 1];
					if (paragraph2.Range.Tables.Count > 0)
					{
						break;
					}
					string text3 = (paragraph2.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim();
					if (IsSeparatorOrUnderlineParagraph(paragraph2) || text3.Length == 0)
					{
						try
						{
							Range range = paragraph2.Range;
							object Unit = Missing.Value;
							object Count = Missing.Value;
							range.Delete(ref Unit, ref Count);
							if (num4 > num3 + 1)
							{
								num4--;
							}
						}
						catch
						{
							break;
						}
						continue;
					}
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
					break;
				}
			}
			if (num2 > 0 && num2 <= doc.Paragraphs.Count)
			{
				string newText = (RulePackTraits.UsesOrganizationHeader(rulePack) ? RulePackTraits.GetOrganizationHeaderText(rulePack) : "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM");
				Paragraph p = doc.Paragraphs[num2];
				UnderlineFormatter.SetParagraphTextSafe(p, newText);
				p = doc.Paragraphs[num2];
				p.Range.Font.Name = "Times New Roman";
				p.Range.Font.Size = size;
				p.Range.Font.Bold = -1;
				p.Range.Font.Italic = 0;
				p.Range.Font.Underline = WdUnderline.wdUnderlineNone;
				p.Range.Underline = WdUnderline.wdUnderlineNone;
				try
				{
					p.Range.ParagraphFormat.Borders.Enable = 0;
				}
				catch
				{
				}
				try
				{
					p.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
				}
				catch
				{
				}
				try
				{
					p.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
				}
				catch
				{
				}
				try
				{
					p.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
				}
				catch
				{
				}
				p.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				p.Format.FirstLineIndent = 0f;
				p.Format.LeftIndent = 0f;
				p.Format.RightIndent = 0f;
				p.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				p.Format.SpaceBefore = 0f;
				p.Format.SpaceAfter = 0f;
			}
			if (num3 > 0 && num3 <= doc.Paragraphs.Count)
			{
				Paragraph p2 = doc.Paragraphs[num3];
				UnderlineFormatter.SetParagraphTextSafe(p2, "Độc lập - Tự do - Hạnh phúc");
				p2 = doc.Paragraphs[num3];
				p2.Range.Font.Name = "Times New Roman";
				p2.Range.Font.Size = size2;
				p2.Range.Font.Bold = -1;
				p2.Range.Font.Italic = 0;
				p2.Range.Font.Underline = WdUnderline.wdUnderlineNone;
				p2.Range.Underline = WdUnderline.wdUnderlineNone;
				try
				{
					p2.Range.ParagraphFormat.Borders.Enable = 0;
				}
				catch
				{
				}
				try
				{
					p2.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
				}
				catch
				{
				}
				try
				{
					p2.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
				}
				catch
				{
				}
				try
				{
					p2.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
				}
				catch
				{
				}
				p2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				p2.Format.FirstLineIndent = 0f;
				p2.Format.LeftIndent = 0f;
				p2.Format.RightIndent = 0f;
				p2.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				p2.Format.SpaceBefore = 0f;
				p2.Format.SpaceAfter = 6f;
				UnderlineFormatter.EnsurePersonalMottoShapeLine(doc, p2);
			}
			else if (num2 > 0 && num2 <= doc.Paragraphs.Count && RulePackTraits.UsesOrganizationHeader(rulePack))
			{
				UnderlineFormatter.EnsurePersonalMottoShapeLine(doc, doc.Paragraphs[num2]);
			}
			if (num4 <= 0 || num4 > doc.Paragraphs.Count)
			{
				return;
			}
			try
			{
				Paragraph paragraph3 = doc.Paragraphs[num4];
				string rawDate = (paragraph3.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim();
				UnderlineFormatter.SetParagraphTextSafe(paragraph3, NormalizeDocDate(rawDate));
				paragraph3 = doc.Paragraphs[num4];
				paragraph3.Range.Font.Name = "Times New Roman";
				paragraph3.Range.Font.Size = size3;
				paragraph3.Range.Font.Bold = 0;
				paragraph3.Range.Font.Italic = -1;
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
				paragraph3.Format.Alignment = WdParagraphAlignment.wdAlignParagraphRight;
				paragraph3.Format.FirstLineIndent = 0f;
				paragraph3.Format.LeftIndent = 0f;
				paragraph3.Format.RightIndent = 0f;
				paragraph3.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				paragraph3.Format.SpaceBefore = 6f;
				paragraph3.Format.SpaceAfter = 6f;
			}
			catch
			{
			}
		}

		internal static bool HasVisualContent(Document doc, Range range)
		{
			return HasVisualContent(doc, range, ignoreHorizontalLines: false);
		}

		internal static bool HasVisualContent(Document doc, Range range, bool ignoreHorizontalLines)
		{
			try
			{
				if (range.InlineShapes.Count > 0)
				{
					if (!ignoreHorizontalLines)
					{
						return true;
					}
					foreach (InlineShape inlineShape in range.InlineShapes)
					{
						try
						{
							if (inlineShape.Type != WdInlineShapeType.wdInlineShapeHorizontalLine && inlineShape.Height > 4f)
							{
								return true;
							}
						}
						catch
						{
							return true;
						}
					}
				}
				foreach (Shape shape in doc.Shapes)
				{
					dynamic val = shape;
					string text = shape.Name ?? "";
					if (((int)val.Type != 9 || !HnaVB.WordEngine.Interop.DocMark.IsOwn(text)) && (!ignoreHorizontalLines || !UnderlineFormatter.IsHorizontalRuleShape(shape)) && shape.Anchor.Start >= range.Start && shape.Anchor.Start < range.End)
					{
						return true;
					}
				}
				string[] symbolFontNames = WordFormatEngine.SymbolFontNames;
				string[] array;
				try
				{
					string name = range.Font.Name;
					if (!string.IsNullOrEmpty(name))
					{
						array = symbolFontNames;
						foreach (string b in array)
						{
							if (string.Equals(name, b, StringComparison.OrdinalIgnoreCase))
							{
								return true;
							}
						}
						return false;
					}
				}
				catch
				{
				}
				array = symbolFontNames;
				foreach (string name2 in array)
				{
					Range comObj = range.Duplicate;
					Find comObj2 = comObj.Find;
					try
					{
						comObj2.ClearFormatting();
						comObj2.Text = "";
						comObj2.Format = true;
						comObj2.MatchWildcards = false;
						comObj2.Forward = true;
						comObj2.Wrap = WdFindWrap.wdFindStop;
						comObj2.Font.Name = name2;
						Find find = comObj2;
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
						if (find.Execute(ref FindText, ref MatchCase, ref MatchWholeWord, ref MatchWildcards, ref MatchSoundsLike, ref MatchAllWordForms, ref Forward, ref Wrap, ref Format, ref ReplaceWith, ref Replace, ref MatchKashida, ref MatchDiacritics, ref MatchAlefHamza, ref MatchControl))
						{
							return true;
						}
					}
					finally
					{
						ComReleaser.Release(ref comObj2);
						ComReleaser.Release(ref comObj);
					}
				}
				return false;
			}
			catch
			{
				return true;
			}
		}

		private static int DeleteConsumedHeaderParagraphs(Document doc, List<int> consumed)
		{
			if (consumed == null || consumed.Count == 0)
			{
				return 0;
			}
			consumed.Sort();
			int result = 0;
			try
			{
				result = doc.Paragraphs[consumed[0]].Range.Start;
			}
			catch
			{
			}
			for (int num = consumed.Count - 1; num >= 0; num--)
			{
				try
				{
					if (consumed[num] <= doc.Paragraphs.Count)
					{
						Range range = doc.Paragraphs[consumed[num]].Range;
						if (range.Tables.Count <= 0)
						{
							object Unit = Missing.Value;
							object Count = Missing.Value;
							range.Delete(ref Unit, ref Count);
						}
					}
				}
				catch
				{
				}
			}
			return result;
		}

		internal static int EnsureNotAdjacentToTable(Document doc, int pos)
		{
			try
			{
				pos = Math.Min(pos, Math.Max(0, doc.Content.End - 1));
				if (pos > 0)
				{
					object Start = pos - 1;
					object End = pos;
					if (doc.Range(ref Start, ref End).Tables.Count > 0)
					{
						object Start2 = pos;
						object End2 = pos;
						doc.Range(ref Start2, ref End2).InsertParagraphBefore();
						pos++;
					}
				}
				object Start3 = pos;
				object End3 = Math.Min(pos + 1, doc.Content.End);
				if (doc.Range(ref Start3, ref End3).Tables.Count > 0)
				{
					object Start4 = pos;
					object End4 = Math.Min(pos + 1, doc.Content.End);
					Table table = doc.Range(ref Start4, ref End4).Tables[1];
					try
					{
						table.Range.InsertParagraphBefore();
					}
					catch
					{
					}
				}
			}
			catch
			{
			}
			return pos;
		}

		internal static bool IsMottoText(string unsignedUpper)
		{
			return IsMottoLine(unsignedUpper);
		}

		internal static bool IsNationalOrMottoText(string unsignedUpper)
		{
			if (string.IsNullOrEmpty(unsignedUpper))
			{
				return false;
			}
			if (!unsignedUpper.Contains("CONG HOA XA HOI") && !ContainsOrganizationTitle(unsignedUpper))
			{
				return IsMottoLine(unsignedUpper);
			}
			return true;
		}

		internal static bool IsBareNumberPrefix(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			return Regex.IsMatch(ConvertToUnsigned(text.Trim()).ToUpperInvariant(), "^SO\\s*[:.]?$");
		}

		internal static bool IsHeaderPiece(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			string text2 = ConvertToUnsigned(text).ToUpperInvariant();
			if (IsNationalOrMottoText(text2))
			{
				return true;
			}
			if (IsDocNumberLine(text) && !IsBareNumberPrefix(text))
			{
				return true;
			}
			if (text2.Contains("NGAY ") && text2.Contains(" THANG "))
			{
				return text2.Contains(" NAM ");
			}
			return false;
		}

		internal static void ApplyAgencyAllCaps(Table tbl, ProfileModel profile = null)
		{
			try
			{
				RulePackConfig rulePackConfig = profile?.CustomConfig;
				bool flag = rulePackConfig?.UppercaseCoQuanCapTren ?? true;
				bool flag2 = rulePackConfig?.UppercaseCoQuan ?? true;
				Cell cell = tbl.Cell(1, 1);
				List<Paragraph> list = new List<Paragraph>();
				foreach (Paragraph paragraph in cell.Range.Paragraphs)
				{
					string text = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
					if (text.Length != 0 && !IsAsteriskLine(text) && !IsSeparatorLine(text) && !IsDocNumberLine(text) && !RegexPatterns.DispatchSubject.IsMatch(text))
					{
						list.Add(paragraph);
					}
				}
				for (int i = 0; i < list.Count; i++)
				{
					bool flag3 = ((list.Count == 1 || i == list.Count - 1) ? flag2 : flag);
					list[i].Range.Font.AllCaps = (flag3 ? (-1) : 0);
				}
			}
			catch
			{
			}
		}

		internal static void ResetInheritedFormatting(Table tbl)
		{
			if (tbl == null)
			{
				return;
			}
			try
			{
				tbl.Range.Font.Reset();
			}
			catch
			{
			}
			try
			{
				tbl.Range.ParagraphFormat.Reset();
			}
			catch
			{
			}
			try
			{
				tbl.Range.ParagraphFormat.SpaceBeforeAuto = 0;
				tbl.Range.ParagraphFormat.SpaceAfterAuto = 0;
				tbl.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				tbl.Range.ParagraphFormat.SpaceBefore = 0f;
				tbl.Range.ParagraphFormat.SpaceAfter = 0f;
			}
			catch
			{
			}
			try
			{
				tbl.Range.HighlightColorIndex = WdColorIndex.wdAuto;
			}
			catch
			{
			}
		}

		public static bool ConvertRawHeaderToTable(Document doc, RulePackType rulePack, ProfileModel profile = null)
		{
			if (doc == null || doc.Paragraphs.Count < 2)
			{
				return false;
			}
			int num = Math.Min(doc.Paragraphs.Count, 12);
			string text = "";
			string text2 = "";
			string text3 = "";
			string text4 = "";
			bool flag = false;
			int num2 = -1;
			int num3 = 0;
			List<int> list = new List<int>();
			int num4 = Math.Min(doc.Paragraphs.Count, 80);
			for (int i = 1; i <= num; i++)
			{
				Paragraph paragraph = doc.Paragraphs[i];
				if (paragraph.Range.Tables.Count > 0)
				{
					if (num < num4)
					{
						num++;
					}
					continue;
				}
				string text5 = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim();
				if (text5.Length <= 0)
				{
					if (num2 > 0 && IsSeparatorOrUnderlineParagraph(paragraph))
					{
						num3 = i;
						list.Add(i);
					}
					continue;
				}
				string text6 = ConvertToUnsigned(text5).ToUpperInvariant();
				bool flag2 = flag || text.Length > 0 || !string.IsNullOrEmpty(text2) || !string.IsNullOrEmpty(text3);
				bool flag3 = RegexPatterns.DispatchSubject.IsMatch(text5) || text6.StartsWith("V/V ") || text6.StartsWith("V/V:") || text6.StartsWith("V/V.");
				if (!IsNationalOrMottoText(text6) && (!flag || !Regex.IsMatch(text6, "^VIET\\s*NAM\\.?$")) && !IsDocNumberLine(text5) && !IsHeaderDateText(text6) && !IsSeparatorLine(text5) && !(flag2 && flag3) && (IsDocumentTitle(text6) || RegexPatterns.DocumentType.IsMatch(text5) || text6.StartsWith("VE VIEC") || text6.StartsWith("VE ") || text6.StartsWith("KINH GUI") || text6.StartsWith("KINH TRINH") || text6.StartsWith("NOI NHAN") || text6.StartsWith("CAN CU") || text6.StartsWith("THEO ") || SignatureRebuilder.IsSignatureOrRecipientBlock(text5) || (!flag2 && flag3)))
				{
					break;
				}
				string text7 = "";
				string text8 = "";
				bool flag4 = false;
				if (text5.Contains("\t"))
				{
					string[] array = text5.Split('\t');
					List<string> list2 = new List<string>();
					string[] array2 = array;
					for (int j = 0; j < array2.Length; j++)
					{
						string text9 = array2[j].Trim();
						if (text9.Length > 0)
						{
							list2.Add(text9);
						}
					}
					if (list2.Count >= 2)
					{
						text7 = list2[0];
						text8 = string.Join(" ", list2.ToArray(), 1, list2.Count - 1);
						flag4 = true;
					}
					else if (list2.Count == 1)
					{
						text7 = list2[0];
						text5 = text7;
						text6 = ConvertToUnsigned(text5).ToUpperInvariant();
					}
				}
				else if (text5.Contains("   "))
				{
					string text10 = text5;
					while (text10.Contains("    "))
					{
						text10 = text10.Replace("    ", "   ");
					}
					text10 = text10.Replace("   ", "\t");
					string[] array3 = text10.Split('\t');
					List<string> list3 = new List<string>();
					string[] array2 = array3;
					for (int j = 0; j < array2.Length; j++)
					{
						string text11 = array2[j].Trim();
						if (text11.Length > 0)
						{
							list3.Add(text11);
						}
					}
					if (list3.Count >= 2)
					{
						text7 = list3[0];
						text8 = string.Join(" ", list3.ToArray(), 1, list3.Count - 1);
						flag4 = true;
					}
				}
				if (flag4)
				{
					string text12 = ConvertToUnsigned(text7).ToUpperInvariant();
					string text13 = ConvertToUnsigned(text8).ToUpperInvariant();
					bool num5 = IsNationalOrMottoText(text12) || (IsHeaderDateText(text12));
					bool flag5 = !IsNationalOrMottoText(text13) && (!IsHeaderDateText(text13)) && (IsDocNumberLine(text8) || RegexPatterns.AdminAgency.IsMatch(text8) || RegexPatterns.PartyAgency.IsMatch(text8) || RegexPatterns.MilitaryAgency.IsMatch(text8) || RegexPatterns.YouthUnionAgency.IsMatch(text8));
					if (num5 && flag5)
					{
						string text14 = text7;
						text7 = text8;
						text8 = text14;
					}
				}
				if (flag4 && !IsHeaderPiece(text8) && (!IsHeaderPiece(text7) || IsBareNumberPrefix(text7)))
				{
					flag4 = false;
					text5 = Regex.Replace(text5.Replace("\t", " "), "\\s{2,}", " ").Trim();
					text6 = ConvertToUnsigned(text5).ToUpperInvariant();
					text7 = "";
					text8 = "";
				}
				if (flag4)
				{
					if (num2 < 0)
					{
						num2 = i;
					}
					num3 = i;
					list.Add(i);
					string text15 = ConvertToUnsigned(text7).ToUpperInvariant();
					string text16 = ConvertToUnsigned(text8).ToUpperInvariant();
					if (!IsSeparatorLine(text7) && !IsAsteriskLine(text7))
					{
						if (RegexPatterns.DispatchSubject.IsMatch(text7) || text15.StartsWith("V/V ") || text15.StartsWith("V/V:") || text15.StartsWith("V/V."))
						{
							text4 = (string.IsNullOrEmpty(text4) ? text7 : (text4 + "\r" + text7));
						}
						else if (string.IsNullOrEmpty(text2) && IsDocNumberLine(text7))
						{
							text2 = text7;
						}
						else
						{
							List<string> list4 = SplitCompoundAgencyLine(text7);
							string text17 = ((list4 != null && list4.Count > 0) ? string.Join("\r\n", list4) : text7);
							if (text.Length > 0)
							{
								text += "\r\n";
							}
							text += text17;
						}
					}
					if (IsNationalOrMottoText(text16))
					{
						flag = true;
					}
					else if (IsHeaderDateText(text16))
					{
						text3 = text8;
					}
					else if (!IsSeparatorLine(text8) && !IsAsteriskLine(text8) && text8.Length > 0 && string.IsNullOrEmpty(text3) && IsNationalOrMottoText(text16))
					{
					}
				}
				else if (IsNationalOrMottoText(text6) || (flag && Regex.IsMatch(text6, "^VIET\\s*NAM\\.?$")))
				{
					flag = true;
					if (num2 < 0)
					{
						num2 = i;
					}
					num3 = i;
					list.Add(i);
				}
				else if (IsHeaderDateText(text6))
				{
					text3 = text5;
					if (num2 < 0)
					{
						num2 = i;
					}
					num3 = i;
					list.Add(i);
				}
				else if (string.IsNullOrEmpty(text2) && IsDocNumberLine(text5))
				{
					text2 = text5;
					if (num2 < 0)
					{
						num2 = i;
					}
					num3 = i;
					list.Add(i);
				}
				else if (flag2 && flag3)
				{
					text4 = (string.IsNullOrEmpty(text4) ? text5 : (text4 + "\r" + text5));
					if (num2 < 0)
					{
						num2 = i;
					}
					num3 = i;
					list.Add(i);
				}
				else if (text5.Replace("-", "").Replace("_", "").Replace(" ", "")
					.Replace("*", "")
					.Length == 0 || IsSeparatorLine(text5))
				{
					if (num3 > 0)
					{
						num3 = i;
						list.Add(i);
					}
				}
				else if (!string.IsNullOrEmpty(text4) && char.IsLower(text5[0]) && text5.Length <= 80 && !text5.StartsWith("-"))
				{
					text4 = text4 + " " + text5;
					num3 = i;
					list.Add(i);
				}
				else
				{
					if (list.Count >= 7 || (!RegexPatterns.AdminAgency.IsMatch(text5) && !RegexPatterns.PartyAgency.IsMatch(text5) && !RegexPatterns.MilitaryAgency.IsMatch(text5) && !RegexPatterns.YouthUnionAgency.IsMatch(text5) && (!string.IsNullOrEmpty(text2) || !string.IsNullOrEmpty(text3) || text5.Length >= 60 || text5.Contains(".") || !Regex.IsMatch(text5, "\\p{L}{2,}"))))
					{
						break;
					}
					if (text.Length > 0)
					{
						text += "\r\n";
					}
					text += text5;
					if (num2 < 0)
					{
						num2 = i;
					}
					num3 = i;
					list.Add(i);
				}
			}
			if (!flag && string.IsNullOrEmpty(text2) && string.IsNullOrEmpty(text3))
			{
				return false;
			}
			if (flag && string.IsNullOrWhiteSpace(text) && string.IsNullOrWhiteSpace(text2) && string.IsNullOrWhiteSpace(text4))
			{
				return false;
			}
			if (num2 <= 0 || num3 < num2)
			{
				return false;
			}
			List<int> list5 = new List<int>();
			for (int k = num2; k <= num3 && k <= doc.Paragraphs.Count; k++)
			{
				if (doc.Paragraphs[k].Range.Tables.Count == 0)
				{
					list5.Add(k);
				}
			}
			if (list5.Count == 0)
			{
				return false;
			}
			foreach (int item in list5)
			{
				if (HasVisualContent(doc, doc.Paragraphs[item].Range, ignoreHorizontalLines: true))
				{
					return false;
				}
			}
			try
			{
				object Start = doc.Paragraphs[list5[0]].Range.Start;
				object End = doc.Paragraphs[list5[list5.Count - 1]].Range.End;
				Range comObj = doc.Range(ref Start, ref End);
				UnderlineFormatter.DeleteHeaderHorizontalLineShapes(doc, comObj);
				ComReleaser.Release(ref comObj);
			}
			catch
			{
			}
			int pos = DeleteConsumedHeaderParagraphs(doc, list5);
			pos = EnsureNotAdjacentToTable(doc, pos);
			object Start2 = pos;
			object End2 = pos;
			Range range = doc.Range(ref Start2, ref End2);
			Tables tables = doc.Tables;
			object DefaultTableBehavior = Missing.Value;
			object AutoFitBehavior = Missing.Value;
			Table table = tables.Add(range, 2, 2, ref DefaultTableBehavior, ref AutoFitBehavior);
			table.Borders.Enable = 0;
			text2 = (string.IsNullOrWhiteSpace(text2) ? "" : NormalizeDocNumber(text2, rulePack));
			if (!string.IsNullOrWhiteSpace(text4))
			{
				text2 = (string.IsNullOrEmpty(text2) ? text4 : (text2 + "\r" + text4));
			}
			text3 = (string.IsNullOrWhiteSpace(text3) ? "" : NormalizeDocDate(text3));
			if (RulePackTraits.UsesOrganizationHeader(rulePack))
			{
				string agencySeparator = RulePackTraits.GetAgencySeparator(rulePack);
				if (!string.IsNullOrWhiteSpace(text) && !text.Contains("*"))
				{
					text = text + "\r\n" + agencySeparator;
				}
				table.Cell(1, 1).Range.Text = text ?? "";
				table.Cell(2, 1).Range.Text = text2;
				table.Cell(1, 2).Range.Text = RulePackTraits.GetOrganizationHeaderText(rulePack);
				table.Cell(2, 2).Range.Text = text3;
			}
			else
			{
				table.Cell(1, 1).Range.Text = text ?? "";
				table.Cell(2, 1).Range.Text = text2;
				table.Cell(1, 2).Range.Text = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\rĐộc lập - Tự do - Hạnh phúc";
				table.Cell(2, 2).Range.Text = text3;
			}
			ResetInheritedFormatting(table);
			FormatExistingHeaderTable(table, rulePack, profile);
			return true;
		}

		internal static float MeasureLinePt(string text, float sizePt, bool bold, bool italic)
		{
			if (string.IsNullOrEmpty(text))
			{
				return 0f;
			}
			if (sizePt <= 0f || sizePt > 200f)
			{
				sizePt = 13f;
			}
			try
			{
				return UnderlineFormatter.MeasureTextWidthPtFast(text, "Times New Roman", sizePt, bold, italic);
			}
			catch
			{
				return (float)text.Length * sizePt * 0.62f;
			}
		}

		internal static float MaxLineWidthPt(Cell cell, bool forceUpper = false)
		{
			float num = 0f;
			if (cell == null)
			{
				return num;
			}
			try
			{
				foreach (Paragraph paragraph in cell.Range.Paragraphs)
				{
					string text = paragraph.Range.Text ?? "";
					float sizePt = 13f;
					bool bold = true;
					bool italic = false;
					try
					{
						float size = paragraph.Range.Font.Size;
						if (size > 0f && size < 200f)
						{
							sizePt = size;
						}
					}
					catch
					{
					}
					try
					{
						bold = paragraph.Range.Font.Bold != 0;
					}
					catch
					{
					}
					try
					{
						italic = paragraph.Range.Font.Italic == -1;
					}
					catch
					{
					}
					bool flag = forceUpper;
					if (!flag)
					{
						try
						{
							flag = paragraph.Range.Font.AllCaps != 0;
						}
						catch
						{
						}
					}
					string[] array = text.Split(new char[5] { '\r', '\a', '\v', '\n', '\v' }, StringSplitOptions.RemoveEmptyEntries);
					for (int i = 0; i < array.Length; i++)
					{
						string text2 = array[i].Trim();
						if (text2.Length != 0 && !IsSeparatorLine(text2) && !IsAsteriskLine(text2))
						{
							if (flag)
							{
								text2 = text2.ToUpperInvariant();
							}
							float num2 = MeasureLinePt(text2, sizePt, bold, italic);
							if (num2 > num)
							{
								num = num2;
							}
						}
					}
				}
			}
			catch
			{
			}
			return num;
		}

		private static void EnsureSingleLineAgencyCells(Table tbl, float col1Width, float col2Width)
		{
			if (tbl == null)
			{
				return;
			}
			try
			{
				Cell cell = tbl.Cell(1, 1);
				float num = Math.Max(80f, col1Width - 8f);
				foreach (Paragraph paragraph in cell.Range.Paragraphs)
				{
					string text = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim();
					if (text.Length == 0 || IsSeparatorLine(text) || IsAsteriskLine(text) || IsDocNumberLine(text))
					{
						continue;
					}
					try
					{
						paragraph.Range.Font.Scaling = 100;
					}
					catch
					{
					}
					float num2 = 13f;
					try
					{
						if (paragraph.Range.Font.Size > 0f && paragraph.Range.Font.Size < 100f)
						{
							num2 = paragraph.Range.Font.Size;
						}
					}
					catch
					{
					}
					bool bold = paragraph.Range.Font.Bold != 0;
					float num3 = MeasureLinePt(text.ToUpperInvariant(), num2, bold, italic: false) * 1.03f;
					if (!(num3 > num))
					{
						continue;
					}
					int num4 = (int)Math.Floor(num / num3 * 100f);
					if (num4 >= 86)
					{
						try
						{
							paragraph.Range.Font.Scaling = num4;
						}
						catch
						{
						}
						continue;
					}
					try
					{
						paragraph.Range.Font.Scaling = 88;
					}
					catch
					{
					}
					float size = Math.Max(11f, (float)Math.Floor(num2 * (num / (num3 * 0.88f)) * 2f) / 2f);
					try
					{
						paragraph.Range.Font.Size = size;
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

		internal static void FitColumnsToContent(Table tbl, float printW, ref float col1Width, ref float col2Width)
		{
			try
			{
				if (tbl == null || !SignatureRebuilder.HasAtLeastTwoColumns(tbl) || printW <= 0f)
				{
					return;
				}
				float val = MaxLineWidthPt(tbl.Cell(1, 1), forceUpper: true);
				float val2 = MaxLineWidthPt(tbl.Cell(1, 2));
				float val3 = 0f;
				float val4 = 0f;
				if (tbl.Rows.Count >= 2)
				{
					try
					{
						val3 = MaxLineWidthPt(tbl.Cell(2, 1));
					}
					catch
					{
					}
					try
					{
						val4 = MaxLineWidthPt(tbl.Cell(2, 2));
					}
					catch
					{
					}
				}
				float num = Math.Max(val, val3);
				float num2 = Math.Max(val2, val4);
				if (num <= 0f && num2 <= 0f)
				{
					return;
				}
				float num3 = 85.05f;
				float num4 = 56.7f;
				try
				{
					PageSetup pageSetup = tbl.Range.Document.PageSetup;
					num3 = pageSetup.LeftMargin;
					num4 = pageSetup.RightMargin;
				}
				catch
				{
				}
				float num5 = Math.Max(UnitConverter.MmToPt(12f), num3 - UnitConverter.MmToPt(10f));
				float num6 = Math.Max(UnitConverter.MmToPt(10f), num4 - UnitConverter.MmToPt(8f));
				float num7 = Math.Max(printW, printW + num5 + num6);
				float num8 = Math.Max(UnitConverter.MmToPt(66f), (float)Math.Ceiling(num + 14f));
				float num9 = Math.Max(UnitConverter.MmToPt(102f), (float)Math.Ceiling(num2 + 14f));
				if (num8 + num9 <= printW)
				{
					float num10 = printW - (num8 + num9);
					col1Width = (float)Math.Round(num8 + num10 * 0.45f, 1);
					col2Width = (float)Math.Round(printW - col1Width, 1);
					try
					{
						tbl.Rows.LeftIndent = 0f;
					}
					catch
					{
					}
				}
				else
				{
					float num11 = num8 + num9;
					if (num11 > num7)
					{
						float val5 = Math.Max(UnitConverter.MmToPt(100f), (float)Math.Ceiling(num2 + 8f));
						col2Width = Math.Min(num9, Math.Max(val5, num7 - num8));
						col1Width = Math.Max(UnitConverter.MmToPt(66f), num7 - col2Width);
						num11 = col1Width + col2Width;
					}
					else
					{
						col1Width = num8;
						col2Width = num9;
					}
					float num12 = Math.Max(0f, num11 - printW);
					float num13 = Math.Min(col1Width, num);
					float num14 = Math.Min(col2Width, num2);
					float num15 = Math.Max(0f, (col1Width - num13) / 2f);
					float num16 = Math.Max(0f, (col2Width - num14) / 2f);
					float val6 = (num12 + num15 - num16) / 2f;
					float num17 = Math.Max(Math.Max(0f, num12 - num6), Math.Min(num5, val6));
					try
					{
						tbl.Rows.Alignment = WdRowAlignment.wdAlignRowLeft;
						tbl.Rows.LeftIndent = 0f - (float)Math.Round(num17, 1);
					}
					catch
					{
					}
				}
				tbl.PreferredWidthType = WdPreferredWidthType.wdPreferredWidthPoints;
				tbl.PreferredWidth = col1Width + col2Width;
				try
				{
					tbl.Columns[1].Width = col1Width;
				}
				catch
				{
				}
				try
				{
					tbl.Columns[2].Width = col2Width;
				}
				catch
				{
				}
				for (int i = 1; i <= tbl.Rows.Count; i++)
				{
					try
					{
						if (tbl.Rows[i].Cells.Count >= 2)
						{
							tbl.Rows[i].Cells[1].Width = col1Width;
							tbl.Rows[i].Cells[2].Width = col2Width;
						}
					}
					catch
					{
					}
				}
				EnsureSingleLineAgencyCells(tbl, col1Width, col2Width);
			}
			catch
			{
			}
		}

		private static bool HasNamedShape(Document doc, string shapeName)
		{
			if (doc == null || string.IsNullOrEmpty(shapeName))
			{
				return false;
			}
			try
			{
				Shapes shapes = doc.Shapes;
				int count = shapes.Count;
				for (int i = 1; i <= count; i++)
				{
					object Index = i;
					if (HnaVB.WordEngine.Interop.DocMark.Is(shapes[ref Index].Name, shapeName))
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

		private static bool HasForeignHorizontalRuleShape(Document doc, Range range)
		{
			if (doc == null || range == null)
			{
				return false;
			}
			try
			{
				foreach (Shape shape in doc.Shapes)
				{
					try
					{
						if (HnaVB.WordEngine.Interop.DocMark.IsOwn(shape.Name) || !UnderlineFormatter.IsHorizontalRuleShape(shape) || shape.Anchor.Start < range.Start || shape.Anchor.Start >= range.End)
						{
							continue;
						}
						return true;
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

		private static bool HasAlignedPartyLineShape(Document doc, float expectedPartySize)
		{
			if (doc == null)
			{
				return false;
			}
			try
			{
				Shapes shapes = doc.Shapes;
				int count = shapes.Count;
				for (int i = 1; i <= count; i++)
				{
					object Index = i;
					Shape shape = shapes[ref Index];
					if (HnaVB.WordEngine.Interop.DocMark.Is(shape.Name, "HNA_Party_Line"))
					{
						if (shape.RelativeHorizontalPosition == WdRelativeHorizontalPosition.wdRelativeHorizontalPositionColumn && Math.Abs(shape.Height) <= 1f && shape.Top >= expectedPartySize * 1.12f)
						{
							return true;
						}
						return false;
					}
				}
			}
			catch
			{
			}
			return false;
		}

		public static bool IsHeaderTableCompliant(Table tbl, RulePackType rulePack, ProfileModel profile = null)
		{
			if (tbl == null || tbl.Rows.Count != 2)
			{
				return false;
			}
			try
			{
				bool flag = RulePackTraits.UsesOrganizationHeader(rulePack);
				Document document = tbl.Range.Document;
				try
				{
					foreach (Paragraph paragraph5 in tbl.Cell(1, 1).Range.Paragraphs)
					{
						if (paragraph5.Format.SpaceBeforeAuto != 0 || paragraph5.Format.SpaceAfterAuto != 0 || paragraph5.Format.LineSpacingRule != WdLineSpacing.wdLineSpaceSingle || Math.Abs(paragraph5.Format.SpaceBefore) > 0.5f || Math.Abs(paragraph5.Format.SpaceAfter) > 0.5f)
						{
							return false;
						}
					}
					foreach (Paragraph paragraph6 in tbl.Cell(1, 2).Range.Paragraphs)
					{
						if (paragraph6.Format.SpaceBeforeAuto != 0 || paragraph6.Format.SpaceAfterAuto != 0 || paragraph6.Format.LineSpacingRule != WdLineSpacing.wdLineSpaceSingle || Math.Abs(paragraph6.Format.SpaceBefore) > 0.5f || Math.Abs(paragraph6.Format.SpaceAfter) > 0.5f)
						{
							return false;
						}
					}
					if (tbl.Cell(2, 1).Range.Paragraphs.Count >= 1)
					{
						Paragraph paragraph3 = tbl.Cell(2, 1).Range.Paragraphs[1];
						if (paragraph3.Format.SpaceBeforeAuto != 0 || paragraph3.Format.SpaceAfterAuto != 0 || paragraph3.Format.LineSpacingRule != WdLineSpacing.wdLineSpaceSingle || Math.Abs(paragraph3.Format.SpaceBefore - 12f) > 1f || Math.Abs(paragraph3.Format.SpaceAfter) > 0.5f)
						{
							return false;
						}
					}
					if (tbl.Cell(2, 2).Range.Paragraphs.Count >= 1)
					{
						Paragraph paragraph4 = tbl.Cell(2, 2).Range.Paragraphs[1];
						if (paragraph4.Format.SpaceBeforeAuto != 0 || paragraph4.Format.SpaceAfterAuto != 0 || paragraph4.Format.LineSpacingRule != WdLineSpacing.wdLineSpaceSingle || Math.Abs(paragraph4.Format.SpaceBefore - 12f) > 1f || Math.Abs(paragraph4.Format.SpaceAfter) > 0.5f)
						{
							return false;
						}
					}
					if (tbl.Columns[1].Width < Math.Min(val2: Math.Max(UnitConverter.MmToPt(65f), MaxLineWidthPt(tbl.Cell(1, 1), forceUpper: true) + 12f) - 2f, val1: UnitConverter.MmToPt(84f)))
					{
						return false;
					}
				}
				catch
				{
					return false;
				}
				if (HasForeignHorizontalRuleShape(document, tbl.Range))
				{
					return false;
				}
				float num = profile?.GetComponentStyle(SemanticRole.PartyHeader)?.SizePt ?? 15f;
				if (HnaVB.WordEngine.Interop.DocMark.Is(tbl.Title, "HNA_HeaderTemplate") && tbl.Rows[1].Cells.Count == 2 && tbl.Rows[2].Cells.Count == 2 && string.Equals(tbl.Cell(1, 1).Range.Font.Name ?? "", "Times New Roman", StringComparison.OrdinalIgnoreCase))
				{
					float num2 = profile?.GetComponentStyle(SemanticRole.DocumentNumber)?.SizePt ?? 14f;
					float num3 = profile?.GetComponentStyle(SemanticRole.DocumentDate)?.SizePt ?? ((rulePack == RulePackType.TT68_2023_BQP || RulePackTraits.IsYouthUnion(rulePack)) ? 13f : 14f);
					float num4 = profile?.GetComponentStyle(SemanticRole.NationalHeader)?.SizePt ?? 13f;
					Cell cell = tbl.Cell(1, 2);
					Cell cell2 = tbl.Cell(2, 1);
					Cell cell3 = tbl.Cell(2, 2);
					bool num5 = ((!flag) ? (cell.Range.Paragraphs.Count >= 1 && Math.Abs(cell.Range.Paragraphs[1].Range.Font.Size - num4) <= 0.5f) : (cell.Range.Paragraphs.Count >= 1 && Math.Abs(cell.Range.Paragraphs[1].Range.Font.Size - num) <= 0.5f && cell.Range.Paragraphs[1].Range.Font.Bold != 0 && cell.Range.Paragraphs[1].Range.Font.Bold != 9999999 && Math.Abs(cell.Range.Font.Size - num) <= 0.5f));
					bool flag2 = tbl.Cell(1, 1).Range.ParagraphFormat.LineSpacingRule == WdLineSpacing.wdLineSpaceSingle;
					if (num5 && flag2 && Math.Abs(cell2.Range.Font.Size - num2) <= 0.5f && Math.Abs(cell3.Range.Font.Size - num3) <= 0.5f && cell3.Range.Font.Italic != 0)
					{
						if (flag)
						{
							if (HasAlignedPartyLineShape(document, num))
							{
								return true;
							}
						}
						else if (HasNamedShape(document, "HNA_Motto_Line") && HasNamedShape(document, "HNA_Agency_Line"))
						{
							return true;
						}
					}
				}
				if (!SignatureRebuilder.HasAtLeastTwoColumns(tbl))
				{
					return false;
				}
				if (tbl.Rows[1].Cells.Count < 2 || tbl.Rows[2].Cells.Count < 2)
				{
					return false;
				}
				for (int i = 1; i <= 2; i++)
				{
					for (int j = 1; j <= 2; j++)
					{
						if (tbl.Rows[i].Cells[j].Tables.Count > 0)
						{
							return false;
						}
					}
				}
				if (!string.Equals(tbl.Cell(1, 1).Range.Font.Name ?? "", "Times New Roman", StringComparison.OrdinalIgnoreCase))
				{
					return false;
				}
				string text = ConvertToUnsigned(tbl.Cell(1, 2).Range.Text ?? "").ToUpperInvariant();
				if (flag)
				{
					string value = ConvertToUnsigned(RulePackTraits.GetOrganizationHeaderText(rulePack)).ToUpperInvariant();
					if (!text.Contains(value) && !text.Contains("DANG CONG SAN") && !text.Contains("DOAN TNCS") && !text.Contains("DOAN THANH NIEN"))
					{
						return false;
					}
					if (tbl.Cell(1, 2).Range.Paragraphs.Count >= 1)
					{
						Range range = tbl.Cell(1, 2).Range.Paragraphs[1].Range;
						if (Math.Abs(range.Font.Size - num) > 0.5f || range.Font.Bold == 0 || range.Font.Bold == 9999999)
						{
							return false;
						}
					}
					if (tbl.Cell(1, 1).Range.ParagraphFormat.LineSpacingRule != WdLineSpacing.wdLineSpaceSingle)
					{
						return false;
					}
				}
				else
				{
					if (!text.Contains("CONG HOA XA HOI") || !text.Contains("DOC LAP"))
					{
						return false;
					}
					float num6 = profile?.GetComponentStyle(SemanticRole.NationalHeader)?.SizePt ?? 13f;
					if (tbl.Cell(1, 2).Range.Paragraphs.Count >= 1 && Math.Abs(tbl.Cell(1, 2).Range.Paragraphs[1].Range.Font.Size - num6) > 0.5f)
					{
						return false;
					}
					if (tbl.Cell(1, 1).Range.ParagraphFormat.LineSpacingRule != WdLineSpacing.wdLineSpaceSingle)
					{
						return false;
					}
					foreach (Paragraph paragraph7 in tbl.Cell(1, 1).Range.Paragraphs)
					{
						if (IsSeparatorLine((paragraph7.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim()))
						{
							return false;
						}
					}
				}
				Cell cell4 = tbl.Cell(2, 1);
				float num7 = profile?.GetComponentStyle(SemanticRole.DocumentNumber)?.SizePt ?? 14f;
				if (cell4.Range.Paragraphs.Count >= 1 && Math.Abs(cell4.Range.Paragraphs[1].Range.Font.Size - num7) > 0.5f)
				{
					return false;
				}
				Cell cell5 = tbl.Cell(2, 2);
				string text2 = ConvertToUnsigned(cell5.Range.Text ?? "").ToUpperInvariant();
				if (!text2.Contains("NGAY") && !text2.Contains("...") && !Regex.IsMatch(text2, "\\d{1,2}"))
				{
					return false;
				}
				float num8 = profile?.GetComponentStyle(SemanticRole.DocumentDate)?.SizePt ?? ((rulePack == RulePackType.TT68_2023_BQP || RulePackTraits.IsYouthUnion(rulePack)) ? 13f : 14f);
				if (Math.Abs(cell5.Range.Font.Size - num8) > 0.5f || cell5.Range.Font.Italic == 0)
				{
					return false;
				}
				if (flag)
				{
					if (!HasAlignedPartyLineShape(document, num))
					{
						return false;
					}
				}
				else if (!HasNamedShape(document, "HNA_Motto_Line") || !HasNamedShape(document, "HNA_Agency_Line"))
				{
					return false;
				}
				return true;
			}
			catch
			{
				return false;
			}
		}

		public static void FormatExistingHeaderTable(Table tbl, RulePackType rulePack, ProfileModel profile = null)
		{
			if (tbl == null)
			{
				return;
			}
			try
			{
				tbl.Title = "HNA_HeaderTemplate";
			}
			catch
			{
			}
			try
			{
				for (int i = 1; i <= tbl.Rows.Count; i++)
				{
					for (int j = 1; j <= tbl.Rows[i].Cells.Count; j++)
					{
						Cell cell = tbl.Rows[i].Cells[j];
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
			if (HasVisualContent(tbl.Range.Document, tbl.Range, ignoreHorizontalLines: true))
			{
				bool flag = false;
				try
				{
					if (tbl.Rows.Count >= 1 && tbl.Rows[1].Cells.Count >= 2)
					{
						flag = HasVisualContent(tbl.Range.Document, tbl.Cell(1, 2).Range, ignoreHorizontalLines: true);
						if (!flag)
						{
							UnderlineFormatter.DeleteHeaderHorizontalLineShapes(tbl.Range.Document, tbl.Cell(1, 2).Range);
						}
					}
				}
				catch
				{
				}
				if (profile != null)
				{
					SemanticComponentFormatter.Apply(tbl.Range.Document, profile, tbl.Range, reflowTables: false);
				}
				try
				{
					if (flag || tbl.Rows.Count < 1 || tbl.Rows[1].Cells.Count < 2)
					{
						return;
					}
					foreach (Paragraph paragraph20 in tbl.Cell(1, 2).Range.Paragraphs)
					{
						try
						{
							paragraph20.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
							paragraph20.Format.FirstLineIndent = 0f;
							paragraph20.Format.LeftIndent = 0f;
							paragraph20.Format.RightIndent = 0f;
							paragraph20.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						}
						catch
						{
						}
					}
					UnderlineFormatter.EnsureHeaderRightCellLines(tbl, rulePack);
					return;
				}
				catch
				{
					return;
				}
			}
			UnderlineFormatter.DeleteHeaderHorizontalLineShapes(tbl.Range.Document, tbl.Range);
			try
			{
				tbl.Range.Font.Name = "Times New Roman";
				tbl.Range.Font.ColorIndex = WdColorIndex.wdAuto;
				tbl.Range.HighlightColorIndex = WdColorIndex.wdAuto;
				tbl.Range.Font.StrikeThrough = 0;
				tbl.Range.Font.DoubleStrikeThrough = 0;
			}
			catch
			{
			}
			try
			{
				Range range = tbl.Cell(1, 1).Range;
				string text = range.Text ?? "";
				for (int num2 = text.Length - 1; num2 >= 0; num2--)
				{
					if (text[num2] == '\v')
					{
						Document document = tbl.Range.Document;
						object Start = range.Start + num2;
						object End = range.Start + num2 + 1;
						document.Range(ref Start, ref End).Text = "\r";
					}
				}
				try
				{
					tbl.Borders.Enable = 0;
				}
				catch
				{
				}
				try
				{
					tbl.AutoFitBehavior(WdAutoFitBehavior.wdAutoFitFixed);
					tbl.Rows.WrapAroundText = 0;
					tbl.Rows.LeftIndent = 0f;
					tbl.Rows.Alignment = WdRowAlignment.wdAlignRowLeft;
					tbl.Rows.AllowBreakAcrossPages = 0;
					tbl.Range.ParagraphFormat.WidowControl = 0;
					tbl.Range.ParagraphFormat.KeepWithNext = 0;
					tbl.Range.ParagraphFormat.KeepTogether = 0;
					tbl.Range.ParagraphFormat.SpaceBeforeAuto = 0;
					tbl.Range.ParagraphFormat.SpaceAfterAuto = 0;
					try
					{
						tbl.Range.ParagraphFormat.PageBreakBefore = 0;
					}
					catch
					{
					}
					tbl.LeftPadding = 0f;
					tbl.RightPadding = 0f;
					tbl.TopPadding = 0f;
					tbl.BottomPadding = 0f;
				}
				catch
				{
				}
				bool flag2 = RulePackTraits.UsesOrganizationHeader(rulePack);
				float num3 = 0f;
				try
				{
					num3 = tbl.Range.Document.PageSetup.PageWidth - tbl.Range.Document.PageSetup.LeftMargin - tbl.Range.Document.PageSetup.RightMargin;
				}
				catch
				{
				}
				if (num3 < UnitConverter.MmToPt(140f) || num3 > UnitConverter.MmToPt(200f))
				{
					num3 = UnitConverter.MmToPt(165f);
				}
				if (tbl.Rows.Count == 1 && SignatureRebuilder.HasAtLeastTwoColumns(tbl))
				{
					List<string> list = new List<string>();
					string text2 = "";
					string text3 = "";
					bool flag3 = false;
					for (int k = 1; k <= tbl.Cell(1, 1).Range.Paragraphs.Count; k++)
					{
						string text4 = (tbl.Cell(1, 1).Range.Paragraphs[k].Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
						if (string.IsNullOrEmpty(text4))
						{
							continue;
						}
						string text5 = ConvertToUnsigned(text4).ToUpperInvariant();
						if (text5.StartsWith("KINH GUI") || text5.StartsWith("KINH TRINH") || RegexPatterns.DirectRecipient.IsMatch(text4))
						{
							continue;
						}
						if (IsDocNumberLine(text4))
						{
							if (string.IsNullOrEmpty(text2))
							{
								text2 = text4;
							}
						}
						else if (RegexPatterns.DispatchSubject.IsMatch(text4) || text5.StartsWith("V/V ") || text5.StartsWith("V/V:") || text5.StartsWith("V/V.") || !string.IsNullOrEmpty(text3))
						{
							text3 = ((!string.IsNullOrEmpty(text3)) ? (text3 + " " + text4) : text4);
						}
						else if (IsAsteriskLine(text4))
						{
							flag3 = true;
						}
						else if (!IsSeparatorLine(text4))
						{
							List<string> list2 = SplitCompoundAgencyLine(text4);
							if (list2 != null && list2.Count > 0)
							{
								list.AddRange(list2);
							}
							else
							{
								list.Add(text4);
							}
						}
					}
					List<string> list3 = new List<string>();
					string text6 = "";
					for (int l = 1; l <= tbl.Cell(1, 2).Range.Paragraphs.Count; l++)
					{
						string text7 = (tbl.Cell(1, 2).Range.Paragraphs[l].Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
						if (string.IsNullOrEmpty(text7))
						{
							continue;
						}
						string text8 = ConvertToUnsigned(text7).ToUpperInvariant();
						if (IsHeaderDateText(text8))
						{
							if (string.IsNullOrEmpty(text6))
							{
								text6 = text7;
							}
						}
						else
						{
							list3.Add(text7);
						}
					}
					if (!string.IsNullOrEmpty(text2) || !string.IsNullOrEmpty(text6))
					{
						try
						{
							Rows rows = tbl.Rows;
							object BeforeRow = Missing.Value;
							Row row = rows.Add(ref BeforeRow);
							if (flag2)
							{
								if (!flag3 && list.Count > 0)
								{
									flag3 = true;
								}
								if (flag3)
								{
									list.Add(RulePackTraits.GetAgencySeparator(rulePack));
								}
								tbl.Cell(1, 1).Range.Text = string.Join("\r", list);
								tbl.Cell(1, 2).Range.Text = RulePackTraits.GetOrganizationHeaderText(rulePack);
							}
							else
							{
								tbl.Cell(1, 1).Range.Text = string.Join("\r", list);
								if (list3.Count == 0)
								{
									list3.Add("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM");
									list3.Add("Độc lập - Tự do - Hạnh phúc");
								}
								tbl.Cell(1, 2).Range.Text = string.Join("\r", list3);
							}
							string text9 = ((!string.IsNullOrEmpty(text2)) ? NormalizeDocNumber(text2, rulePack) : EmptyNumberPlaceholder(rulePack));
							if (!string.IsNullOrEmpty(text3))
							{
								text9 = text9 + "\r" + text3;
							}
							row.Cells[1].Range.Text = text9;
							row.Cells[2].Range.Text = ((!string.IsNullOrEmpty(text6)) ? NormalizeDocDate(text6) : "");
						}
						catch
						{
						}
					}
				}
				string text10 = "";
				if (tbl.Rows.Count >= 2 && SignatureRebuilder.HasAtLeastTwoColumns(tbl))
				{
					try
					{
						bool flag4 = false;
						try
						{
							string text11 = tbl.Cell(2, 1).Range.Text ?? "";
							string text12 = ConvertToUnsigned(text11).ToUpperInvariant();
							if (RegexPatterns.DispatchSubject.IsMatch(text11) || text12.Contains("V/V ") || text12.Contains("V/V:") || text12.Contains("V/V."))
							{
								flag4 = true;
							}
						}
						catch
						{
						}
						if (!flag4)
						{
							for (int m = 1; m <= tbl.Cell(1, 1).Range.Paragraphs.Count; m++)
							{
								string text13 = (tbl.Cell(1, 1).Range.Paragraphs[m].Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
								if (!string.IsNullOrEmpty(text13))
								{
									string text14 = ConvertToUnsigned(text13).ToUpperInvariant();
									if (!text14.StartsWith("KINH GUI") && !text14.StartsWith("KINH TRINH") && !RegexPatterns.DirectRecipient.IsMatch(text13) && !IsDocNumberLine(text13) && (RegexPatterns.DispatchSubject.IsMatch(text13) || text14.StartsWith("V/V ") || text14.StartsWith("V/V:") || text14.StartsWith("V/V.")))
									{
										text10 = ((!string.IsNullOrEmpty(text10)) ? (text10 + "\r" + text13) : text13);
									}
								}
							}
						}
					}
					catch
					{
					}
				}
				string text15 = "";
				try
				{
					text15 = tbl.Cell(1, 1).Range.Text ?? "";
				}
				catch
				{
				}
				bool flag5 = false;
				string[] array = text15.Split(new char[3] { '\r', '\n', '\a' }, StringSplitOptions.RemoveEmptyEntries);
				for (int n = 0; n < array.Length; n++)
				{
					string text16 = array[n].Trim();
					if (text16.Length >= 23 && !IsDocNumberLine(text16) && !IsSeparatorLine(text16) && !IsAsteriskLine(text16))
					{
						flag5 = true;
						break;
					}
				}
				float col2Width;
				float col1Width;
				if (flag2)
				{
					float num4 = UnitConverter.MmToPt(80f);
					if (num3 < UnitConverter.MmToPt(160f))
					{
						num4 = UnitConverter.MmToPt(78f);
					}
					col2Width = num4;
					col1Width = num3 - col2Width;
					if (col1Width < UnitConverter.MmToPt(84f))
					{
						col1Width = UnitConverter.MmToPt(84f);
						col2Width = num3 - col1Width;
					}
				}
				else
				{
					float num5 = UnitConverter.MmToPt(106f);
					if (num3 >= UnitConverter.MmToPt(165f))
					{
						col2Width = num5;
						col1Width = num3 - col2Width;
						if (flag5 && col1Width < UnitConverter.MmToPt(60f))
						{
							col1Width = UnitConverter.MmToPt(60f);
							col2Width = num3 - col1Width;
						}
					}
					else if (num3 >= UnitConverter.MmToPt(158f))
					{
						col2Width = UnitConverter.MmToPt(105f);
						col1Width = num3 - col2Width;
					}
					else
					{
						col2Width = UnitConverter.MmToPt(104f);
						col1Width = num3 - col2Width;
					}
				}
				try
				{
					tbl.Rows.LeftIndent = 0f;
				}
				catch
				{
				}
				try
				{
					tbl.Rows.Alignment = WdRowAlignment.wdAlignRowLeft;
				}
				catch
				{
				}
				tbl.PreferredWidthType = WdPreferredWidthType.wdPreferredWidthPoints;
				tbl.PreferredWidth = col1Width + col2Width;
				try
				{
					tbl.Columns[1].Width = col1Width;
				}
				catch
				{
				}
				try
				{
					tbl.Columns[2].Width = col2Width;
				}
				catch
				{
				}
				tbl.LeftPadding = 0f;
				tbl.RightPadding = 0f;
				tbl.TopPadding = 0f;
				tbl.BottomPadding = 0f;
				try
				{
					tbl.AllowAutoFit = false;
					tbl.AutoFitBehavior(WdAutoFitBehavior.wdAutoFitFixed);
				}
				catch
				{
				}
				for (int num6 = 1; num6 <= tbl.Rows.Count; num6++)
				{
					if (tbl.Rows[num6].Cells.Count >= 2)
					{
						try
						{
							tbl.Rows[num6].Cells[1].LeftPadding = 0f;
							tbl.Rows[num6].Cells[1].RightPadding = 0f;
							tbl.Rows[num6].Cells[1].TopPadding = 0f;
							tbl.Rows[num6].Cells[1].BottomPadding = 0f;
							tbl.Rows[num6].Cells[2].LeftPadding = 0f;
							tbl.Rows[num6].Cells[2].RightPadding = 0f;
							tbl.Rows[num6].Cells[2].TopPadding = 0f;
							tbl.Rows[num6].Cells[2].BottomPadding = 0f;
							tbl.Rows[num6].Cells[1].Width = col1Width;
							tbl.Rows[num6].Cells[2].Width = col2Width;
						}
						catch
						{
						}
					}
				}
				Cell cell2 = tbl.Cell(1, 1);
				cell2.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				cell2.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				cell2.Range.ParagraphFormat.SpaceBefore = 0f;
				cell2.Range.ParagraphFormat.SpaceAfter = 0f;
				cell2.Range.ParagraphFormat.FirstLineIndent = 0f;
				cell2.Range.ParagraphFormat.LeftIndent = 0f;
				cell2.Range.ParagraphFormat.RightIndent = 0f;
				cell2.Range.Font.Name = "Times New Roman";
				int count = cell2.Range.Paragraphs.Count;
				int num7 = -1;
				int num8 = -1;
				int num9 = -1;
				List<int> list4 = new List<int>();
				List<string> list5 = new List<string>();
				List<bool> list6 = new List<bool>();
				string text17 = "";
				for (int num10 = 1; num10 <= count; num10++)
				{
					Paragraph paragraph2 = cell2.Range.Paragraphs[num10];
					string text18 = (paragraph2.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
					if (IsDocNumberLine(text18))
					{
						num7 = num10;
						text17 = text18;
					}
					else if (IsAsteriskLine(text18))
					{
						num8 = num10;
					}
					else if (IsSeparatorLine(text18))
					{
						num9 = num10;
					}
					else if (text18.Length > 0)
					{
						list4.Add(num10);
						list5.Add(text18);
						bool item = false;
						try
						{
							item = paragraph2.Range.Font.Bold != 0 && paragraph2.Range.Font.Bold != 9999999;
						}
						catch
						{
						}
						list6.Add(item);
					}
				}
				RulePackConfig rulePackConfig = profile?.CustomConfig;
				string a = ((rulePackConfig != null && !string.IsNullOrWhiteSpace(rulePackConfig.AgencySeparatorStyle)) ? rulePackConfig.AgencySeparatorStyle.Trim() : ((!flag2) ? "SolidLine" : (RulePackTraits.IsYouthUnion(rulePack) ? "ThreeAsterisks" : "Asterisk")));
				bool flag6 = string.Equals(a, "Asterisk", StringComparison.OrdinalIgnoreCase) || string.Equals(a, "ThreeAsterisks", StringComparison.OrdinalIgnoreCase);
				string text19 = (string.Equals(a, "ThreeAsterisks", StringComparison.OrdinalIgnoreCase) ? "***" : (string.Equals(a, "Asterisk", StringComparison.OrdinalIgnoreCase) ? "*" : RulePackTraits.GetAgencySeparator(rulePack)));
				bool flag7 = false;
				try
				{
					flag7 = HnaVB.WordEngine.Interop.DocMark.Is(tbl.Title, "HNA_HeaderTemplate");
				}
				catch
				{
				}
				if (!flag7 || list5.Count >= 5)
				{
					list5 = ConsolidateAgencyLinesToTwo(list5);
				}
				if (list6.Count != list5.Count)
				{
					list6 = null;
				}
				if (!flag6)
				{
					int upper = HnaVB.Core.Serialization.KieuBridge.BreakAgency(ref list5, rulePackConfig);
					if (upper > 0)
					{
						list6 = list5.Select((string _, int i) => i >= upper || upper == list5.Count).ToList();        // dòng của cơ quan ban hành: sau tên cơ quan cấp trên
					}
				}
				if (!flag6 && list5.Count > 0)
				{
					try
					{
						List<string> list7 = new List<string>();
						for (int num11 = 0; num11 < list5.Count; num11++)
						{
							list7.Add(list5[num11]);
						}
						if (!string.IsNullOrEmpty(text17) && tbl.Rows.Count == 1)
						{
							list7.Add(NormalizeDocNumber(text17, rulePack));
						}
						cell2.Range.Text = string.Join("\r", list7);
						count = cell2.Range.Paragraphs.Count;
						list4.Clear();
						for (int num12 = 1; num12 <= list5.Count; num12++)
						{
							list4.Add(num12);
						}
						num9 = -1;
						num7 = ((!string.IsNullOrEmpty(text17) && tbl.Rows.Count == 1) ? (list5.Count + 1) : (-1));
					}
					catch
					{
					}
				}
				else if (flag6 && num8 <= 0 && list5.Count > 0)
				{
					try
					{
						List<string> list8 = new List<string>();
						for (int num13 = 0; num13 < list5.Count; num13++)
						{
							list8.Add(list5[num13]);
						}
						list8.Add(text19);
						if (!string.IsNullOrEmpty(text17))
						{
							list8.Add(NormalizeDocNumber(text17, rulePack));
						}
						cell2.Range.Text = string.Join("\r", list8);
						count = cell2.Range.Paragraphs.Count;
						list4.Clear();
						for (int num14 = 1; num14 <= list5.Count; num14++)
						{
							list4.Add(num14);
						}
						num8 = list5.Count + 1;
						num7 = ((!string.IsNullOrEmpty(text17)) ? (list5.Count + 2) : (-1));
					}
					catch
					{
					}
				}
				HashSet<int> hashSet = IdentifyIssuingAgencyParaIndices(cell2, list4, list6);
				ComponentStyle componentStyle = profile?.GetComponentStyle(SemanticRole.IssuingAgency);
				ComponentStyle componentStyle2 = profile?.GetComponentStyle(SemanticRole.SuperiorAgency);
				ComponentStyle componentStyle3 = profile?.GetComponentStyle(SemanticRole.DocumentNumber);
				ComponentStyle componentStyle4 = profile?.GetComponentStyle(SemanticRole.DocumentDate);
				if (flag6)
				{
					for (int num15 = 1; num15 <= cell2.Range.Paragraphs.Count; num15++)
					{
						Paragraph paragraph3 = cell2.Range.Paragraphs[num15];
						string text20 = (paragraph3.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
						paragraph3.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph3.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph3.Format.FirstLineIndent = 0f;
						paragraph3.Format.LeftIndent = 0f;
						paragraph3.Format.RightIndent = 0f;
						paragraph3.Format.SpaceBefore = 0f;
						paragraph3.Format.SpaceAfter = 0f;
						paragraph3.Range.Font.Name = "Times New Roman";
						paragraph3.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						try
						{
							paragraph3.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						if (num15 == num7)
						{
							paragraph3.Range.Text = NormalizeDocNumber(text20, rulePack) + "\r";
							paragraph3.Range.Font.Size = componentStyle3?.SizePt ?? 14f;
							paragraph3.Range.Font.Bold = ((componentStyle3 != null) ? (componentStyle3.Bold ? (-1) : 0) : 0);
							paragraph3.Range.Font.Italic = ((componentStyle3 != null) ? (componentStyle3.Italic ? (-1) : 0) : 0);
						}
						else if (num15 == num8 || IsAsteriskLine(text20))
						{
							if (text20 != text19)
							{
								paragraph3.Range.Text = text19 + "\r";
							}
							paragraph3.Range.Font.Size = 14f;
							paragraph3.Range.Font.Bold = 0;
							paragraph3.Range.Font.Italic = 0;
						}
						else if (hashSet.Contains(num15))
						{
							paragraph3.Range.Font.Size = componentStyle?.SizePt ?? 14f;
							paragraph3.Range.Font.Bold = ((componentStyle == null) ? (-1) : (componentStyle.Bold ? (-1) : 0));
							paragraph3.Range.Font.Italic = ((componentStyle != null) ? (componentStyle.Italic ? (-1) : 0) : 0);
						}
						else if (list4.Contains(num15))
						{
							paragraph3.Range.Font.Size = componentStyle2?.SizePt ?? 14f;
							paragraph3.Range.Font.Bold = ((componentStyle2 != null) ? (componentStyle2.Bold ? (-1) : 0) : 0);
							paragraph3.Range.Font.Italic = ((componentStyle2 != null) ? (componentStyle2.Italic ? (-1) : 0) : 0);
						}
						else if (text20.Length == 0)
						{
							try
							{
								paragraph3.Range.Text = "";
							}
							catch
							{
							}
						}
					}
				}
				else
				{
					float size = componentStyle?.SizePt ?? 13f;
					for (int num16 = 1; num16 <= cell2.Range.Paragraphs.Count; num16++)
					{
						Paragraph paragraph4 = cell2.Range.Paragraphs[num16];
						string text21 = (paragraph4.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
						if (text21.Replace("-", "").Replace("—", "").Replace("_", "")
							.Replace("*", "")
							.Replace(" ", "")
							.Replace("–", "")
							.Replace("–", "")
							.Replace("―", "")
							.Replace("─", "")
							.Replace("―", "")
							.Replace("─", "")
							.Length == 0 && num16 != num7 && !hashSet.Contains(num16) && num16 != num9 && !IsSeparatorLine(text21))
						{
							try
							{
								paragraph4.Range.Text = "";
							}
							catch
							{
							}
							continue;
						}
						paragraph4.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph4.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph4.Format.FirstLineIndent = 0f;
						paragraph4.Format.LeftIndent = 0f;
						paragraph4.Format.RightIndent = 0f;
						paragraph4.Format.SpaceBefore = 0f;
						paragraph4.Format.SpaceAfter = 0f;
						paragraph4.Range.Font.Name = "Times New Roman";
						paragraph4.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						try
						{
							paragraph4.Range.ParagraphFormat.Borders.Enable = 0;
							paragraph4.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph4.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph4.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						if (num16 == num7)
						{
							paragraph4.Range.Text = NormalizeDocNumber(text21, rulePack) + "\r";
							paragraph4.Range.Font.Size = componentStyle3?.SizePt ?? 14f;
							paragraph4.Range.Font.Bold = ((componentStyle3 != null) ? (componentStyle3.Bold ? (-1) : 0) : 0);
							paragraph4.Range.Font.Italic = ((componentStyle3 != null) ? (componentStyle3.Italic ? (-1) : 0) : 0);
						}
						else if (num16 == num9 || IsSeparatorLine(text21))
						{
							try
							{
								paragraph4.Range.Text = "";
							}
							catch
							{
							}
						}
						else if (hashSet.Contains(num16))
						{
							paragraph4.Range.Font.Size = size;
							paragraph4.Range.Font.Bold = ((componentStyle == null) ? (-1) : (componentStyle.Bold ? (-1) : 0));
							paragraph4.Range.Font.Italic = ((componentStyle != null) ? (componentStyle.Italic ? (-1) : 0) : 0);
						}
						else if (list4.Contains(num16))
						{
							paragraph4.Range.Font.Size = componentStyle2?.SizePt ?? 13f;
							paragraph4.Range.Font.Bold = ((componentStyle2 != null) ? (componentStyle2.Bold ? (-1) : 0) : 0);
							paragraph4.Range.Font.Italic = ((componentStyle2 != null) ? (componentStyle2.Italic ? (-1) : 0) : 0);
						}
					}
				}
				Cell cell3 = tbl.Cell(1, 2);
				cell3.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				cell3.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				cell3.Range.ParagraphFormat.SpaceBefore = 0f;
				cell3.Range.ParagraphFormat.SpaceAfter = 0f;
				cell3.Range.ParagraphFormat.FirstLineIndent = 0f;
				cell3.Range.ParagraphFormat.LeftIndent = 0f;
				cell3.Range.ParagraphFormat.RightIndent = 0f;
				cell3.Range.Font.Name = "Times New Roman";
				string text22 = (cell3.Range.Text ?? "").Replace("\a", "");
				if (text22.Contains("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT") || text22.Contains("CONG HOA XA HOI CHU NGHIA VIET"))
				{
					string text23 = Regex.Replace(text22, "(CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT|CONG HOA XA HOI CHU NGHIA VIET)\\s*[\\r\\n\\v]+\\s*NAM", "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", RegexOptions.IgnoreCase);
					if (text23 != text22)
					{
						cell3.Range.Text = text23;
					}
				}
				int count2 = cell3.Range.Paragraphs.Count;
				int num17 = -1;
				for (int num18 = 1; num18 <= count2; num18++)
				{
					string text24 = ConvertToUnsigned((cell3.Range.Paragraphs[num18].Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim()).ToUpperInvariant();
					if (IsHeaderDateText(text24))
					{
						num17 = num18;
						break;
					}
				}
				bool num19 = ((rulePackConfig == null) ? (!flag2) : (rulePackConfig.HasTieuNgu && !string.IsNullOrWhiteSpace(rulePackConfig.TieuNguText)));
				string text25 = ((rulePackConfig != null && !string.IsNullOrWhiteSpace(rulePackConfig.RightHeaderTitle)) ? rulePackConfig.RightHeaderTitle.Trim() : (flag2 ? RulePackTraits.GetOrganizationHeaderText(rulePack) : "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"));
				string text26 = ((rulePackConfig != null && !string.IsNullOrWhiteSpace(rulePackConfig.TieuNguText)) ? rulePackConfig.TieuNguText.Trim() : "Độc lập - Tự do - Hạnh phúc");
				float size2 = rulePackConfig?.SizeQuocHieu ?? (flag2 ? (profile?.GetComponentStyle(SemanticRole.PartyHeader)?.SizePt ?? 15f) : (profile?.GetComponentStyle(SemanticRole.NationalHeader)?.SizePt ?? 13f));
				int bold = ((rulePackConfig == null) ? (-1) : (rulePackConfig.BoldQuocHieu ? (-1) : 0));
				int italic = ((rulePackConfig != null) ? (rulePackConfig.ItalicQuocHieu ? (-1) : 0) : 0);
				float size3 = rulePackConfig?.SizeTieuNgu ?? profile?.GetComponentStyle(SemanticRole.Motto)?.SizePt ?? 13f;
				int bold2 = ((rulePackConfig == null) ? (-1) : (rulePackConfig.BoldTieuNgu ? (-1) : 0));
				int italic2 = ((rulePackConfig != null) ? (rulePackConfig.ItalicTieuNgu ? (-1) : 0) : 0);
				string text27 = ((rulePackConfig != null && string.Equals(rulePackConfig.RightHeaderLineStyle, "Asterisk", StringComparison.OrdinalIgnoreCase)) ? "*" : ((rulePackConfig != null && string.Equals(rulePackConfig.RightHeaderLineStyle, "ThreeAsterisks", StringComparison.OrdinalIgnoreCase)) ? "***" : null));
				if (!num19)
				{
					if (tbl.Rows.Count >= 2)
					{
						cell3.Range.Text = ((!string.IsNullOrEmpty(text27)) ? (text25 + "\r" + text27) : text25);
						cell3.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						cell3.Range.ParagraphFormat.FirstLineIndent = 0f;
						cell3.Range.ParagraphFormat.LeftIndent = 0f;
						cell3.Range.ParagraphFormat.RightIndent = 0f;
						cell3.Range.ParagraphFormat.SpaceBefore = 0f;
						cell3.Range.ParagraphFormat.SpaceAfter = 0f;
						cell3.Range.Font.Name = "Times New Roman";
						cell3.Range.Font.Size = size2;
						cell3.Range.Font.Bold = bold;
						cell3.Range.Font.Italic = italic;
						cell3.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						if (!string.IsNullOrEmpty(text27) && cell3.Range.Paragraphs.Count >= 2)
						{
							cell3.Range.Paragraphs[2].Range.Font.Size = 14f;
							cell3.Range.Paragraphs[2].Range.Font.Bold = 0;
							cell3.Range.Paragraphs[2].Range.Font.Italic = 0;
						}
					}
					else
					{
						for (int num20 = 1; num20 <= cell3.Range.Paragraphs.Count; num20++)
						{
							Paragraph paragraph5 = cell3.Range.Paragraphs[num20];
							string text28 = (paragraph5.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
							string text29 = ConvertToUnsigned(text28).ToUpperInvariant();
							paragraph5.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
							paragraph5.Format.FirstLineIndent = 0f;
							paragraph5.Format.LeftIndent = 0f;
							paragraph5.Format.RightIndent = 0f;
							paragraph5.Format.SpaceBefore = 0f;
							paragraph5.Format.SpaceAfter = 0f;
							paragraph5.Range.Font.Name = "Times New Roman";
							if (num20 == num17 || (IsHeaderDateText(text29)))
							{
								if (!text28.Contains("ngày"))
								{
									paragraph5.Range.Text = NormalizeDocDate(text28);
								}
								paragraph5.Range.Font.Size = componentStyle4?.SizePt ?? 14f;
								paragraph5.Range.Font.Bold = ((componentStyle4 != null) ? (componentStyle4.Bold ? (-1) : 0) : 0);
								paragraph5.Range.Font.Italic = ((componentStyle4 == null) ? (-1) : (componentStyle4.Italic ? (-1) : 0));
								paragraph5.Range.Font.Underline = WdUnderline.wdUnderlineNone;
							}
							else if (num20 == 1 || ContainsOrganizationTitle(text29))
							{
								if (text28 != text25)
								{
									paragraph5.Range.Text = text25;
								}
								paragraph5.Range.Font.Size = size2;
								paragraph5.Range.Font.Bold = bold;
								paragraph5.Range.Font.Italic = italic;
								paragraph5.Range.Font.Underline = WdUnderline.wdUnderlineNone;
							}
							else if (text28.Length == 0)
							{
								paragraph5.Range.Font.Size = 6f;
								paragraph5.Range.Font.Underline = WdUnderline.wdUnderlineNone;
							}
						}
					}
				}
				else if (tbl.Rows.Count >= 2)
				{
					cell3.Range.Text = ((!string.IsNullOrEmpty(text27)) ? (text25 + "\r" + text26 + "\r" + text27) : (text25 + "\r" + text26));
					if (cell3.Range.Paragraphs.Count >= 1)
					{
						Paragraph paragraph6 = cell3.Range.Paragraphs[1];
						paragraph6.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph6.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph6.Format.FirstLineIndent = 0f;
						paragraph6.Format.LeftIndent = 0f;
						paragraph6.Format.RightIndent = 0f;
						paragraph6.Format.SpaceBefore = 0f;
						paragraph6.Format.SpaceAfter = 0f;
						paragraph6.Range.Font.Name = "Times New Roman";
						paragraph6.Range.Font.Size = size2;
						paragraph6.Range.Font.Bold = bold;
						paragraph6.Range.Font.Italic = italic;
						paragraph6.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						if (col2Width < UnitConverter.MmToPt(103f))
						{
							try
							{
								paragraph6.Range.Font.Scaling = 98;
							}
							catch
							{
							}
						}
						else
						{
							try
							{
								paragraph6.Range.Font.Scaling = 100;
							}
							catch
							{
							}
						}
						try
						{
							paragraph6.Range.ParagraphFormat.Borders.Enable = 0;
						}
						catch
						{
						}
						try
						{
							paragraph6.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						try
						{
							paragraph6.Range.NoProofing = -1;
						}
						catch
						{
						}
					}
					if (cell3.Range.Paragraphs.Count >= 2)
					{
						Paragraph paragraph7 = cell3.Range.Paragraphs[2];
						paragraph7.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph7.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph7.Format.FirstLineIndent = 0f;
						paragraph7.Format.LeftIndent = 0f;
						paragraph7.Format.RightIndent = 0f;
						paragraph7.Format.SpaceBefore = 0f;
						paragraph7.Format.SpaceAfter = 0f;
						paragraph7.Range.Font.Name = "Times New Roman";
						paragraph7.Range.Font.Size = size3;
						paragraph7.Range.Font.Bold = bold2;
						paragraph7.Range.Font.Italic = italic2;
						paragraph7.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						try
						{
							paragraph7.Range.ParagraphFormat.Borders.Enable = 0;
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
							paragraph7.Range.NoProofing = -1;
						}
						catch
						{
						}
					}
					if (!string.IsNullOrEmpty(text27) && cell3.Range.Paragraphs.Count >= 3)
					{
						cell3.Range.Paragraphs[3].Range.Font.Size = 14f;
						cell3.Range.Paragraphs[3].Range.Font.Bold = 0;
						cell3.Range.Paragraphs[3].Range.Font.Italic = 0;
					}
				}
				else
				{
					string text30 = "";
					if (num17 > 0 && num17 <= cell3.Range.Paragraphs.Count)
					{
						string text31 = (cell3.Range.Paragraphs[num17].Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
						if (!string.IsNullOrEmpty(text31))
						{
							text30 = NormalizeDocDate(text31);
						}
					}
					if (!string.IsNullOrEmpty(text30))
					{
						cell3.Range.Text = text25 + "\r" + text26 + "\r" + text30;
					}
					else
					{
						cell3.Range.Text = text25 + "\r" + text26;
					}
					if (cell3.Range.Paragraphs.Count >= 1)
					{
						Paragraph paragraph8 = cell3.Range.Paragraphs[1];
						paragraph8.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph8.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph8.Format.FirstLineIndent = 0f;
						paragraph8.Format.LeftIndent = 0f;
						paragraph8.Format.RightIndent = 0f;
						paragraph8.Format.SpaceBefore = 0f;
						paragraph8.Format.SpaceAfter = 0f;
						paragraph8.Range.Font.Name = "Times New Roman";
						paragraph8.Range.Font.Size = size2;
						paragraph8.Range.Font.Bold = bold;
						paragraph8.Range.Font.Italic = italic;
						paragraph8.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						if (col2Width < UnitConverter.MmToPt(105f))
						{
							try
							{
								paragraph8.Range.Font.Scaling = 97;
							}
							catch
							{
							}
						}
						else
						{
							try
							{
								paragraph8.Range.Font.Scaling = 100;
							}
							catch
							{
							}
						}
						try
						{
							paragraph8.Range.ParagraphFormat.Borders.Enable = 0;
						}
						catch
						{
						}
						try
						{
							paragraph8.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						try
						{
							paragraph8.Range.NoProofing = -1;
						}
						catch
						{
						}
					}
					if (cell3.Range.Paragraphs.Count >= 2)
					{
						Paragraph paragraph9 = cell3.Range.Paragraphs[2];
						paragraph9.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph9.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph9.Format.FirstLineIndent = 0f;
						paragraph9.Format.LeftIndent = 0f;
						paragraph9.Format.RightIndent = 0f;
						paragraph9.Format.SpaceBefore = 0f;
						paragraph9.Format.SpaceAfter = 0f;
						paragraph9.Range.Font.Name = "Times New Roman";
						paragraph9.Range.Font.Size = size3;
						paragraph9.Range.Font.Bold = bold2;
						paragraph9.Range.Font.Italic = italic2;
						paragraph9.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						try
						{
							paragraph9.Range.ParagraphFormat.Borders.Enable = 0;
						}
						catch
						{
						}
						try
						{
							paragraph9.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						try
						{
							paragraph9.Range.NoProofing = -1;
						}
						catch
						{
						}
					}
					if (cell3.Range.Paragraphs.Count >= 3)
					{
						Paragraph paragraph10 = cell3.Range.Paragraphs[3];
						paragraph10.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph10.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph10.Format.FirstLineIndent = 0f;
						paragraph10.Format.LeftIndent = 0f;
						paragraph10.Format.RightIndent = 0f;
						paragraph10.Format.SpaceBefore = 0f;
						paragraph10.Format.SpaceAfter = 0f;
						paragraph10.Range.Font.Name = "Times New Roman";
						paragraph10.Range.Font.Size = componentStyle4?.SizePt ?? ((rulePack == RulePackType.TT68_2023_BQP) ? 13f : 14f);
						paragraph10.Range.Font.Bold = ((componentStyle4 != null) ? (componentStyle4.Bold ? (-1) : 0) : 0);
						paragraph10.Range.Font.Italic = ((componentStyle4 == null) ? (-1) : (componentStyle4.Italic ? (-1) : 0));
						paragraph10.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						try
						{
							paragraph10.Range.ParagraphFormat.Borders.Enable = 0;
						}
						catch
						{
						}
						try
						{
							paragraph10.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						try
						{
							paragraph10.Range.NoProofing = -1;
						}
						catch
						{
						}
					}
				}
				if (tbl.Rows.Count >= 2)
				{
					Cell cell4 = tbl.Cell(2, 1);
					cell4.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					cell4.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					cell4.Range.ParagraphFormat.SpaceBefore = 12f;
					cell4.Range.ParagraphFormat.SpaceAfter = 0f;
					cell4.Range.ParagraphFormat.FirstLineIndent = 0f;
					cell4.Range.ParagraphFormat.LeftIndent = 0f;
					cell4.Range.ParagraphFormat.RightIndent = 0f;
					cell4.Range.Font.Name = "Times New Roman";
					string text32 = "";
					string text33 = "";
					int num21 = -1;
					List<int> list9 = new List<int>();
					for (int num22 = 1; num22 <= cell4.Range.Paragraphs.Count; num22++)
					{
						string text34 = (cell4.Range.Paragraphs[num22].Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
						if (string.IsNullOrEmpty(text34))
						{
							continue;
						}
						string text35 = ConvertToUnsigned(text34).ToUpperInvariant();
						if (text35.StartsWith("KINH GUI") || text35.StartsWith("KINH TRINH") || RegexPatterns.DirectRecipient.IsMatch(text34) || IsSeparatorLine(text34) || IsAsteriskLine(text34))
						{
							continue;
						}
						if ((IsDocNumberLine(text34) || (string.IsNullOrEmpty(text32) && (text35.StartsWith("SO") || text35.Contains("/")) && !text35.StartsWith("V/V"))) && num21 < 0)
						{
							text32 = text34;
							num21 = num22;
						}
						else if (RegexPatterns.DispatchSubject.IsMatch(text34) || text35.StartsWith("V/V ") || text35.StartsWith("V/V:") || text35.StartsWith("V/V.") || list9.Count > 0)
						{
							text33 = ((!string.IsNullOrEmpty(text33)) ? (text33 + "\r" + text34) : text34);
							list9.Add(num22);
						}
						else if (!RegexPatterns.PartyAgency.IsMatch(text34) && !RegexPatterns.AdminAgency.IsMatch(text34) && !RegexPatterns.MilitaryAgency.IsMatch(text34) && !RegexPatterns.YouthUnionAgency.IsMatch(text34) && !text35.StartsWith("BCH ") && !text35.StartsWith("CHI BO") && !text35.StartsWith("DANG BO") && !text35.StartsWith("DANG UY") && !text35.StartsWith("CHI UY") && !text35.StartsWith("BAN ") && !text35.StartsWith("SO ") && !text35.StartsWith("PHONG ") && !text35.StartsWith("UY BAN") && !text35.StartsWith("HOI DONG"))
						{
							if (string.IsNullOrEmpty(text32))
							{
								text32 = text34;
								num21 = num22;
							}
							else
							{
								text33 = ((!string.IsNullOrEmpty(text33)) ? (text33 + "\r" + text34) : text34);
								list9.Add(num22);
							}
						}
					}
					if (string.IsNullOrEmpty(text32) && !string.IsNullOrEmpty(text17))
					{
						text32 = text17;
					}
					if (!string.IsNullOrEmpty(text10) && string.IsNullOrEmpty(text33))
					{
						text33 = text10;
					}
					string text36 = ((!string.IsNullOrEmpty(text32)) ? NormalizeDocNumber(text32, rulePack) : "");
					ComponentStyle componentStyle5 = profile?.GetComponentStyle(SemanticRole.DocumentNumber);
					ComponentStyle componentStyle6 = profile?.GetComponentStyle(SemanticRole.DispatchSubject);
					bool flag8 = num21 == 1 && list9.Count >= 1 && string.IsNullOrEmpty(text10) && cell4.Range.Paragraphs.Count >= 2;
					if (flag8)
					{
						Paragraph paragraph11 = cell4.Range.Paragraphs[1];
						if (paragraph11.Range.Text != null && !string.Equals(paragraph11.Range.Text.Replace("\r", "").Replace("\a", "").Trim(), text36, StringComparison.Ordinal))
						{
							UnderlineFormatter.SetParagraphTextSafe(paragraph11, text36);
							paragraph11 = cell4.Range.Paragraphs[1];
						}
						paragraph11.Range.Font.Name = "Times New Roman";
						paragraph11.Range.Font.Size = componentStyle5?.SizePt ?? 14f;
						paragraph11.Range.Font.Bold = ((componentStyle5 != null) ? (componentStyle5.Bold ? (-1) : 0) : 0);
						paragraph11.Range.Font.Italic = ((componentStyle5 != null) ? (componentStyle5.Italic ? (-1) : 0) : 0);
						paragraph11.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						paragraph11.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph11.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph11.Format.SpaceBeforeAuto = 0;
						paragraph11.Format.SpaceAfterAuto = 0;
						paragraph11.Format.SpaceBefore = 12f;
						paragraph11.Format.SpaceAfter = 0f;
						LegalFontSizeRange legalRange = LegalFontSizeStandards.GetLegalRange(rulePack, SemanticRole.DispatchSubject);
						for (int num23 = 2; num23 <= cell4.Range.Paragraphs.Count; num23++)
						{
							Paragraph paragraph12 = cell4.Range.Paragraphs[num23];
							paragraph12.Range.Font.Name = "Times New Roman";
							float size4 = paragraph12.Range.Font.Size;
							if (size4 <= 0f || size4 > 100f || size4 < (float)legalRange.Min - 0.1f || size4 > (float)legalRange.Max + 0.1f)
							{
								paragraph12.Range.Font.Size = componentStyle6?.SizePt ?? ((float)legalRange.Default);
							}
							int bold3 = paragraph12.Range.Font.Bold;
							int italic3 = paragraph12.Range.Font.Italic;
							if (bold3 == 0 && italic3 == 0 && componentStyle6 != null && (componentStyle6.Bold || componentStyle6.Italic))
							{
								paragraph12.Range.Font.Bold = (componentStyle6.Bold ? (-1) : 0);
								paragraph12.Range.Font.Italic = (componentStyle6.Italic ? (-1) : 0);
							}
							paragraph12.Range.Font.Underline = WdUnderline.wdUnderlineNone;
							if (paragraph12.Format.Alignment != WdParagraphAlignment.wdAlignParagraphLeft && paragraph12.Format.Alignment != WdParagraphAlignment.wdAlignParagraphCenter)
							{
								paragraph12.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
							}
							paragraph12.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
							paragraph12.Format.SpaceBeforeAuto = 0;
							paragraph12.Format.SpaceAfterAuto = 0;
							paragraph12.Format.SpaceBefore = ((num23 == 2) ? 6f : 0f);
							paragraph12.Format.SpaceAfter = 0f;
						}
					}
					else if (!string.IsNullOrEmpty(text33))
					{
						cell4.Range.Text = text36 + "\r" + text33;
						if (cell4.Range.Paragraphs.Count >= 2)
						{
							Paragraph paragraph13 = cell4.Range.Paragraphs[1];
							paragraph13.Range.Font.Name = "Times New Roman";
							paragraph13.Range.Font.Size = componentStyle5?.SizePt ?? 14f;
							paragraph13.Range.Font.Bold = ((componentStyle5 != null) ? (componentStyle5.Bold ? (-1) : 0) : 0);
							paragraph13.Range.Font.Italic = ((componentStyle5 != null) ? (componentStyle5.Italic ? (-1) : 0) : 0);
							paragraph13.Range.Font.Underline = WdUnderline.wdUnderlineNone;
							paragraph13.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
							paragraph13.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
							paragraph13.Format.SpaceBeforeAuto = 0;
							paragraph13.Format.SpaceAfterAuto = 0;
							paragraph13.Format.SpaceBefore = 12f;
							paragraph13.Format.SpaceAfter = 0f;
							for (int num24 = 2; num24 <= cell4.Range.Paragraphs.Count; num24++)
							{
								Paragraph paragraph14 = cell4.Range.Paragraphs[num24];
								paragraph14.Range.Font.Name = "Times New Roman";
								paragraph14.Range.Font.Size = componentStyle6?.SizePt ?? 12f;
								paragraph14.Range.Font.Bold = ((componentStyle6 != null) ? (componentStyle6.Bold ? (-1) : 0) : 0);
								paragraph14.Range.Font.Italic = ((componentStyle6 == null) ? (flag2 ? (-1) : 0) : (componentStyle6.Italic ? (-1) : 0));
								paragraph14.Range.Font.Underline = WdUnderline.wdUnderlineNone;
								paragraph14.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
								paragraph14.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
								paragraph14.Format.SpaceBeforeAuto = 0;
								paragraph14.Format.SpaceAfterAuto = 0;
								paragraph14.Format.SpaceBefore = ((num24 == 2) ? 6f : 0f);
								paragraph14.Format.SpaceAfter = 0f;
							}
						}
					}
					else
					{
						cell4.Range.Text = text36;
						cell4.Range.Font.Name = "Times New Roman";
						cell4.Range.Font.Size = componentStyle5?.SizePt ?? 14f;
						cell4.Range.Font.Bold = ((componentStyle5 != null) ? (componentStyle5.Bold ? (-1) : 0) : 0);
						cell4.Range.Font.Italic = ((componentStyle5 != null) ? (componentStyle5.Italic ? (-1) : 0) : 0);
						cell4.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						cell4.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						cell4.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						cell4.Range.ParagraphFormat.SpaceBeforeAuto = 0;
						cell4.Range.ParagraphFormat.SpaceAfterAuto = 0;
						cell4.Range.ParagraphFormat.SpaceBefore = 12f;
						cell4.Range.ParagraphFormat.SpaceAfter = 0f;
					}
					int num25 = 0;
					foreach (Paragraph paragraph21 in cell4.Range.Paragraphs)
					{
						num25++;
						if (!flag8 || num25 < 2 || paragraph21.Format.Alignment != WdParagraphAlignment.wdAlignParagraphLeft)
						{
							paragraph21.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						}
						paragraph21.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph21.Format.SpaceBeforeAuto = 0;
						paragraph21.Format.SpaceAfterAuto = 0;
						ParagraphFormat format = paragraph21.Format;
						float spaceBefore;
						switch (num25)
						{
						default:
							spaceBefore = 0f;
							break;
						case 2:
							spaceBefore = 6f;
							break;
						case 1:
							spaceBefore = 12f;
							break;
						}
						format.SpaceBefore = spaceBefore;
						paragraph21.Format.SpaceAfter = 0f;
						paragraph21.Format.FirstLineIndent = 0f;
						paragraph21.Format.LeftIndent = 0f;
						paragraph21.Format.RightIndent = 0f;
						paragraph21.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						paragraph21.Range.ParagraphFormat.Borders.Enable = 0;
						try
						{
							paragraph21.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph21.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph21.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
					}
					Cell cell5 = tbl.Cell(2, 2);
					cell5.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					cell5.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					cell5.Range.ParagraphFormat.SpaceBeforeAuto = 0;
					cell5.Range.ParagraphFormat.SpaceAfterAuto = 0;
					cell5.Range.ParagraphFormat.SpaceBefore = 12f;
					cell5.Range.ParagraphFormat.SpaceAfter = 0f;
					cell5.Range.ParagraphFormat.FirstLineIndent = 0f;
					cell5.Range.ParagraphFormat.LeftIndent = 0f;
					cell5.Range.ParagraphFormat.RightIndent = 0f;
					cell5.Range.Font.Name = "Times New Roman";
					cell5.Range.Font.Size = componentStyle4?.SizePt ?? ((rulePack == RulePackType.TT68_2023_BQP) ? 13f : 14f);
					cell5.Range.Font.Bold = ((componentStyle4 != null) ? (componentStyle4.Bold ? (-1) : 0) : 0);
					cell5.Range.Font.Italic = ((componentStyle4 == null) ? (-1) : (componentStyle4.Italic ? (-1) : 0));
					cell5.Range.Font.Underline = WdUnderline.wdUnderlineNone;
					string text37 = (cell5.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
					if (IsSeparatorLine(text37))
					{
						text37 = "";
						try
						{
							cell5.Range.Text = "";
						}
						catch
						{
						}
					}
					if (!string.IsNullOrEmpty(text37))
					{
						cell5.Range.Text = NormalizeDocDate(text37);
						cell5.Range.Font.Size = componentStyle4?.SizePt ?? ((rulePack == RulePackType.TT68_2023_BQP) ? 13f : 14f);
						cell5.Range.Font.Bold = ((componentStyle4 != null) ? (componentStyle4.Bold ? (-1) : 0) : 0);
						cell5.Range.Font.Italic = ((componentStyle4 == null) ? (-1) : (componentStyle4.Italic ? (-1) : 0));
						cell5.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						cell5.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						cell5.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						cell5.Range.ParagraphFormat.SpaceBeforeAuto = 0;
						cell5.Range.ParagraphFormat.SpaceAfterAuto = 0;
						cell5.Range.ParagraphFormat.SpaceBefore = 12f;
						cell5.Range.ParagraphFormat.SpaceAfter = 0f;
					}
					foreach (Paragraph paragraph22 in cell5.Range.Paragraphs)
					{
						paragraph22.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph22.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph22.Format.SpaceBeforeAuto = 0;
						paragraph22.Format.SpaceAfterAuto = 0;
						paragraph22.Format.SpaceBefore = 12f;
						paragraph22.Format.SpaceAfter = 0f;
						paragraph22.Format.FirstLineIndent = 0f;
						paragraph22.Format.LeftIndent = 0f;
						paragraph22.Format.RightIndent = 0f;
						paragraph22.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						paragraph22.Range.ParagraphFormat.Borders.Enable = 0;
						try
						{
							paragraph22.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph22.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph22.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
					}
				}
				try
				{
					for (int num26 = 1; num26 <= tbl.Rows.Count; num26++)
					{
						try
						{
							tbl.Rows[num26].HeightRule = WdRowHeightRule.wdRowHeightAuto;
						}
						catch
						{
						}
					}
					foreach (Paragraph paragraph23 in tbl.Cell(1, 1).Range.Paragraphs)
					{
						paragraph23.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph23.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph23.Format.SpaceBeforeAuto = 0;
						paragraph23.Format.SpaceAfterAuto = 0;
						paragraph23.Format.SpaceBefore = 0f;
						paragraph23.Format.SpaceAfter = 0f;
						paragraph23.Format.FirstLineIndent = 0f;
						paragraph23.Format.LeftIndent = 0f;
						paragraph23.Format.RightIndent = 0f;
						paragraph23.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						try
						{
							paragraph23.Range.ParagraphFormat.Borders.Enable = 0;
							paragraph23.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph23.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph23.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
					}
					foreach (Paragraph paragraph24 in tbl.Cell(1, 2).Range.Paragraphs)
					{
						paragraph24.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph24.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph24.Format.SpaceBeforeAuto = 0;
						paragraph24.Format.SpaceAfterAuto = 0;
						paragraph24.Format.SpaceBefore = 0f;
						paragraph24.Format.SpaceAfter = 0f;
						paragraph24.Format.FirstLineIndent = 0f;
						paragraph24.Format.LeftIndent = 0f;
						paragraph24.Format.RightIndent = 0f;
						paragraph24.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						try
						{
							paragraph24.Range.ParagraphFormat.Borders.Enable = 0;
							paragraph24.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph24.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph24.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
					}
				}
				catch
				{
				}
				ApplyAgencyAllCaps(tbl, profile);
				FitColumnsToContent(tbl, num3, ref col1Width, ref col2Width);
				UnderlineFormatter.EnsureHeaderShapeLines(tbl, rulePack, col1Width, col2Width, profile);
				try
				{
					Range range2 = tbl.Range;
					object Direction = WdCollapseDirection.wdCollapseEnd;
					range2.Collapse(ref Direction);
					if (range2.Paragraphs.Count >= 1 && range2.Tables.Count == 0)
					{
						Paragraph paragraph19 = range2.Paragraphs[1];
						try
						{
							paragraph19.Format.SpaceBeforeAuto = 0;
						}
						catch
						{
						}
						try
						{
							paragraph19.Format.SpaceAfterAuto = 0;
						}
						catch
						{
						}
						try
						{
							paragraph19.Range.ParagraphFormat.Borders.Enable = 0;
							paragraph19.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph19.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
							paragraph19.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
						}
						catch
						{
						}
						if (paragraph19.Format.SpaceBefore < 12f)
						{
							paragraph19.Format.SpaceBefore = 12f;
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

		public static Table RebuildHeaderCleanly(Document doc, HeaderData data, RulePackType rulePack, Table existingTable = null, ProfileModel profile = null, bool allowPlaceholders = false)
		{
			if (doc == null)
			{
				return null;
			}
			if (data == null)
			{
				data = ComponentDataExtractor.ExtractHeaderData(doc, existingTable, rulePack, allowPlaceholders);
			}
			int pos = 0;
			bool tableDeleted = false;
			if (existingTable != null)
			{
				if (HasVisualContent(doc, existingTable.Range, ignoreHorizontalLines: true))
				{
					FormatExistingHeaderTable(existingTable, rulePack, profile);
					return existingTable;
				}
				try
				{
					UnderlineFormatter.DeleteHeaderHorizontalLineShapes(doc, existingTable.Range);
					pos = existingTable.Range.Start;
					existingTable.Delete();
					tableDeleted = true;
				}
				catch
				{
				}
				try
				{
					int num = Math.Min(doc.Paragraphs.Count, 8);
					for (int i = 1; i <= num && i <= doc.Paragraphs.Count; i++)
					{
						Paragraph paragraph = doc.Paragraphs[i];
						if (paragraph.Range.Tables.Count != 0)
						{
							continue;
						}
						string text = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
							.Trim();
						if (!string.IsNullOrEmpty(text))
						{
							if (IsDocumentTitle(text))
							{
								break;
							}
							string text2 = ConvertToUnsigned(text).ToUpperInvariant();
							bool num2 = !string.IsNullOrEmpty(data.DateText) && (text == data.DateText.Trim() || (IsHeaderDateText(text2)));
							bool flag = !string.IsNullOrEmpty(data.DocNumber) && (text == data.DocNumber.Trim() || IsDocNumberLine(text));
							if (num2 || flag || IsSeparatorOrUnderlineParagraph(paragraph))
							{
								Range range = paragraph.Range;
								object Unit = Missing.Value;
								object Count = Missing.Value;
								range.Delete(ref Unit, ref Count);
								i--;
								num--;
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
				int num3 = Math.Min(doc.Paragraphs.Count, 12);
				int num4 = Math.Min(doc.Paragraphs.Count, 80);
				int num5 = -1;
				int num6 = 0;
				List<int> list = new List<int>();
				for (int j = 1; j <= num3; j++)
				{
					Paragraph paragraph2 = doc.Paragraphs[j];
					if (paragraph2.Range.Tables.Count > 0)
					{
						if (num3 < num4)
						{
							num3++;
						}
						continue;
					}
					string text3 = (paragraph2.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim();
					if (text3.Length <= 0)
					{
						continue;
					}
					string text4 = ConvertToUnsigned(text3).ToUpperInvariant();
					if (IsDocumentTitle(text4) || text4.StartsWith("KINH GUI") || text4.StartsWith("CAN CU") || Regex.IsMatch(text4, "^(DIEU\\s+\\d+|CHUONG\\s+[IVXLCDM\\d]+|[IVXLCDM]+\\.)\\b") || (text3.Length > 90 && (text3.EndsWith(".") || text3.EndsWith(";"))))
					{
						break;
					}
					bool num7 = text4.Contains("CONG HOA XA HOI") || ContainsOrganizationTitle(text4) || IsMottoLine(text4) || IsDocNumberLine(text3) || (IsHeaderDateText(text4)) || IsAsteriskLine(text3);
					bool flag2 = list.Count < 5 && (text3.Contains("\t") || text3.Contains("   ") || RegexPatterns.AdminAgency.IsMatch(text3) || RegexPatterns.PartyAgency.IsMatch(text3) || RegexPatterns.YouthUnionAgency.IsMatch(text3) || RegexPatterns.MilitaryAgency.IsMatch(text3) || RegexPatterns.DispatchSubject.IsMatch(text3) || text4.StartsWith("V/V ") || text4.StartsWith("V/V:"));
					bool flag3 = num6 > 0 && IsSeparatorLine(text3);
					if (num7 || flag2 || flag3)
					{
						if (num5 < 0)
						{
							num5 = j;
						}
						num6 = j;
						list.Add(j);
					}
				}
				if (num5 > 0 && num6 >= num5)
				{
					List<int> list2 = new List<int>();
					for (int k = num5; k <= num6 && k <= doc.Paragraphs.Count; k++)
					{
						if (doc.Paragraphs[k].Range.Tables.Count == 0)
						{
							list2.Add(k);
						}
					}
					foreach (int item in list2)
					{
						if (HasVisualContent(doc, doc.Paragraphs[item].Range, ignoreHorizontalLines: true))
						{
							return null;
						}
					}
					try
					{
						object Start = doc.Paragraphs[list2[0]].Range.Start;
						object End = doc.Paragraphs[list2[list2.Count - 1]].Range.End;
						Range comObj = doc.Range(ref Start, ref End);
						UnderlineFormatter.DeleteHeaderHorizontalLineShapes(doc, comObj);
						ComReleaser.Release(ref comObj);
					}
					catch
					{
					}
					try
					{
						pos = DeleteConsumedHeaderParagraphs(doc, list2);
					}
					catch
					{
					}
				}
			}
			int num8 = EnsureNotAdjacentToTable(doc, pos);
			object Start2 = num8;
			object End2 = num8;
			Range range2 = doc.Range(ref Start2, ref End2);
			Tables tables = doc.Tables;
			object DefaultTableBehavior = Missing.Value;
			object AutoFitBehavior = Missing.Value;
			Table table = tables.Add(range2, 2, 2, ref DefaultTableBehavior, ref AutoFitBehavior);
			table.Borders.Enable = 0;
			bool flag4 = RulePackTraits.UsesOrganizationHeader(rulePack);
			string text5 = "";
			List<string> list3 = null;
			int issuingStartIndex = 0;
			if (allowPlaceholders && string.IsNullOrEmpty(data.SuperiorAgency) && string.IsNullOrEmpty(data.IssuingAgency))
			{
				AgencyProfile agencyProfile = null;
				try
				{
					agencyProfile = new JsonProfileRepository().LoadPersonalization()?.GetSelectedAgency();
				}
				catch
				{
				}
				if (agencyProfile != null)
				{
					List<string> resolvedHeaderLines = agencyProfile.GetResolvedHeaderLines(out issuingStartIndex);
					if (resolvedHeaderLines != null && resolvedHeaderLines.Count > 0)
					{
						list3 = resolvedHeaderLines;
						data.SuperiorAgency = agencyProfile.ParentAgency ?? "";
						data.IssuingAgency = agencyProfile.AgencyName ?? "";
						if (string.IsNullOrEmpty(data.Location))
						{
							data.Location = agencyProfile.Location ?? "";
						}
						if (string.IsNullOrEmpty(data.DocNumber))
						{
							string text6 = ((!string.IsNullOrEmpty(agencyProfile.CodePrefix)) ? agencyProfile.CodePrefix : (RulePackTraits.IsYouthUnion(rulePack) ? "ĐTN" : (flag4 ? "ĐU" : "UBND")));
							data.DocNumber = (RulePackTraits.IsYouthUnion(rulePack) ? ("Số:     -.../" + text6) : (flag4 ? ("Số     -" + text6) : ("Số:       /" + text6)));
						}
						if (string.IsNullOrEmpty(data.DateText))
						{
							string text7 = ((!string.IsNullOrEmpty(agencyProfile.Location)) ? agencyProfile.Location.Trim() : "...");
							data.DateText = text7 + ", ngày       tháng       năm 20...";
						}
					}
				}
			}
			if (list3 != null && list3.Count > 0)
			{
				text5 = string.Join("\r\n", list3.ToArray());
			}
			else if (!string.IsNullOrEmpty(data.SuperiorAgency) && !string.IsNullOrEmpty(data.IssuingAgency))
			{
				text5 = data.SuperiorAgency + "\r\n" + data.IssuingAgency;
			}
			else if (!string.IsNullOrEmpty(data.IssuingAgency))
			{
				text5 = data.IssuingAgency;
			}
			else if (!string.IsNullOrEmpty(data.SuperiorAgency))
			{
				text5 = data.SuperiorAgency;
			}
			else if (allowPlaceholders)
			{
				text5 = (RulePackTraits.IsYouthUnion(rulePack) ? "TỈNH ĐOÀN...\r\nBCH ĐOÀN..." : (flag4 ? "TỈNH ỦY...\r\nĐẢNG ỦY..." : "CƠ QUAN CHỦ QUẢN...\r\nCƠ QUAN BAN HÀNH..."));
			}
			if (flag4 && !string.IsNullOrEmpty(text5))
			{
				text5 = text5 + "\r\n" + RulePackTraits.GetAgencySeparator(rulePack);
			}
			table.Cell(1, 1).Range.Text = text5;
			string text8 = ((!string.IsNullOrEmpty(data.DocNumber)) ? NormalizeDocNumber(data.DocNumber, rulePack) : (allowPlaceholders ? EmptyNumberPlaceholder(rulePack) : ""));
			if (!string.IsNullOrEmpty(data.DispatchSubject))
			{
				text8 = (string.IsNullOrEmpty(text8) ? data.DispatchSubject : (text8 + "\r\n" + data.DispatchSubject));
			}
			table.Cell(2, 1).Range.Text = text8;
			if (flag4)
			{
				table.Cell(1, 2).Range.Text = RulePackTraits.GetOrganizationHeaderText(rulePack);
			}
			else
			{
				table.Cell(1, 2).Range.Text = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\rĐộc lập - Tự do - Hạnh phúc";
			}
			table.Cell(2, 2).Range.Text = ((!string.IsNullOrEmpty(data.DateText)) ? NormalizeDocDate(data.DateText) : (allowPlaceholders ? "..., ngày ... tháng ... năm 20..." : ""));
			ResetInheritedFormatting(table);
			if (list3 != null && list3.Count > 0)
			{
				try
				{
					table.Title = "HNA_HeaderTemplate";
				}
				catch
				{
				}
				try
				{
					Range range3 = table.Cell(1, 1).Range;
					for (int l = 0; l < list3.Count && l + 1 <= range3.Paragraphs.Count; l++)
					{
						range3.Paragraphs[l + 1].Range.Font.Bold = ((l >= issuingStartIndex) ? (-1) : 0);
					}
				}
				catch
				{
				}
			}
			FormatExistingHeaderTable(table, rulePack, profile);
			try
			{
				Range range4 = table.Range;
				object Direction = WdCollapseDirection.wdCollapseEnd;
				range4.Collapse(ref Direction);
				if (doc.Paragraphs.Count == 0 || range4.End >= doc.Content.End - 2)
				{
					range4.InsertParagraphAfter();
				}
			}
			catch
			{
			}
			if (tableDeleted && data.RecipientLines.Count > 0)
			{
				// Bảng tiêu đề cũ có cả dòng «Kính gửi»: đặt lại thành đoạn văn ngay dưới bảng mới.
				try
				{
					object After = table.Range.End;
					Range range9 = doc.Range(ref After, ref After);
					range9.InsertBefore(string.Join("\r", data.RecipientLines.ToArray()) + "\r");
				}
				catch
				{
				}
			}
			return table;
		}

		public static Table AutoInsertMissingHeader(Document doc, RulePackType rulePack, ProfileModel profile = null, UserPersonalization personalization = null)
		{
			if (doc == null)
			{
				return null;
			}
			UserPersonalization userPersonalization = personalization;
			if (userPersonalization == null)
			{
				try
				{
					userPersonalization = new JsonProfileRepository().LoadPersonalization();
				}
				catch
				{
				}
			}
			AgencyProfile agency = userPersonalization?.GetSelectedAgency();
			ProfileModel profileModel = profile;
			if (profileModel == null)
			{
				switch (rulePack)
				{
				case RulePackType.HD05_VPTW:
					profileModel = HD05Rules.CreateProfile();
					break;
				case RulePackType.TT68_2023_BQP:
					profileModel = TT68Rules.CreateProfile();
					break;
				case RulePackType.HD29_TWDTN:
					profileModel = HD29Rules.CreateProfile();
					break;
				case RulePackType.CAND_TT26_BCA:
					profileModel = CANDRules.CreateProfile();
					break;
				case RulePackType.CONGDOAN_QD933_TLD:
					profileModel = CongDoanRules.CreateProfile();
					break;
				default:
					profileModel = ND30Rules.CreateProfile();
					break;
				}
			}
			return NationalHeaderBuilder.InsertOrUpdateHeaderTable(doc, profileModel, agency, null, null, skipExistingSearch: true);
		}
	}
}
