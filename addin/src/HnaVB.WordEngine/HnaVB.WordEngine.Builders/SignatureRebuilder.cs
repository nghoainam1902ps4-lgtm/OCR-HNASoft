using System;
using System.Collections.Generic;
using System.Globalization;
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
	public static class SignatureRebuilder
	{
		private static readonly CultureInfo ViCulture = new CultureInfo("vi-VN");

		private static readonly HashSet<string> RecipientAcronyms = new HashSet<string>(new string[62]
		{
			"UBND", "HĐND", "MTTQ", "UBMTTQ", "UBKT", "VPUB", "VPCP", "TTCP", "TTG", "BCH",
			"BTV", "BTC", "TƯ", "TW", "QH", "ĐBQH", "TAND", "VKSND", "CA", "BCA",
			"BQP", "BTP", "STP", "ĐU", "ĐUQS", "LĐLĐ", "CĐ", "ĐTN", "HLHPN", "HND",
			"HCCB", "CCB", "CNTT", "GDĐT", "LĐTBXH", "TNMT", "PTNT", "VHTTDL", "KHĐT", "GTVT",
			"KHCN", "VT", "VP", "TP", "TX", "UV", "QĐ", "NĐ", "PCT", "CT",
			"GĐ", "PGĐ", "TT", "KT", "HC", "TC", "TCCB", "TCHC", "KHTC", "NV",
			"PV", "XD"
		});

		public static readonly Regex StrongSignatureLine = new Regex("^(NOI NHAN|TM\\.|KT\\.|TL\\.|TUQ\\.|Q\\.|T/M |K/T |T/L |TM |KT |TL )", RegexOptions.Compiled);

		private static readonly string[] SignerTitleLines = new string[41]
		{
			"CHU TICH", "PHO CHU TICH", "BI THU", "PHO BI THU", "GIAM DOC", "PHO GIAM DOC", "BO TRUONG", "THU TRUONG", "THU TRUONG DON VI", "CUC TRUONG",
			"PHO CUC TRUONG", "VU TRUONG", "PHO VU TRUONG", "HIEU TRUONG", "PHO HIEU TRUONG", "VIEN TRUONG", "PHO VIEN TRUONG", "TRUONG BAN", "PHO TRUONG BAN", "CHANH VAN PHONG",
			"PHO CHANH VAN PHONG", "CHINH UY", "PHO CHINH UY", "CHI HUY TRUONG", "PHO CHI HUY TRUONG", "TU LENH", "PHO TU LENH", "TONG GIAM DOC", "PHO TONG GIAM DOC", "TRUONG PHONG",
			"PHO TRUONG PHONG", "DOI TRUONG", "PHO DOI TRUONG", "CHU NHIEM", "PHO CHU NHIEM", "TO TRUONG", "TRUONG DOAN", "NGUOI KY", "NGUOI LAP", "NGUOI LAP BIEU",
			"KE TOAN TRUONG"
		};

		private static readonly Regex MultiSignerRoleLine = new Regex("^(THU KY|CHU TOA|CHU TRI|NGUOI GHI BIEN BAN|NGUOI LAP BIEN BAN|NGUOI LAP|NGUOI BAN GIAO|NGUOI NHAN BAN GIAO|NGUOI NHAN|BEN GIAO|BEN NHAN|BEN [A-D]|DAI DIEN [A-Z ,.]{2,60}|XAC NHAN CUA [A-Z ,.()]{2,80}|THANH VIEN|TO TRUONG|NGUOI LAM DON)\\s*:?$", RegexOptions.Compiled);

		private static readonly Regex TrailingDecorationsRegex = new Regex("[\\s_\\-\\u2013\\u2014\\u2015=\\u2026.\\t\\u00a0\\u3000]+$", RegexOptions.Compiled);

		private static readonly Regex DecorativeLineRegex = new Regex("^[\\s_\\-\\u2013\\u2014\\u2015=\\u2026.\\t\\u00a0\\u3000]+$", RegexOptions.Compiled);

		private static readonly Regex UnsignedRecipientHeaderOnlyRegex = new Regex("^NOI\\s*NHAN\\s*:?[\\s_\\-\\u2013\\u2014\\u2015=\\u2026.]*$", RegexOptions.Compiled);

		internal static bool IsAllUpperText(string s)
		{
			if (string.IsNullOrEmpty(s))
			{
				return false;
			}
			int num = 0;
			foreach (char c in s)
			{
				if (char.IsLower(c))
				{
					return false;
				}
				if (char.IsLetter(c))
				{
					num++;
				}
			}
			return num >= 4;
		}

		private static string ToSentenceCaseKeepAcronyms(string s)
		{
			return Regex.Replace(s, "[\\p{L}\\p{M}]+", delegate(Match m)
			{
				string value = m.Value;
				if (RecipientAcronyms.Contains(value))
				{
					return value;
				}
				string text = ConvertToUnsigned(value).ToUpperInvariant();
				return (text.Length < 2 || text.IndexOfAny("AEIOUY".ToCharArray()) >= 0) ? value.ToLower(ViCulture) : value;
			});
		}

		internal static bool IsDecorativeSeparatorLine(string text)
		{
			if (string.IsNullOrWhiteSpace(text))
			{
				return false;
			}
			string text2 = text.Trim();
			if (text2.Length == 0)
			{
				return false;
			}
			return DecorativeLineRegex.IsMatch(text2);
		}

		internal static bool IsRecipientHeaderOnly(string text)
		{
			if (string.IsNullOrWhiteSpace(text))
			{
				return false;
			}
			string text2 = Regex.Replace(text, "[\\t\\u00a0\\u3000]+", " ").Trim();
			if (text2.Length == 0)
			{
				return false;
			}
			string input = ConvertToUnsigned(text2).ToUpperInvariant();
			return UnsignedRecipientHeaderOnlyRegex.IsMatch(input);
		}

		internal static string TrimTrailingRecipientDecorations(string text)
		{
			if (string.IsNullOrEmpty(text))
			{
				return text;
			}
			string text2 = TrailingDecorationsRegex.Replace(text, "");
			if (text2.Length <= 0)
			{
				return text;
			}
			return text2;
		}

		internal static string NormalizeRecipientLine(string line, bool isParty = false, bool isLastItem = false, RulePackConfig customCfg = null)
		{
			if (string.IsNullOrEmpty(line))
			{
				return line;
			}
			string text = Regex.Replace(line, "[\\t\\u00a0\\u3000]+", " ").Trim();
			if (text.Length == 0 || IsDecorativeSeparatorLine(text))
			{
				return "";
			}
			string input = ConvertToUnsigned(text).ToUpperInvariant();
			if (UnsignedRecipientHeaderOnlyRegex.IsMatch(input))
			{
				if (customCfg == null || string.IsNullOrWhiteSpace(customCfg.RecipientHeaderText))
				{
					return "Nơi nhận:";
				}
				return customCfg.RecipientHeaderText.Trim();
			}
			Match match = Regex.Match(text, "^[-\\u2013\\u2014+•]\\s*(.+)$");
			if (!match.Success)
			{
				return line;
			}
			string value = match.Groups[1].Value;
			value = Regex.Replace(value, "\\s{2,}", " ");
			value = Regex.Replace(value, "\\s+(?=[,;:.)])", "");
			value = Regex.Replace(value, "\\(\\s+", "(");
			value = Regex.Replace(value, "([,:])(?=\\p{L})", "$1 ");
			if (IsAllUpperText(value))
			{
				value = ToSentenceCaseKeepAcronyms(value);
			}
			if (value.Length > 0 && char.IsLower(value[0]))
			{
				value = char.ToUpper(value[0], ViCulture) + value.Substring(1);
			}
			string text2 = value.Trim();
			string text3 = ((customCfg != null && !string.IsNullOrWhiteSpace(customCfg.RecipientItemPunctuation)) ? customCfg.RecipientItemPunctuation.Trim() : null);
			bool flag = ((text3 != null) ? (text3 == ",") : isParty);
			bool flag2 = text3 == ".";
			if (flag || text3 != null)
			{
				string text4 = ConvertToUnsigned(text2).ToUpperInvariant();
				bool flag3 = text4.StartsWith("LUU ") || text4.StartsWith("LUU:") || text4.StartsWith("LUU.");
				string text5 = ((isLastItem || flag3 || flag2) ? "." : (flag ? "," : ";"));
				text2 = ((!text2.EndsWith(";") && !text2.EndsWith(",") && !text2.EndsWith(":") && !text2.EndsWith(".")) ? (text2 + text5) : (text2.Substring(0, text2.Length - 1).TrimEnd() + text5));
			}
			return ((customCfg != null && !string.IsNullOrWhiteSpace(customCfg.RecipientBulletChar)) ? customCfg.RecipientBulletChar.Trim() : "-") + " " + text2;
		}

		private static void NormalizeRecipientParagraph(Paragraph p, bool isParty = false, bool isLastItem = false, RulePackConfig customCfg = null)
		{
			try
			{
				Range range = p.Range;
				Document document = range.Document;
				string text = range.Text ?? "";
				int num = text.Length;
				while (num > 0 && (text[num - 1] == '\r' || text[num - 1] == '\a' || text[num - 1] == '\n'))
				{
					num--;
				}
				if (num == 0)
				{
					return;
				}
				if (!text.EndsWith("\r\a", StringComparison.Ordinal) && !text.EndsWith("\r", StringComparison.Ordinal))
				{
					text.EndsWith("\n", StringComparison.Ordinal);
				}
				int num2 = Math.Min(range.Start + num, Math.Max(range.Start, range.End - 1));
				if (num2 <= range.Start)
				{
					return;
				}
				string text2 = text.Substring(0, num);
				string[] array = text2.Split('\v');
				string text3;
				if (array.Length <= 1)
				{
					text3 = NormalizeRecipientLine(text2, isParty, isLastItem, customCfg);
				}
				else
				{
					List<string> list = new List<string>();
					string[] array2 = array;
					foreach (string text4 in array2)
					{
						string text5 = Regex.Replace(text4 ?? "", "[\\t\\u00a0\\u3000]+", " ").Trim();
						if (text5.Length > 0 && !IsDecorativeSeparatorLine(text5))
						{
							list.Add(text4);
						}
					}
					for (int j = 0; j < list.Count; j++)
					{
						bool isLastItem2 = isLastItem && j == list.Count - 1;
						list[j] = NormalizeRecipientLine(list[j], isParty, isLastItem2, customCfg);
					}
					text3 = string.Join("\v", list);
				}
				bool flag = (document != null && document.TrackRevisions) || range.Revisions.Count > 0 || range.Fields.Count > 0;
				if (text3 == text2 || flag)
				{
					return;
				}
				Range comObj = range.Duplicate;
				comObj.SetRange(range.Start, num2);
				while (comObj.End > comObj.Start)
				{
					string text6 = comObj.Text ?? "";
					if (!text6.EndsWith("\r", StringComparison.Ordinal) && !text6.EndsWith("\a", StringComparison.Ordinal) && !text6.EndsWith("\n", StringComparison.Ordinal))
					{
						break;
					}
					comObj.End--;
				}
				if (comObj.End > comObj.Start)
				{
					comObj.Text = text3;
				}
				ComReleaser.Release(ref comObj);
			}
			catch
			{
			}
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

		public static bool HasAtLeastTwoColumns(Table tbl)
		{
			if (tbl == null)
			{
				return false;
			}
			try
			{
				if (tbl.Rows.Count > 0 && tbl.Rows[1].Cells.Count >= 2)
				{
					return true;
				}
			}
			catch
			{
			}
			try
			{
				if (tbl.Columns.Count >= 2)
				{
					return true;
				}
			}
			catch
			{
			}
			try
			{
				if (tbl.Range.Cells.Count >= 2)
				{
					return true;
				}
			}
			catch
			{
			}
			return false;
		}

		public static bool IsDocumentAttachedToDecision(Document doc)
		{
			if (doc == null || doc.Paragraphs.Count == 0)
			{
				return false;
			}
			int num = 0;
			for (int i = 1; i <= doc.Paragraphs.Count; i++)
			{
				Paragraph paragraph = doc.Paragraphs[i];
				if (paragraph.Range.Tables.Count <= 0)
				{
					if (++num > 10)
					{
						break;
					}
					if (IsAttachedDecisionIndicatorLine((paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim()))
					{
						return true;
					}
				}
			}
			return false;
		}

		public static bool IsAttachedDecisionIndicatorLine(string text)
		{
			string text2 = (text ?? "").Trim();
			if (text2.Length == 0 || text2.Length > 300)
			{
				return false;
			}
			string text3 = ConvertToUnsigned(text2).ToUpperInvariant();
			if (!text3.Contains("KEM THEO QUYET DINH") && !text3.Contains("KEM THEO QUY DINH") && !text3.Contains("KEM THEO NGHI QUYET") && !text3.Contains("KEM THEO THONG TU") && !text3.Contains("KEM THEO CHI THI"))
			{
				return false;
			}
			string text4 = text3.TrimStart('(', '[', ' ', '*');
			if (!text2.StartsWith("(") && !text2.StartsWith("[") && !text4.StartsWith("BAN HANH KEM THEO"))
			{
				return text4.StartsWith("KEM THEO");
			}
			return true;
		}

		public static bool HasStrongSignatureAnchor(string tableText)
		{
			if (string.IsNullOrEmpty(tableText))
			{
				return false;
			}
			string[] array = ConvertToUnsigned(tableText).ToUpperInvariant().Split(new char[5] { '\r', '\n', '\a', '\v', '\t' }, StringSplitOptions.RemoveEmptyEntries);
			for (int i = 0; i < array.Length; i++)
			{
				string text = array[i].Trim();
				if (text.Length == 0 || text.Length > 85 || Regex.IsMatch(text, "^\\d+\\.\\s+"))
				{
					continue;
				}
				if (StrongSignatureLine.IsMatch(text))
				{
					return true;
				}
				if (MultiSignerRoleLine.IsMatch(text))
				{
					return true;
				}
				if (text.EndsWith(".") || text.EndsWith(";") || text.EndsWith(":") || text.EndsWith("?") || text.EndsWith("!"))
				{
					continue;
				}
				string[] signerTitleLines = SignerTitleLines;
				foreach (string text2 in signerTitleLines)
				{
					if (text == text2 || text.StartsWith(text2 + " ") || text.EndsWith(" " + text2))
					{
						return true;
					}
				}
			}
			return false;
		}

		public static bool IsSignerTitleOrAuthorityLine(string text)
		{
			if (string.IsNullOrWhiteSpace(text))
			{
				return false;
			}
			string text2 = text.Trim();
			if (text2.Length > 85 || Regex.IsMatch(text2, "^\\d+\\.\\s+"))
			{
				return false;
			}
			string text3 = Regex.Replace(ConvertToUnsigned(text2).ToUpperInvariant(), "\\s+", " ").Trim();
			if (text3.StartsWith("NOI NHAN") || text3.StartsWith("KINH GUI") || text3.StartsWith("CAN CU") || text3.StartsWith("DIEU ") || text3.StartsWith("-"))
			{
				return false;
			}
			if (RegexPatterns.IsStandaloneSignAuthority(text2) || RegexPatterns.IsStandaloneSignPosition(text2) || MultiSignerRoleLine.IsMatch(text3))
			{
				return true;
			}
			if (text2.EndsWith(".") || text2.EndsWith(";") || text2.EndsWith(":") || text2.EndsWith("?") || text2.EndsWith("!"))
			{
				return false;
			}
			if (!text3.StartsWith("TM.") && !text3.StartsWith("KT.") && !text3.StartsWith("TL.") && !text3.StartsWith("TUQ.") && !text3.StartsWith("T/M ") && !text3.StartsWith("K/T ") && !text3.StartsWith("T/L ") && !text3.StartsWith("Q. ") && !text3.StartsWith("TM ") && !text3.StartsWith("KT ") && !text3.StartsWith("TL "))
			{
				switch (text3)
				{
				case "T/M":
				case "K/T":
				case "T/L":
					break;
				default:
				{
					string[] array = new string[48]
					{
						"CHU TICH", "PHO CHU TICH", "BI THU", "PHO BI THU", "GIAM DOC", "PHO GIAM DOC", "TRUONG PHONG", "PHO TRUONG PHONG", "HIEU TRUONG", "PHO HIEU TRUONG",
						"VIEN TRUONG", "PHO VIEN TRUONG", "CUC TRUONG", "PHO CUC TRUONG", "VU TRUONG", "PHO VU TRUONG", "BO TRUONG", "THU TRUONG", "CHU NHIEM", "PHO CHU NHIEM",
						"CHI HUY TRUONG", "PHO CHI HUY TRUONG", "CHINH UY", "PHO CHINH UY", "TRUONG BAN", "PHO TRUONG BAN", "TONG GIAM DOC", "PHO TONG GIAM DOC", "CHANH VAN PHONG", "PHO CHANH VAN PHONG",
						"DOI TRUONG", "PHO DOI TRUONG", "TO TRUONG", "TRUONG DOAN", "DAI DIEN", "THU TRUONG DON VI", "NGUOI LAM DON", "NGUOI VIET DON", "NGUOI BAO CAO", "NGUOI LAP",
						"NGUOI DE NGHI", "NGUOI KY", "BAN CHAP HANH", "BAN THUONG VU", "UY BAN NHAN DAN", "HOI DONG NHAN DAN", "DANG UY", "CHI BO"
					};
					foreach (string text4 in array)
					{
						if (text3 == text4 || text3.StartsWith(text4 + " ") || text3.EndsWith(" " + text4))
						{
							return true;
						}
					}
					return false;
				}
				}
			}
			return true;
		}

		public static bool HasStrictSignatureAnchorLine(string rawText)
		{
			if (string.IsNullOrWhiteSpace(rawText))
			{
				return false;
			}
			string[] array = rawText.Split(new char[4] { '\r', '\n', '\a', '\v' }, StringSplitOptions.RemoveEmptyEntries);
			for (int i = 0; i < array.Length; i++)
			{
				string text = array[i].Trim();
				if (text.Length == 0 || text.Length > 85)
				{
					continue;
				}
				string text2 = Regex.Replace(ConvertToUnsigned(text).ToUpperInvariant(), "\\s+", " ").Trim();
				if (text2.StartsWith("DIEU ") || text2.StartsWith("KHOAN ") || text2.StartsWith("MUC ") || text2.StartsWith("PHAN ") || text2.StartsWith("CHUONG ") || text2.StartsWith("KINH GUI") || text2.StartsWith("CAN CU") || text2.Contains("BAO CAO ") || text2.Contains("DE NGHI ") || text2.Contains("CHI DAO ") || text2.Contains("TRIEN KHAI ") || text2.Contains("TO CHUC ") || text2.Contains("THUC HIEN ") || text2.Contains("PHOI HOP ") || text2.Contains("CHIU TRACH NHIEM") || text2.Contains("THI HANH") || text2.Contains("TRUOC NGAY ") || text2.Contains("GUI VE "))
				{
					continue;
				}
				string[] array2 = Regex.Split(text, "\\t+|\\s{3,}");
				for (int j = 0; j < array2.Length; j++)
				{
					string text3 = array2[j].Trim();
					if (text3.Length != 0 && text3.Length <= 70)
					{
						string text4 = Regex.Replace(ConvertToUnsigned(text3).ToUpperInvariant(), "\\s+", " ").Trim();
						if (IsRecipientHeaderOnly(text3) || text4.StartsWith("NOI NHAN:") || text4 == "NOI NHAN" || text4.StartsWith("LUU: VT") || text4.StartsWith("LUU VT") || text4.StartsWith("- LUU") || text4.StartsWith("LUU VAN PHONG") || text4.StartsWith("- NHU TREN"))
						{
							return true;
						}
						if (!text3.EndsWith("?") && !text3.EndsWith("!") && (!text3.EndsWith(".") || text4.Contains("LUU")) && (IsSignerTitleOrAuthorityLine(text3) || MultiSignerRoleLine.IsMatch(text4)))
						{
							return true;
						}
					}
				}
			}
			return false;
		}

		public static bool IsLikelySignatureTable(Document doc, Table tbl)
		{
			if (tbl == null)
			{
				return false;
			}
			try
			{
				string text = tbl.Range.Text ?? "";
				string text2 = ConvertToUnsigned(text).ToUpperInvariant();
				if (text2.Contains("CONG HOA XA HOI") || HeaderRebuilder.ContainsOrganizationTitle(text2) || HeaderRebuilder.IsMottoLine(text2))
				{
					return false;
				}
				if (tbl.Rows.Count > 6)
				{
					return false;
				}
				if (!HasStrongSignatureAnchor(text))
				{
					return false;
				}
				if (IsMultiSignerTable(tbl))
				{
					return false;          // bảng nhiều người ký: chỉ định dạng (FormatMultiSignerTable), không dựng lại
				}
				// Khối chữ ký là bảng hai cột (nơi nhận | người ký). Bảng từ ba cột trở lên mà không có «Nơi nhận» là bảng nội dung
				// có nhắc chức danh (danh sách thành viên, bảng phân công...): không đụng tới.
				if (!text2.Contains("NOI NHAN"))
				{
					int columns = 0;
					foreach (Cell cell in tbl.Range.Cells)
					{
						columns = Math.Max(columns, cell.ColumnIndex);
					}
					if (columns > 2)
					{
						return false;
					}
				}
				if (doc != null)
				{
					int end = doc.Content.End;
					if (end > 2000 && (double)tbl.Range.Start < (double)end * 0.3)
					{
						return false;
					}
				}
				return true;
			}
			catch
			{
				return false;
			}
		}

		private static bool IsPlaceholderSignatureText(string text)
		{
			string[] array = ConvertToUnsigned(text ?? "").ToUpperInvariant().Split(new char[4] { '\r', '\n', '\a', '\v' }, StringSplitOptions.RemoveEmptyEntries);
			for (int i = 0; i < array.Length; i++)
			{
				string text2 = array[i].Trim();
				if (text2 == "TRAN VAN B" || text2 == "NGUYEN VAN A")
				{
					return true;
				}
			}
			return false;
		}

		private static bool IsOwnedPlaceholderSignature(Document doc, Table table)
		{
			if (HnaVB.WordEngine.Interop.DocMark.Is(table.Title, "HNA_SignatureTemplate") && IsPlaceholderSignatureText(table.Range.Text))
			{
				return !HeaderRebuilder.HasVisualContent(doc, table.Range);
			}
			return false;
		}

		public static bool IsSignatureOrRecipientBlock(string rawText)
		{
			string text = (rawText ?? "").Trim();
			if (text.Length == 0)
			{
				return false;
			}
			string text2 = ConvertToUnsigned(text).ToUpperInvariant();
			if (text2.Contains("NOI NHAN") || text2.Contains("LUU: VT") || text2.Contains("LUU VT") || text2.Contains("LUU: TCHC") || text2.Contains("NHU TREN") || text2.Contains("NHU THANH PHAN") || text2.Contains("LUU PN") || text2.Contains("LUU:") || text2.StartsWith("- LUU") || text2.StartsWith("- NHU"))
			{
				return true;
			}
			if (text2.Contains("TM.") || text2.Contains("KT.") || text2.Contains("TL.") || text2.Contains("TUQ.") || text2.Contains("T/M") || text2.Contains("K/T") || text2.Contains("T/L"))
			{
				return true;
			}
			string[] array = new string[16]
			{
				"CHU TICH", "BI THU", "GIAM DOC", "HIEU TRUONG", "VIEN TRUONG", "TRUONG BAN", "TRUONG PHONG", "CHU NHIEM", "CHI HUY TRUONG", "CHINH UY",
				"CUC TRUONG", "VU TRUONG", "THU TRUONG", "TONG GIAM DOC", "NGUOI KY", "DAI DIEN"
			};
			foreach (string value in array)
			{
				if (text2.Contains(value) && (text.Length <= 60 || text.Contains("\t") || text.Contains("  ") || text2.EndsWith(value) || text2.StartsWith(value)))
				{
					return true;
				}
			}
			return false;
		}

		public static bool CleanDuplicatePlaceholderSignatures(Document doc)
		{
			if (doc == null)
			{
				return false;
			}
			int count;
			try
			{
				count = doc.Tables.Count;
				if (count < 2)
				{
					return false;
				}
				if (count == 2 && doc.Tables[1].Range.Start < 400)
				{
					return false;
				}
			}
			catch
			{
				return false;
			}
			try
			{
				List<Table> list = new List<Table>();
				for (int i = 1; i <= count; i++)
				{
					Table table = doc.Tables[i];
					if (IsLikelySignatureTable(doc, table))
					{
						list.Add(table);
					}
				}
				if (list.Count > 1)
				{
					bool flag = false;
					foreach (Table item in list)
					{
						if (!IsOwnedPlaceholderSignature(doc, item))
						{
							flag = true;
							break;
						}
					}
					if (!flag)
					{
						return false;
					}
					bool result = false;
					for (int num = list.Count - 1; num >= 0; num--)
					{
						if (IsOwnedPlaceholderSignature(doc, list[num]))
						{
							try
							{
								list[num].Delete();
								result = true;
							}
							catch
							{
							}
						}
					}
					return result;
				}
			}
			catch
			{
			}
			return false;
		}

		public static int LastContentParagraphIndex(Document doc)
		{
			if (doc == null)
			{
				return 0;
			}
			int count = doc.Paragraphs.Count;
			int num = 0;
			int num2 = count;
			while (num2 >= 1 && num < 300)
			{
				try
				{
					Paragraph paragraph = doc.Paragraphs[num2];
					if (paragraph.Range.Tables.Count > 0)
					{
						return num2;
					}
					if ((paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Replace("\f", "")
						.Replace("\v", "")
						.Replace("\t", "")
						.Trim()
						.Length > 0)
					{
						return num2;
					}
					if (paragraph.Range.InlineShapes.Count > 0)
					{
						return num2;
					}
				}
				catch
				{
					return num2;
				}
				num2--;
				num++;
			}
			return count;
		}

		public static bool HasRawSignatureCueNearEnd(Document doc, int window = 30)
		{
			if (doc == null)
			{
				return false;
			}
			try
			{
				int num = LastContentParagraphIndex(doc);
				for (int num2 = num; num2 >= Math.Max(1, num - window); num2--)
				{
					string text = (doc.Paragraphs[num2].Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
					if (text.Length != 0 && text.Length <= 80)
					{
						string text2 = ConvertToUnsigned(text).ToUpperInvariant().Trim();
						if (StrongSignatureLine.IsMatch(text2))
						{
							return true;
						}
						string[] signerTitleLines = SignerTitleLines;
						foreach (string text3 in signerTitleLines)
						{
							if (text2 == text3)
							{
								return true;
							}
						}
						if (IsMultiSignerRoleLine(text))
						{
							return true;
						}
					}
				}
			}
			catch
			{
			}
			return false;
		}

		public static bool IsDocEndingWithSignatureBlock(Document doc)
		{
			if (doc == null || doc.Paragraphs.Count == 0)
			{
				return false;
			}
			try
			{
				if (doc.Tables.Count > 0)
				{
					Table table = doc.Tables[doc.Tables.Count];
					if ((double)table.Range.Start > (double)doc.Content.End * 0.35)
					{
						string text = ConvertToUnsigned(table.Range.Text).ToUpperInvariant();
						if ((text.Contains("NOI NHAN") || text.Contains("LUU: VT") || text.Contains("LUU VT")) && (text.Contains("CHU TICH") || text.Contains("GIAM DOC") || text.Contains("BO TRUONG") || text.Contains("CUC TRUONG") || text.Contains("BI THU") || text.Contains("TM.") || text.Contains("KT.") || text.Contains("TL.") || text.Contains("CHINH UY") || text.Contains("CHI HUY TRUONG") || text.Contains("NGUOI KY")))
						{
							return true;
						}
					}
				}
				int num = LastContentParagraphIndex(doc);
				int num2 = Math.Min(num, 12);
				for (int num3 = num; num3 >= num - num2 + 1; num3--)
				{
					Paragraph paragraph = doc.Paragraphs[num3];
					if (paragraph.Range.Tables.Count != 0)
					{
						continue;
					}
					string text2 = ConvertToUnsigned((paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim()).ToUpperInvariant();
					if (text2.Length <= 0 || text2.Length >= 60 || text2.StartsWith("DIEU ") || text2.Contains("CHIU TRACH NHIEM") || text2.Contains("THI HANH"))
					{
						continue;
					}
					if (!text2.StartsWith("NOI NHAN") && !text2.StartsWith("- LUU:") && !text2.StartsWith("LUU: VT") && !text2.StartsWith("TM.") && !text2.StartsWith("KT.") && !text2.StartsWith("TL.") && !text2.StartsWith("TUQ."))
					{
						switch (text2)
						{
						case "GIAM DOC":
						case "CHINH UY":
						case "CHU TICH":
						case "CUC TRUONG":
						case "PHO BI THU":
						case "PHO CHU TICH":
						case "PHO GIAM DOC":
						case "BO TRUONG":
						case "BI THU":
						case "CHI HUY TRUONG":
							break;
						default:
							continue;
						}
					}
					return true;
				}
			}
			catch
			{
			}
			return false;
		}

		private static string FirstNonEmptyLine(string cellText)
		{
			string[] array = (cellText ?? "").Split(new char[4] { '\r', '\n', '\a', '\v' }, StringSplitOptions.RemoveEmptyEntries);
			for (int i = 0; i < array.Length; i++)
			{
				string text = array[i].Trim();
				if (text.Length > 0)
				{
					return text;
				}
			}
			return "";
		}

		public static bool IsMultiSignerRoleLine(string text)
		{
			string text2 = (text ?? "").Trim();
			if (text2.Length == 0 || text2.Length > 90)
			{
				return false;
			}
			return MultiSignerRoleLine.IsMatch(ConvertToUnsigned(text2).ToUpperInvariant().Trim());
		}

		/// <summary>Dòng chỉ gồm một chức danh ký (GIÁM ĐỐC, KT. GIÁM ĐỐC, KẾ TOÁN TRƯỞNG...).</summary>
		public static bool IsSignerTitleLine(string text)
		{
			string line = ConvertToUnsigned((text ?? "").Trim()).ToUpperInvariant().Trim();
			if (line.Length == 0 || line.Length > 85 || line.StartsWith("NOI NHAN") || line.EndsWith(".") || line.EndsWith(";") || line.EndsWith(":") || line.EndsWith("?") || line.EndsWith("!"))
			{
				return false;
			}
			if (StrongSignatureLine.IsMatch(line))
			{
				return true;
			}
			string[] signerTitleLines = SignerTitleLines;
			foreach (string title in signerTitleLines)
			{
				if (line == title || line.StartsWith(title + " ") || line.EndsWith(" " + title))
				{
					return true;
				}
			}
			return false;
		}

		public static bool IsMultiSignerTable(Table tbl)
		{
			if (tbl == null)
			{
				return false;
			}
			try
			{
				if (tbl.Rows.Count > 4)
				{
					return false;
				}
				string text = ConvertToUnsigned(tbl.Range.Text ?? "").ToUpperInvariant();
				if (text.Contains("CONG HOA XA HOI") || text.Contains("DOC LAP - TU DO") || text.Contains("NOI NHAN"))
				{
					return false;
				}
				// Từ hai ô ở hàng đầu là vai trò hoặc chức danh ký («NGƯỜI LẬP BIỂU | KẾ TOÁN TRƯỞNG | GIÁM ĐỐC»): mỗi cột một người ký.
				// Trước đây chỉ tính vai trò (thư ký, chủ toạ, bên A...), nên bảng ký của kế toán bị coi là khối chữ ký một người,
				// bị dựng lại và hai người ký đầu biến thành «Nơi nhận».
				int num = 0;
				foreach (Cell cell in tbl.Range.Cells)
				{
					if (cell.RowIndex == 1)
					{
						string line = FirstNonEmptyLine(cell.Range.Text);
						if (IsMultiSignerRoleLine(line) || IsSignerTitleLine(line))
						{
							num++;
						}
					}
				}
				return num >= 2;
			}
			catch
			{
				return false;
			}
		}

		public static Table FindMultiSignerTable(Document doc)
		{
			if (doc == null || doc.Tables.Count == 0)
			{
				return null;
			}
			try
			{
				int end = doc.Content.End;
				int num = doc.Tables.Count;
				while (num >= 1)
				{
					Table table = doc.Tables[num];
					if (end <= 2000 || !((double)table.Range.Start < (double)end * 0.3))
					{
						if (IsMultiSignerTable(table))
						{
							return table;
						}
						num--;
						continue;
					}
					break;
				}
			}
			catch
			{
			}
			return null;
		}

		public static void FormatMultiSignerTable(Table tbl, ProfileModel profile = null)
		{
			if (tbl == null)
			{
				return;
			}
			float size = 14f;
			try
			{
				if (profile != null)
				{
					ComponentStyle componentStyle = profile.GetComponentStyle(SemanticRole.SignTitle);
					if (componentStyle != null && componentStyle.SizePt >= 12f && componentStyle.SizePt <= 15f)
					{
						size = componentStyle.SizePt;
					}
				}
			}
			catch
			{
			}
			CultureInfo culture = new CultureInfo("vi-VN");
			try
			{
				foreach (Cell cell in tbl.Range.Cells)
				{
					foreach (Paragraph paragraph in cell.Range.Paragraphs)
					{
						try
						{
							string text = paragraph.Range.Text ?? "";
							string text2 = text.Replace("\r", "").Replace("\a", "").Replace("\n", "")
								.Trim();
							paragraph.Range.Font.Name = "Times New Roman";
							paragraph.Range.Font.Size = size;
							paragraph.Range.Font.ColorIndex = WdColorIndex.wdBlack;
							paragraph.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
							paragraph.Format.FirstLineIndent = 0f;
							paragraph.Format.LeftIndent = 0f;
							paragraph.Format.RightIndent = 0f;
							paragraph.Format.SpaceBefore = 0f;
							paragraph.Format.SpaceAfter = 0f;
							paragraph.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
							try
							{
								ListFormat listFormat = paragraph.Range.ListFormat;
								object NumberType = WdNumberType.wdNumberParagraph;
								listFormat.RemoveNumbers(ref NumberType);
							}
							catch
							{
							}
							if (text2.Length == 0)
							{
								continue;
							}
							if (IsMultiSignerRoleLine(text2))
							{
								string text3 = text2.ToUpper(culture);
								int length = text.TrimEnd('\r', '\a', '\n').Length;
								if (text3 != text2 && paragraph.Range.Fields.Count == 0 && text.TrimEnd('\r', '\a', '\n').Trim() == text2)
								{
									Range duplicate = paragraph.Range.Duplicate;
									duplicate.SetRange(paragraph.Range.Start, paragraph.Range.Start + length);
									duplicate.Text = text3;
								}
								paragraph.Range.Font.Bold = -1;
								paragraph.Range.Font.Italic = 0;
							}
							else if (text2.StartsWith("(") && text2.EndsWith(")"))
							{
								paragraph.Range.Font.Bold = 0;
								paragraph.Range.Font.Italic = -1;
							}
							else
							{
								paragraph.Range.Font.Bold = -1;
								paragraph.Range.Font.Italic = 0;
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

		public static void PlaceEndMarkBeforeSignature(Document doc, Table sigTable)
		{
			if (doc == null || sigTable == null)
			{
				return;
			}
			try
			{
				int start = sigTable.Range.Start;
				int end = sigTable.Range.End;
				for (int num = doc.Paragraphs.Count; num >= 1; num--)
				{
					Paragraph paragraph = doc.Paragraphs[num];
					if (paragraph.Range.Start < end)
					{
						break;
					}
					if (paragraph.Range.Tables.Count <= 0)
					{
						string text = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
							.Trim();
						if (text == "./." || text == "/.")
						{
							Range range = paragraph.Range;
							object Unit = Missing.Value;
							object Count = Missing.Value;
							range.Delete(ref Unit, ref Count);
						}
					}
				}
				object Start = 0;
				object End = start;
				Range range2 = doc.Range(ref Start, ref End);
				for (int num2 = range2.Paragraphs.Count; num2 >= 1; num2--)
				{
					Paragraph paragraph2 = range2.Paragraphs[num2];
					if (paragraph2.Range.Tables.Count > 0)
					{
						break;
					}
					string text2 = paragraph2.Range.Text ?? "";
					string text3 = text2.Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.TrimEnd();
					if (text3.Trim().Length != 0)
					{
						if (!text3.EndsWith("./.") && !text3.EndsWith("/.") && !RegexPatterns.RecipientHeader.IsMatch(text3.Trim()) && !IsSignatureOrRecipientBlock(text3.Trim()))
						{
							int num3 = paragraph2.Range.Start + text2.TrimEnd('\r', '\n', '\a').TrimEnd().Length;
							object Start2 = num3;
							object End2 = num3;
							doc.Range(ref Start2, ref End2).InsertAfter(text3.EndsWith(".") ? "/." : "./.");
						}
						break;
					}
				}
			}
			catch
			{
			}
		}

		public static Table FindExistingSignatureTable(Document doc)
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
			try
			{
				Table table = doc.Tables[count];
				string text = table.Title ?? "";
				string text2 = ConvertToUnsigned(table.Range.Text ?? "").ToUpperInvariant();
				if (HnaVB.WordEngine.Interop.DocMark.Is(text, "HNA_HeaderTemplate") || text2.Contains("CONG HOA XA HOI") || HeaderRebuilder.ContainsOrganizationTitle(text2) || HeaderRebuilder.IsMottoLine(text2))
				{
					if (count == 1)
					{
						return null;
					}
				}
				else if (HnaVB.WordEngine.Interop.DocMark.Is(text, "HNA_SignatureTemplate") && HasAtLeastTwoColumns(table) && !IsMultiSignerTable(table))
				{
					return table;
				}
			}
			catch
			{
			}
			for (int num = count; num >= 1; num--)
			{
				try
				{
					Table table2 = doc.Tables[num];
					string obj3 = table2.Title ?? "";
					string text3 = ConvertToUnsigned(table2.Range.Text ?? "").ToUpperInvariant();
					if (!(HnaVB.WordEngine.Interop.DocMark.Is(obj3, "HNA_HeaderTemplate")) && !text3.Contains("CONG HOA XA HOI") && !HeaderRebuilder.ContainsOrganizationTitle(text3) && !HeaderRebuilder.IsMottoLine(text3) && HasAtLeastTwoColumns(table2) && IsLikelySignatureTable(doc, table2))
					{
						return table2;
					}
				}
				catch
				{
				}
			}
			return null;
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

		internal static void SplitTabSignatureColumns(string[] parts, out string leftRecipient, out string rightSigner)
		{
			leftRecipient = "";
			rightSigner = "";
			if (parts == null || parts.Length < 2)
			{
				return;
			}
			if (parts.Length == 2)
			{
				leftRecipient = parts[0];
				rightSigner = parts[1];
				return;
			}
			List<string> list = new List<string>();
			List<string> list2 = new List<string>();
			bool flag = false;
			foreach (string text in parts)
			{
				string text2 = ConvertToUnsigned(text).ToUpperInvariant();
				bool flag2 = !IsSignerTitleOrAuthorityLine(text) && !RegexPatterns.IsStandaloneMilitaryRankName(text) && (text2.Contains("NOI NHAN") || text.StartsWith("-") || text.StartsWith("+") || text.StartsWith("•") || text.StartsWith("–") || text2.StartsWith("LUU") || text2.Contains("LUU:") || text2.Contains("LUU.") || text2.Contains("NHU TREN") || text2.Contains("NHU THANH PHAN") || text.EndsWith(";") || text.EndsWith(","));
				if (!flag && flag2)
				{
					list.Add(text);
					continue;
				}
				flag = true;
				list2.Add(text);
			}
			leftRecipient = string.Join("\r\n", list);
			rightSigner = string.Join(" ", list2);
		}

		public static bool ConvertRawSignatureToTable(Document doc, RulePackType rulePack, ProfileModel profile = null)
		{
			if (doc == null || doc.Paragraphs.Count < 2)
			{
				return false;
			}
			if (IsDocumentAttachedToDecision(doc))
			{
				return false;
			}
			int num = LastContentParagraphIndex(doc);
			int num2 = Math.Max(1, num - 30);
			string text = "";
			string text2 = "";
			int num3 = 0;
			int num4 = 0;
			List<int> list = new List<int>();
			bool flag = false;
			bool flag2 = false;
			for (int i = num2; i <= num; i++)
			{
				Paragraph paragraph = doc.Paragraphs[i];
				if (paragraph.Range.Tables.Count != 0)
				{
					continue;
				}
				string[] array = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Split(new char[1] { '\v' }, StringSplitOptions.RemoveEmptyEntries);
				if (array.Length == 0)
				{
					if (flag)
					{
						list.Add(i);
					}
					continue;
				}
				string[] array2 = array;
				foreach (string text3 in array2)
				{
					string text4 = text3.Trim();
					if (text4.Length <= 0 || IsDecorativeSeparatorLine(text4))
					{
						if (flag && !list.Contains(i))
						{
							list.Add(i);
						}
						continue;
					}
					if (text4.Length > 120)
					{
						if (flag)
						{
							i = num + 1;
							break;
						}
						continue;
					}
					string text5 = ConvertToUnsigned(text4).ToUpperInvariant();
					bool flag3 = text5.StartsWith("DIEU ") || text5.Contains("CHIU TRACH NHIEM") || text5.Contains("THI HANH");
					bool flag4 = text5.StartsWith("KINH GUI") || RegexPatterns.DirectRecipient.IsMatch(text4);
					if (!flag && (flag3 || flag4 || !HasStrictSignatureAnchorLine(text4)))
					{
						continue;
					}
					flag = true;
					if (num3 == 0)
					{
						num3 = i;
					}
					num4 = i;
					if (!list.Contains(i))
					{
						list.Add(i);
					}
					bool flag5 = text3.StartsWith("\t") || text3.StartsWith("   ") || paragraph.Format.Alignment == WdParagraphAlignment.wdAlignParagraphRight;
					string leftRecipient = "";
					string rightSigner = "";
					string[] array3 = Regex.Split(Regex.Replace(text3.Trim(), "(?<=\\S) {2,3}(?=\\S)", " "), "\\t+|\\s{4,}");
					List<string> list2 = new List<string>();
					string[] array4 = array3;
					foreach (string text6 in array4)
					{
						if (!string.IsNullOrEmpty(text6))
						{
							string text7 = text6.Trim();
							if (!string.IsNullOrEmpty(text7) && !IsDecorativeSeparatorLine(text7))
							{
								list2.Add(text7);
							}
						}
					}
					if (list2.Count >= 2 && (list2[0] == "-" || list2[0] == "+" || list2[0] == "*" || list2[0] == "–" || list2[0] == "—"))
					{
						list2[1] = list2[0] + " " + list2[1];
						list2.RemoveAt(0);
					}
					string[] array5 = list2.ToArray();
					if (array5.Length >= 2)
					{
						SplitTabSignatureColumns(array5, out leftRecipient, out rightSigner);
					}
					else if (array5.Length == 1)
					{
						string text8 = array5[0];
						string text9 = ConvertToUnsigned(text8).ToUpperInvariant();
						if (text9.Contains("NOI NHAN") || text8.StartsWith("-") || text8.StartsWith("+") || text8.StartsWith("•") || text8.StartsWith("–") || text9.Contains("LUU") || text9.Contains("NHU TREN") || text9.Contains("NHU THANH PHAN"))
						{
							flag2 = true;
							leftRecipient = text8;
						}
						else if (IsSignerTitleOrAuthorityLine(text8) || RegexPatterns.IsStandaloneMilitaryRankName(text8))
						{
							flag2 = false;
							rightSigner = text8;
						}
						else if (flag5 && !text8.EndsWith(";"))
						{
							flag2 = false;
							rightSigner = text8;
						}
						else if (flag2 && (text8.EndsWith(";") || text8.EndsWith(",") || text8.Split(new char[1] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Length > 5))
						{
							leftRecipient = text8;
						}
						else if (text8.Split(new char[1] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Length <= 5 && !text8.StartsWith("-") && !text8.EndsWith(";") && !text8.EndsWith(","))
						{
							rightSigner = text8;
						}
						else
						{
							leftRecipient = text8;
						}
					}
					if (!string.IsNullOrEmpty(rightSigner))
					{
						string text10 = ConvertToUnsigned(rightSigner).ToUpperInvariant();
						if (!IsSignerTitleOrAuthorityLine(rightSigner) && (text10.StartsWith("LUU") || text10.Contains("LUU:") || text10.Contains("LUU ") || text10.Contains("LUU.") || text10.Contains("NHU TREN") || text10.Contains("NHU THANH PHAN") || text10.Contains("NOI NHAN") || rightSigner.StartsWith("-") || rightSigner.StartsWith("+")))
						{
							if (string.IsNullOrEmpty(leftRecipient))
							{
								leftRecipient = rightSigner;
							}
							else
							{
								bool flag6 = IsRecipientHeaderOnly(leftRecipient) || rightSigner.StartsWith("-") || rightSigner.StartsWith("+") || leftRecipient.EndsWith(";") || leftRecipient.EndsWith(",") || leftRecipient.EndsWith(".");
								leftRecipient = leftRecipient + (flag6 ? "\r\n" : " ") + rightSigner;
							}
							rightSigner = "";
						}
					}
					if (!string.IsNullOrEmpty(rightSigner) && (rightSigner.ToUpperInvariant().Contains("NOI NHAN") || rightSigner.ToLowerInvariant().Contains("nơi nhận")))
					{
						rightSigner = Regex.Replace(rightSigner, "(?i)nơi\\s*nhận\\s*:?\\s*", "").Trim();
						if (!text.ToLowerInvariant().Contains("nơi nhận") && !leftRecipient.ToLowerInvariant().Contains("nơi nhận"))
						{
							leftRecipient = ((!string.IsNullOrEmpty(leftRecipient)) ? ("Nơi nhận:\r\n" + leftRecipient) : "Nơi nhận:");
						}
					}
					if (!string.IsNullOrEmpty(leftRecipient))
					{
						if (IsRecipientHeaderOnly(leftRecipient))
						{
							leftRecipient = "Nơi nhận:";
						}
						else
						{
							Match match = Regex.Match(leftRecipient, "^N[ơo]i\\s*nh[ậa]n\\s*(?::\\s*|[\\s\\t\\u00a0\\u3000]+)(.+)$", RegexOptions.IgnoreCase);
							if (match.Success)
							{
								string text11 = match.Groups[1].Value.Trim();
								leftRecipient = ((!string.IsNullOrEmpty(text11) && !IsDecorativeSeparatorLine(text11)) ? ("Nơi nhận:\r\n" + text11) : "Nơi nhận:");
							}
						}
					}
					if (!string.IsNullOrEmpty(leftRecipient))
					{
						if (text.Length > 0)
						{
							text += "\r\n";
						}
						text += leftRecipient;
					}
					if (!string.IsNullOrEmpty(rightSigner))
					{
						if (text2.Length > 0)
						{
							text2 += "\r\n";
						}
						text2 += rightSigner;
					}
				}
			}
			int num5 = 0;
			for (int l = num4 + 1; l <= num; l++)
			{
				try
				{
					if ((doc.Paragraphs[l].Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim()
						.Length > 0)
					{
						num5++;
					}
				}
				catch
				{
				}
			}
			if (num3 == 0 || num4 == 0 || num5 > 2)
			{
				return false;
			}
			List<int> list3 = new List<int>();
			for (int m = num3; m <= num4 && m <= doc.Paragraphs.Count; m++)
			{
				if (doc.Paragraphs[m].Range.Tables.Count == 0)
				{
					list3.Add(m);
				}
			}
			if (list3.Count == 0)
			{
				return false;
			}
			try
			{
				object Start = doc.Paragraphs[list3[0]].Range.Start;
				object End = doc.Paragraphs[list3[list3.Count - 1]].Range.End;
				Range comObj = doc.Range(ref Start, ref End);
				if (HeaderRebuilder.HasVisualContent(doc, comObj, ignoreHorizontalLines: true))
				{
					ComReleaser.Release(ref comObj);
					return false;
				}
				UnderlineFormatter.DeleteHeaderHorizontalLineShapes(doc, comObj);
				ComReleaser.Release(ref comObj);
			}
			catch
			{
			}
			Range comObj2 = doc.Paragraphs[num3].Range.Duplicate;
			for (int num6 = list3.Count - 1; num6 >= 0; num6--)
			{
				if (list3[num6] != num3)
				{
					Range range = doc.Paragraphs[list3[num6]].Range;
					if (range.Tables.Count == 0)
					{
						object Unit = Missing.Value;
						object Count = Missing.Value;
						range.Delete(ref Unit, ref Count);
					}
				}
			}
			comObj2.Text = "\r\r\r";
			int num7 = comObj2.Start + 1;
			ComReleaser.Release(ref comObj2);
			object Start2 = num7;
			object End2 = num7;
			Range range2 = doc.Range(ref Start2, ref End2);
			Tables tables = doc.Tables;
			object DefaultTableBehavior = Missing.Value;
			object AutoFitBehavior = Missing.Value;
			Table table = tables.Add(range2, 1, 2, ref DefaultTableBehavior, ref AutoFitBehavior);
			table.Borders.Enable = 0;
			table.Cell(1, 1).Range.Text = text ?? "";
			table.Cell(1, 2).Range.Text = text2 ?? "";
			ResetInheritedFormatting(table);
			FormatExistingSignatureTable(table, rulePack, profile);
			try
			{
				int num8 = 0;
				while (doc.Paragraphs.Count > 2 && ++num8 <= 5)
				{
					Paragraph paragraph2 = doc.Paragraphs[doc.Paragraphs.Count];
					Paragraph paragraph3 = doc.Paragraphs[doc.Paragraphs.Count - 1];
					if (paragraph2.Range.Tables.Count == 0 && paragraph3.Range.Tables.Count == 0 && string.IsNullOrWhiteSpace(paragraph2.Range.Text) && string.IsNullOrWhiteSpace(paragraph3.Range.Text))
					{
						object Unit2 = Missing.Value;
						object Count2 = Missing.Value;
						paragraph3.Range.Delete(ref Unit2, ref Count2);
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
				Range range3 = table.Range;
				object Direction = WdCollapseDirection.wdCollapseEnd;
				range3.Collapse(ref Direction);
				if (range3.End >= doc.Content.End - 2)
				{
					range3.InsertParagraphAfter();
					range3.Collapse(ref Direction);
				}
				range3.Select();
			}
			catch
			{
			}
			return true;
		}

		public static bool NeedsRebuild(Table tbl)
		{
			if (tbl == null)
			{
				return false;
			}
			try
			{
				if (tbl.Rows.Count < 1 || tbl.Rows.Count > 2)
				{
					return true;
				}
				for (int i = 1; i <= tbl.Rows.Count; i++)
				{
					if (tbl.Rows[i].Cells.Count != 2)
					{
						return true;
					}
					for (int j = 1; j <= tbl.Rows[i].Cells.Count; j++)
					{
						if (tbl.Rows[i].Cells[j].Tables.Count > 0)
						{
							return true;
						}
					}
				}
				string text = (tbl.Cell(1, 1).Range.Text ?? "").Replace("\a", "").Trim();
				string text2 = (tbl.Cell(1, 2).Range.Text ?? "").Replace("\a", "").Trim();
				string text3 = ConvertToUnsigned(text).ToUpperInvariant();
				string text4 = ConvertToUnsigned(text2).ToUpperInvariant();
				bool num = text3.Contains("NOI NHAN");
				bool flag = text4.Contains("NOI NHAN");
				if (!num && flag)
				{
					return true;
				}
				return false;
			}
			catch
			{
				return true;
			}
		}

		private static bool HasRecipientFormattingArtifacts(Range cellRange, RulePackType rulePack)
		{
			try
			{
				string text = cellRange.Text ?? "";
				if (text.IndexOf('\t') >= 0 || text.IndexOf('\v') >= 0)
				{
					return true;
				}
				int count = cellRange.Paragraphs.Count;
				for (int i = 1; i <= count; i++)
				{
					Paragraph paragraph = cellRange.Paragraphs[i];
					string text2 = (paragraph.Range.Text ?? "").TrimEnd('\r', '\a', '\n');
					string text3 = text2.Trim();
					if (ConvertToUnsigned(text3).ToUpperInvariant().StartsWith("NOI NHAN") && !IsRecipientHeaderOnly(text3))
					{
						return true;
					}
					if (IsDecorativeSeparatorLine(text3))
					{
						return true;
					}
					try
					{
						if (paragraph.Borders[WdBorderType.wdBorderBottom].LineStyle != WdLineStyle.wdLineStyleNone)
						{
							return true;
						}
					}
					catch
					{
					}
					if (i == 1 && rulePack == RulePackType.HD05_VPTW && ConvertToUnsigned(text3).ToUpperInvariant().StartsWith("NOI NHAN") && text2 != "Nơi nhận:")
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

		public static bool IsSignatureTableCompliant(Table tbl, RulePackType rulePack)
		{
			if (tbl == null || NeedsRebuild(tbl))
			{
				return false;
			}
			try
			{
				float num = ((rulePack == RulePackType.HD05_VPTW) ? 14f : (RulePackTraits.IsYouthUnion(rulePack) ? 13f : 12f));
				try
				{
					foreach (Paragraph paragraph6 in tbl.Cell(1, 1).Range.Paragraphs)
					{
						if (paragraph6.Format.SpaceBeforeAuto != 0 || paragraph6.Format.SpaceAfterAuto != 0 || paragraph6.Format.LineSpacingRule != WdLineSpacing.wdLineSpaceSingle || Math.Abs(paragraph6.Format.SpaceBefore) > 0.5f || Math.Abs(paragraph6.Format.SpaceAfter) > 0.5f)
						{
							return false;
						}
					}
					foreach (Paragraph paragraph7 in tbl.Cell(1, 2).Range.Paragraphs)
					{
						if (paragraph7.Format.SpaceBeforeAuto != 0 || paragraph7.Format.SpaceAfterAuto != 0 || paragraph7.Format.LineSpacingRule != WdLineSpacing.wdLineSpaceSingle)
						{
							return false;
						}
					}
				}
				catch
				{
					return false;
				}
				if (HnaVB.WordEngine.Interop.DocMark.Is(tbl.Title, "HNA_SignatureTemplate") && tbl.Rows.Count == 1 && tbl.Rows[1].Cells.Count == 2)
				{
					Cell cell = tbl.Cell(1, 1);
					Cell cell2 = tbl.Cell(1, 2);
					if (string.Equals(cell.Range.Font.Name ?? "", "Times New Roman", StringComparison.OrdinalIgnoreCase))
					{
						float size = cell.Range.Paragraphs[1].Range.Font.Size;
						float size2 = cell2.Range.Paragraphs.Last.Range.Font.Size;
						bool flag = cell.Range.ParagraphFormat.LineSpacingRule == WdLineSpacing.wdLineSpaceSingle;
						bool flag2 = !HasRecipientFormattingArtifacts(cell.Range, rulePack);
						if (rulePack == RulePackType.HD05_VPTW)
						{
							flag2 = flag2 && cell.Range.Paragraphs[1].Range.Font.Bold == 0 && cell.Range.Paragraphs[1].Range.Font.Underline == WdUnderline.wdUnderlineSingle;
							if (cell.Range.Paragraphs.Count >= 2 && Math.Abs(cell.Range.Paragraphs[2].Range.Font.Size - 12f) > 0.5f)
							{
								flag2 = false;
							}
						}
						else
						{
							flag2 = cell.Range.Paragraphs[1].Range.Font.Bold != 0;
						}
						if (flag && flag2 && Math.Abs(size - num) <= 0.5f && Math.Abs(size2 - 14f) <= 0.5f)
						{
							return true;
						}
					}
				}
				if (!HasAtLeastTwoColumns(tbl))
				{
					return false;
				}
				for (int i = 1; i <= tbl.Rows.Count; i++)
				{
					if (tbl.Rows[i].Cells.Count < 2)
					{
						return false;
					}
					for (int j = 1; j <= 2; j++)
					{
						if (tbl.Rows[i].Cells[j].Tables.Count > 0)
						{
							return false;
						}
					}
				}
				Cell cell3 = tbl.Cell(1, 1);
				if (!string.Equals(cell3.Range.Font.Name ?? "", "Times New Roman", StringComparison.OrdinalIgnoreCase))
				{
					return false;
				}
				string text = ConvertToUnsigned(cell3.Range.Text ?? "").ToUpperInvariant().Trim();
				if (!text.StartsWith("NOI NHAN") && !text.Contains("NOI NHAN"))
				{
					return false;
				}
				if (cell3.Range.Paragraphs.Count >= 1)
				{
					Paragraph paragraph3 = cell3.Range.Paragraphs[1];
					if (Math.Abs(paragraph3.Range.Font.Size - num) > 0.5f)
					{
						return false;
					}
					if (HasRecipientFormattingArtifacts(cell3.Range, rulePack))
					{
						return false;
					}
					if (rulePack == RulePackType.HD05_VPTW)
					{
						if (paragraph3.Range.Font.Bold != 0 || paragraph3.Range.Font.Underline != WdUnderline.wdUnderlineSingle)
						{
							return false;
						}
						if (cell3.Range.Paragraphs.Count >= 2 && Math.Abs(cell3.Range.Paragraphs[2].Range.Font.Size - 12f) > 0.5f)
						{
							return false;
						}
					}
					else if (paragraph3.Range.Font.Bold == 0)
					{
						return false;
					}
				}
				int count = tbl.Rows.Count;
				if (string.IsNullOrEmpty((tbl.Cell(count, 2).Range.Text ?? "").Replace("\a", "").Trim()))
				{
					return false;
				}
				foreach (Paragraph paragraph8 in tbl.Cell(1, 2).Range.Paragraphs)
				{
					if ((paragraph8.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim()
						.Length > 0 && Math.Abs(paragraph8.Range.Font.Size - 14f) > 0.5f)
					{
						return false;
					}
				}
				if (count >= 2)
				{
					foreach (Paragraph paragraph9 in tbl.Cell(count, 2).Range.Paragraphs)
					{
						if ((paragraph9.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim()
							.Length > 0 && Math.Abs(paragraph9.Range.Font.Size - 14f) > 0.5f)
						{
							return false;
						}
					}
				}
				return true;
			}
			catch
			{
				return false;
			}
		}

		private static void FormatRecipientCell(Cell cell2, RulePackType rulePack, ProfileModel profile = null)
		{
			if (cell2 == null)
			{
				return;
			}
			bool flag = rulePack == RulePackType.HD05_VPTW;
			bool flag2 = RulePackTraits.IsYouthUnion(rulePack);
			RulePackConfig rulePackConfig = profile?.CustomConfig;
			ComponentStyle componentStyle = profile?.GetComponentStyle(SemanticRole.RecipientHeader);
			ComponentStyle componentStyle2 = profile?.GetComponentStyle(SemanticRole.RecipientItem);
			float size = rulePackConfig?.SizeTieuDeNoiNhan ?? componentStyle?.SizePt ?? (flag ? 14f : (flag2 ? 13f : 12f));
			int bold = ((rulePackConfig == null) ? ((componentStyle == null) ? ((!flag) ? (-1) : 0) : (componentStyle.Bold ? (-1) : 0)) : (rulePackConfig.BoldTieuDeNoiNhan ? (-1) : 0));
			int italic = ((rulePackConfig == null) ? ((componentStyle == null) ? ((!flag && !flag2) ? (-1) : 0) : (componentStyle.Italic ? (-1) : 0)) : (rulePackConfig.ItalicTieuDeNoiNhan ? (-1) : 0));
			bool flag3 = rulePackConfig?.UnderlineTieuDeNoiNhan ?? ((componentStyle != null) ? (componentStyle.UnderlineRule != UnderlineRuleType.None) : flag);
			float size2 = rulePackConfig?.SizeNoiNhan ?? componentStyle2?.SizePt ?? (flag ? 12f : 11f);
			int bold2 = ((rulePackConfig == null) ? ((componentStyle2 != null) ? (componentStyle2.Bold ? (-1) : 0) : 0) : (rulePackConfig.BoldNoiNhan ? (-1) : 0));
			int italic2 = ((rulePackConfig == null) ? ((componentStyle2 != null) ? (componentStyle2.Italic ? (-1) : 0) : 0) : (rulePackConfig.ItalicNoiNhan ? (-1) : 0));
			string value = ((rulePackConfig != null && !string.IsNullOrWhiteSpace(rulePackConfig.RecipientHeaderText)) ? ConvertToUnsigned(rulePackConfig.RecipientHeaderText.Trim()).ToUpperInvariant() : null);
			try
			{
				cell2.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
				cell2.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				cell2.Range.ParagraphFormat.SpaceBeforeAuto = 0;
				cell2.Range.ParagraphFormat.SpaceAfterAuto = 0;
				cell2.Range.ParagraphFormat.SpaceBefore = 0f;
				cell2.Range.ParagraphFormat.SpaceAfter = 0f;
				cell2.Range.ParagraphFormat.FirstLineIndent = 0f;
				cell2.Range.ParagraphFormat.LeftIndent = 0f;
				cell2.Range.ParagraphFormat.RightIndent = 0f;
				cell2.Range.Font.Name = "Times New Roman";
				Document document = null;
				bool flag4 = false;
				try
				{
					document = cell2.Range.Document;
					flag4 = document?.TrackRevisions ?? false;
				}
				catch
				{
				}
				if (document != null && !flag4)
				{
					try
					{
						for (int num = cell2.Range.Paragraphs.Count; num >= 1; num--)
						{
							Paragraph paragraph = cell2.Range.Paragraphs[num];
							if (paragraph.Range.Fields.Count <= 0 && paragraph.Range.Revisions.Count <= 0)
							{
								string text = paragraph.Range.Text ?? "";
								if (text.IndexOf('\v') >= 0)
								{
									int start = paragraph.Range.Start;
									int end = paragraph.Range.End;
									for (int num2 = text.Length - 1; num2 >= 0; num2--)
									{
										if (text[num2] == '\v' && start + num2 + 1 <= end)
										{
											try
											{
												Document document2 = document;
												object Start = start + num2;
												object End = start + num2 + 1;
												Range comObj = document2.Range(ref Start, ref End);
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
								}
							}
						}
					}
					catch
					{
					}
				}
				int num3 = cell2.Range.Paragraphs.Count;
				while (num3 >= 1 && cell2.Range.Paragraphs.Count > 1)
				{
					try
					{
						Paragraph paragraph2 = cell2.Range.Paragraphs[num3];
						string text2 = (paragraph2.Range.Text ?? "").TrimEnd('\r', '\a', '\n');
						if ((IsDecorativeSeparatorLine(text2) || string.IsNullOrWhiteSpace(text2)) && paragraph2.Range.InlineShapes.Count == 0 && paragraph2.Range.ShapeRange.Count == 0 && paragraph2.Range.Fields.Count == 0 && paragraph2.Range.Revisions.Count == 0 && !flag4)
						{
							if (num3 < cell2.Range.Paragraphs.Count)
							{
								Range range = paragraph2.Range;
								object End = Type.Missing;
								object Start = Type.Missing;
								range.Delete(ref End, ref Start);
							}
							else if (num3 > 1 && document != null)
							{
								if (text2.Length > 0)
								{
									Range comObj2 = paragraph2.Range.Duplicate;
									comObj2.SetRange(paragraph2.Range.Start, Math.Min(paragraph2.Range.Start + text2.Length, Math.Max(paragraph2.Range.Start, paragraph2.Range.End - 1)));
									while (comObj2.End > comObj2.Start)
									{
										string text3 = comObj2.Text ?? "";
										if (!text3.EndsWith("\r", StringComparison.Ordinal) && !text3.EndsWith("\a", StringComparison.Ordinal) && !text3.EndsWith("\n", StringComparison.Ordinal))
										{
											break;
										}
										comObj2.End--;
									}
									if (comObj2.End > comObj2.Start)
									{
										comObj2.Text = "";
									}
									ComReleaser.Release(ref comObj2);
								}
								Paragraph paragraph3 = cell2.Range.Paragraphs[num3 - 1];
								Document document3 = document;
								object Start = Math.Max(paragraph3.Range.Start, paragraph3.Range.End - 1);
								object End = paragraph3.Range.End;
								Range comObj3 = document3.Range(ref Start, ref End);
								if (comObj3.Text == "\r")
								{
									Range range2 = comObj3;
									End = Type.Missing;
									Start = Type.Missing;
									range2.Delete(ref End, ref Start);
								}
								ComReleaser.Release(ref comObj3);
							}
						}
					}
					catch
					{
					}
					num3--;
				}
				if (document != null && !flag4)
				{
					try
					{
						string text4 = ((rulePackConfig != null && !string.IsNullOrWhiteSpace(rulePackConfig.RecipientHeaderText)) ? rulePackConfig.RecipientHeaderText.Trim() : "Nơi nhận:");
						for (int num4 = cell2.Range.Paragraphs.Count; num4 >= 1; num4--)
						{
							Paragraph paragraph4 = cell2.Range.Paragraphs[num4];
							if (paragraph4.Range.InlineShapes.Count <= 0 && paragraph4.Range.ShapeRange.Count <= 0 && paragraph4.Range.Fields.Count <= 0 && paragraph4.Range.Revisions.Count <= 0)
							{
								string text5 = (paragraph4.Range.Text ?? "").TrimEnd('\r', '\a', '\n');
								if (text5.Length != 0)
								{
									Match match = Regex.Match(text5, "^(\\s*N[ơo]i\\s+nh[ậa]n\\s*(?::\\s*|[\\s\\t\\u00a0\\u3000]+))(.+)$", RegexOptions.IgnoreCase);
									if (match.Success)
									{
										string text6 = match.Groups[2].Value.Trim();
										if (!string.IsNullOrEmpty(text6) && !IsDecorativeSeparatorLine(text6))
										{
											Range comObj4 = paragraph4.Range.Duplicate;
											comObj4.SetRange(paragraph4.Range.Start, Math.Min(paragraph4.Range.Start + text5.Length, Math.Max(paragraph4.Range.Start, paragraph4.Range.End - 1)));
											while (comObj4.End > comObj4.Start)
											{
												string text7 = comObj4.Text ?? "";
												if (!text7.EndsWith("\r", StringComparison.Ordinal) && !text7.EndsWith("\a", StringComparison.Ordinal) && !text7.EndsWith("\n", StringComparison.Ordinal))
												{
													break;
												}
												comObj4.End--;
											}
											if (comObj4.End > comObj4.Start)
											{
												comObj4.Text = text4 + "\r" + text6;
											}
											ComReleaser.Release(ref comObj4);
										}
									}
								}
							}
						}
					}
					catch
					{
					}
				}
				int count = cell2.Range.Paragraphs.Count;
				for (int i = 1; i <= count; i++)
				{
					Paragraph paragraph5 = cell2.Range.Paragraphs[i];
					paragraph5.Format.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
					try
					{
						paragraph5.Format.TabStops.ClearAll();
						paragraph5.Borders.Enable = 0;
						paragraph5.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						paragraph5.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
						paragraph5.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
					}
					catch
					{
					}
					paragraph5.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph5.Format.SpaceBeforeAuto = 0;
					paragraph5.Format.SpaceAfterAuto = 0;
					paragraph5.Format.FirstLineIndent = 0f;
					paragraph5.Format.LeftIndent = 0f;
					paragraph5.Format.RightIndent = 0f;
					paragraph5.Format.SpaceBefore = 0f;
					paragraph5.Format.SpaceAfter = 0f;
					paragraph5.Range.Font.Name = "Times New Roman";
					try
					{
						paragraph5.Range.Font.AllCaps = 0;
						paragraph5.Range.Font.SmallCaps = 0;
					}
					catch
					{
					}
					if (paragraph5.Range.InlineShapes.Count == 0 && paragraph5.Range.ShapeRange.Count == 0)
					{
						NormalizeRecipientParagraph(paragraph5, flag, i == count, rulePackConfig);
						paragraph5 = cell2.Range.Paragraphs[i];
					}
					paragraph5.Format.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
					paragraph5.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph5.Format.SpaceBeforeAuto = 0;
					paragraph5.Format.SpaceAfterAuto = 0;
					paragraph5.Format.FirstLineIndent = 0f;
					paragraph5.Format.LeftIndent = 0f;
					paragraph5.Format.RightIndent = 0f;
					paragraph5.Format.SpaceBefore = 0f;
					paragraph5.Format.SpaceAfter = 0f;
					string text8 = (paragraph5.Range.Text ?? "").TrimEnd('\r', '\a', '\n');
					string text9 = text8.Trim();
					string text10 = ConvertToUnsigned(text9).ToUpperInvariant();
					if (text10.StartsWith("NOI NHAN") || (!string.IsNullOrEmpty(value) && text10.StartsWith(value)))
					{
						paragraph5.Range.Font.Size = size;
						paragraph5.Range.Font.Bold = bold;
						paragraph5.Range.Font.Italic = italic;
						paragraph5.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						int num5 = text8.IndexOf('\v');
						if (flag3)
						{
							if (Regex.IsMatch(text8, "^N[ơo]i\\s+nh[ậa]n:?$", RegexOptions.IgnoreCase) || num5 < 0)
							{
								paragraph5.Range.Font.Underline = WdUnderline.wdUnderlineSingle;
							}
							else
							{
								Match match2 = Regex.Match(text8, "N[ơo]i\\s*nh[ậa]n:?", RegexOptions.IgnoreCase);
								if (match2.Success)
								{
									Range comObj5 = paragraph5.Range.Duplicate;
									comObj5.SetRange(paragraph5.Range.Start + match2.Index, paragraph5.Range.Start + match2.Index + match2.Length);
									comObj5.Font.Underline = WdUnderline.wdUnderlineSingle;
									ComReleaser.Release(ref comObj5);
								}
							}
						}
						if (num5 >= 0)
						{
							int num6 = Math.Min(paragraph5.Range.End - 1, paragraph5.Range.Start + text8.Length);
							int num7 = paragraph5.Range.Start + num5;
							if (num6 > num7)
							{
								Range comObj6 = paragraph5.Range.Duplicate;
								comObj6.SetRange(num7, num6);
								comObj6.Font.Size = size2;
								comObj6.Font.Bold = bold2;
								comObj6.Font.Italic = italic2;
								comObj6.Font.Underline = WdUnderline.wdUnderlineNone;
								ComReleaser.Release(ref comObj6);
							}
						}
					}
					else if (text9.Length > 0)
					{
						paragraph5.Range.Font.Size = size2;
						paragraph5.Range.Font.Bold = bold2;
						paragraph5.Range.Font.Italic = italic2;
						paragraph5.Range.Font.Underline = WdUnderline.wdUnderlineNone;
					}
					else
					{
						paragraph5.Range.Font.Underline = WdUnderline.wdUnderlineNone;
					}
				}
				cell2.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				cell2.Range.ParagraphFormat.SpaceBeforeAuto = 0;
				cell2.Range.ParagraphFormat.SpaceAfterAuto = 0;
				cell2.Range.ParagraphFormat.SpaceBefore = 0f;
				cell2.Range.ParagraphFormat.SpaceAfter = 0f;
				for (int j = 1; j <= cell2.Range.Paragraphs.Count; j++)
				{
					try
					{
						Paragraph paragraph6 = cell2.Range.Paragraphs[j];
						paragraph6.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
						paragraph6.Format.SpaceBeforeAuto = 0;
						paragraph6.Format.SpaceAfterAuto = 0;
						paragraph6.Format.SpaceBefore = 0f;
						paragraph6.Format.SpaceAfter = 0f;
						paragraph6.Format.FirstLineIndent = 0f;
						paragraph6.Format.LeftIndent = 0f;
						paragraph6.Format.RightIndent = 0f;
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

		public static void FormatExistingSignatureTable(Table tbl, RulePackType rulePack, ProfileModel profile = null)
		{
			if (tbl == null)
			{
				return;
			}
			try
			{
				tbl.Title = "HNA_SignatureTemplate";
			}
			catch
			{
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
			if (HeaderRebuilder.HasVisualContent(tbl.Range.Document, tbl.Range, ignoreHorizontalLines: true))
			{
				try
				{
					UnderlineFormatter.DeleteHeaderHorizontalLineShapes(tbl.Range.Document, tbl.Range);
				}
				catch
				{
				}
				try
				{
					for (int k = 1; k <= tbl.Rows.Count; k++)
					{
						if (tbl.Rows[k].Cells.Count >= 2)
						{
							Cell cell2 = tbl.Rows[k].Cells[1];
							if (ConvertToUnsigned(cell2.Range.Text ?? "").ToUpperInvariant().Contains("NOI NHAN"))
							{
								FormatRecipientCell(cell2, rulePack, profile);
							}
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
				return;
			}
			try
			{
				UnderlineFormatter.DeleteHeaderHorizontalLineShapes(tbl.Range.Document, tbl.Range);
			}
			catch
			{
			}
			try
			{
				tbl.Borders.Enable = 0;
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
				bool flag = rulePack == RulePackType.HD05_VPTW;
				bool flag2 = RulePackTraits.IsYouthUnion(rulePack);
				RulePackConfig rulePackConfig = profile?.CustomConfig;
				ComponentStyle componentStyle = profile?.GetComponentStyle(SemanticRole.SignAuthority);
				ComponentStyle componentStyle2 = profile?.GetComponentStyle(SemanticRole.SignTitle);
				ComponentStyle componentStyle3 = profile?.GetComponentStyle(SemanticRole.SignerName);
				float size = rulePackConfig?.SizeQuyenHanKy ?? componentStyle2?.SizePt ?? componentStyle?.SizePt ?? 14f;
				int bold = ((rulePackConfig == null) ? ((componentStyle == null) ? (-1) : (componentStyle.Bold ? (-1) : 0)) : (rulePackConfig.BoldQuyenHanKy ? (-1) : 0));
				int italic = ((rulePackConfig == null) ? ((componentStyle != null) ? (componentStyle.Italic ? (-1) : 0) : 0) : (rulePackConfig.ItalicQuyenHanKy ? (-1) : 0));
				int bold2 = ((rulePackConfig == null) ? ((componentStyle2 == null) ? ((!flag && !flag2) ? (-1) : 0) : (componentStyle2.Bold ? (-1) : 0)) : (rulePackConfig.BoldChucVuKy ? (-1) : 0));
				int italic2 = ((rulePackConfig == null) ? ((componentStyle2 != null) ? (componentStyle2.Italic ? (-1) : 0) : 0) : (rulePackConfig.ItalicChucVuKy ? (-1) : 0));
				float size2 = rulePackConfig?.SizeChuKy ?? componentStyle3?.SizePt ?? 14f;
				int bold3 = ((rulePackConfig == null) ? ((componentStyle3 == null) ? (-1) : (componentStyle3.Bold ? (-1) : 0)) : (rulePackConfig.BoldChuKy ? (-1) : 0));
				int italic3 = ((rulePackConfig == null) ? ((componentStyle3 != null) ? (componentStyle3.Italic ? (-1) : 0) : 0) : (rulePackConfig.ItalicChuKy ? (-1) : 0));
				int num2 = ((rulePackConfig != null) ? Math.Max(1, Math.Min(10, rulePackConfig.SignatureBlankLines)) : 4);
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
				float num4 = UnitConverter.MmToPt(rulePackConfig != null && rulePackConfig.RecipientColumnMm > 0f ? rulePackConfig.RecipientColumnMm : 75f);
				float num5 = num3 - num4;
				if (num5 < UnitConverter.MmToPt(85f))
				{
					num5 = UnitConverter.MmToPt(85f);
				}
				tbl.PreferredWidthType = WdPreferredWidthType.wdPreferredWidthPoints;
				tbl.PreferredWidth = num4 + num5;
				try
				{
					tbl.Columns[1].Width = num4;
				}
				catch
				{
				}
				try
				{
					tbl.Columns[2].Width = num5;
				}
				catch
				{
				}
				for (int l = 1; l <= tbl.Rows.Count; l++)
				{
					try
					{
						if (tbl.Rows[l].Cells.Count >= 2)
						{
							tbl.Rows[l].Cells[1].LeftPadding = 0f;
							tbl.Rows[l].Cells[1].RightPadding = 0f;
							tbl.Rows[l].Cells[1].TopPadding = 0f;
							tbl.Rows[l].Cells[1].BottomPadding = 0f;
							tbl.Rows[l].Cells[2].LeftPadding = 0f;
							tbl.Rows[l].Cells[2].RightPadding = 0f;
							tbl.Rows[l].Cells[2].TopPadding = 0f;
							tbl.Rows[l].Cells[2].BottomPadding = 0f;
							tbl.Rows[l].Cells[1].Width = num4;
							tbl.Rows[l].Cells[2].Width = num5;
						}
					}
					catch
					{
					}
				}
				for (int m = 1; m <= tbl.Rows.Count; m++)
				{
					try
					{
						if (tbl.Rows[m].Cells.Count >= 2)
						{
							FormatRecipientCell(tbl.Rows[m].Cells[1], rulePack, profile);
						}
					}
					catch
					{
					}
				}
				int column = ((tbl.Columns.Count < 2) ? 1 : 2);
				Cell cell3 = tbl.Cell(1, column);
				int num6 = cell3.Range.Paragraphs.Count;
				while (num6 >= 1 && cell3.Range.Paragraphs.Count > 1)
				{
					try
					{
						Paragraph paragraph = cell3.Range.Paragraphs[num6];
						if (IsDecorativeSeparatorLine((paragraph.Range.Text ?? "").TrimEnd('\r', '\a', '\n').Trim()) && paragraph.Range.InlineShapes.Count == 0 && paragraph.Range.ShapeRange.Count == 0)
						{
							if (num6 < cell3.Range.Paragraphs.Count)
							{
								Range range = paragraph.Range;
								object Unit = Type.Missing;
								object Count = Type.Missing;
								range.Delete(ref Unit, ref Count);
							}
							else
							{
								Range comObj = paragraph.Range.Duplicate;
								int length = (paragraph.Range.Text ?? "").TrimEnd('\r', '\a', '\n').Length;
								if (length > 0)
								{
									comObj.SetRange(paragraph.Range.Start, paragraph.Range.Start + length);
									comObj.Text = "";
								}
								ComReleaser.Release(ref comObj);
							}
						}
					}
					catch
					{
					}
					num6--;
				}
				bool flag3 = !string.IsNullOrEmpty((cell3.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
					.Trim());
				cell3.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				cell3.Range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				cell3.Range.ParagraphFormat.SpaceBeforeAuto = 0;
				cell3.Range.ParagraphFormat.SpaceAfterAuto = 0;
				cell3.Range.ParagraphFormat.SpaceBefore = 0f;
				cell3.Range.ParagraphFormat.SpaceAfter = 0f;
				cell3.Range.ParagraphFormat.FirstLineIndent = 0f;
				cell3.Range.ParagraphFormat.LeftIndent = 0f;
				cell3.Range.ParagraphFormat.RightIndent = 0f;
				cell3.Range.Font.Name = "Times New Roman";
				try
				{
					cell3.Range.ParagraphFormat.Borders.Enable = 0;
					foreach (Paragraph paragraph3 in cell3.Range.Paragraphs)
					{
						paragraph3.Range.Font.Underline = WdUnderline.wdUnderlineNone;
						paragraph3.Range.ParagraphFormat.Borders.Enable = 0;
						paragraph3.Borders[WdBorderType.wdBorderTop].LineStyle = WdLineStyle.wdLineStyleNone;
						paragraph3.Borders[WdBorderType.wdBorderBottom].LineStyle = WdLineStyle.wdLineStyleNone;
						paragraph3.Borders[WdBorderType.wdBorderHorizontal].LineStyle = WdLineStyle.wdLineStyleNone;
					}
				}
				catch
				{
				}
				bool flag4 = RulePackTraits.UsesRankBeforeSignerName(rulePack);
				bool flag5 = tbl.Rows.Count >= 2;
				int count = cell3.Range.Paragraphs.Count;
				int num7 = -1;
				if (flag3 && !flag5)
				{
					for (int num8 = count; num8 >= 1; num8--)
					{
						string text = (cell3.Range.Paragraphs[num8].Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
						if (text.Length > 0)
						{
							string[] array = text.Split(new char[1] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
							if (!IsSignerTitleOrAuthorityLine(text) && (!RegexPatterns.MilitaryRank.IsMatch(text) || array.Length >= 4))
							{
								num7 = num8;
							}
							break;
						}
					}
				}
				int num9 = -1;
				if (flag3 && !flag5 && num7 > 1)
				{
					for (int num10 = num7 - 1; num10 >= 1; num10--)
					{
						if ((cell3.Range.Paragraphs[num10].Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim()
							.Length > 0)
						{
							num9 = num10;
							break;
						}
					}
				}
				if (num9 > 0 && num7 > num9)
				{
					int num11 = num7 - 1 - num9;
					int num12 = ((rulePackConfig != null) ? num2 : 3);
					int num13 = ((rulePackConfig != null) ? num2 : 5);
					if (num11 < num12)
					{
						int num14 = num12 - num11;
						for (int n = 0; n < num14; n++)
						{
							try
							{
								cell3.Range.Paragraphs[num9].Range.InsertParagraphAfter();
							}
							catch
							{
							}
						}
					}
					else if (num11 > num13)
					{
						int num15 = num11 - num2;
						for (int num16 = 0; num16 < num15; num16++)
						{
							try
							{
								Range range2 = cell3.Range.Paragraphs[num9 + 1].Range;
								object Unit2 = Missing.Value;
								object Count2 = Missing.Value;
								range2.Delete(ref Unit2, ref Count2);
							}
							catch
							{
							}
						}
					}
					count = cell3.Range.Paragraphs.Count;
					for (int num17 = count; num17 >= 1; num17--)
					{
						if ((cell3.Range.Paragraphs[num17].Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim()
							.Length > 0)
						{
							num7 = num17;
							break;
						}
					}
				}
				bool flag6 = false;
				bool flag7 = false;
				for (int num18 = 1; num18 <= count; num18++)
				{
					Paragraph paragraph2 = cell3.Range.Paragraphs[num18];
					try
					{
						paragraph2.Format.TabStops.ClearAll();
						Range range3;
						object Unit3;
						object Count3;
						for (int num19 = 0; paragraph2.Range.Characters.Count > 1 && num19++ < 30; range3 = paragraph2.Range.Characters[1], Unit3 = Missing.Value, Count3 = Missing.Value, range3.Delete(ref Unit3, ref Count3))
						{
							switch (paragraph2.Range.Characters[1].Text)
							{
							case " ":
							case "\t":
							case "\u00a0":
							case "\u3000":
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
						bool flag8 = num18 == num7;
						bool flag9 = paragraph2.Range.Font.AllCaps != 0 || paragraph2.Range.Font.SmallCaps != 0;
						string text2 = paragraph2.Range.Text ?? "";
						int num20 = text2.Length;
						while (num20 > 0 && (text2[num20 - 1] == '\r' || text2[num20 - 1] == '\a'))
						{
							num20--;
						}
						if (num20 > 0 && paragraph2.Range.Fields.Count == 0)
						{
							string text3 = text2.Substring(0, num20);
							string text4 = text3;
							if (flag8 && !flag4 && IsAllUpperText(text3))
							{
								text4 = ViCulture.TextInfo.ToTitleCase(text3.ToLower(ViCulture));
							}
							else if (!flag8 && (flag9 || IsSignerTitleOrAuthorityLine(text3)) && !IsAllUpperText(text3) && !text3.StartsWith("Q.") && text3.IndexOf('(') < 0)
							{
								text4 = text3.ToUpper(ViCulture);
							}
							if (text4 != text3)
							{
								Range comObj2 = paragraph2.Range.Duplicate;
								comObj2.SetRange(paragraph2.Range.Start, paragraph2.Range.Start + num20);
								comObj2.Text = text4;
								ComReleaser.Release(ref comObj2);
							}
						}
						if (flag9)
						{
							paragraph2.Range.Font.AllCaps = 0;
							paragraph2.Range.Font.SmallCaps = 0;
						}
					}
					catch
					{
					}
					paragraph2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					paragraph2.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph2.Format.SpaceBeforeAuto = 0;
					paragraph2.Format.SpaceAfterAuto = 0;
					paragraph2.Format.FirstLineIndent = 0f;
					paragraph2.Format.LeftIndent = 0f;
					paragraph2.Format.RightIndent = 0f;
					paragraph2.Format.SpaceBefore = 0f;
					paragraph2.Format.SpaceAfter = 0f;
					paragraph2.Range.Font.Name = "Times New Roman";
					paragraph2.Range.Font.Underline = WdUnderline.wdUnderlineNone;
					string text5 = (paragraph2.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
					string unsignedUpper = ConvertToUnsigned(text5).ToUpperInvariant();
					if (num18 == num7 && text5.Length > 1)
					{
						paragraph2.Range.Font.Size = size2;
						paragraph2.Range.Font.Bold = bold3;
						paragraph2.Range.Font.Italic = italic3;
						paragraph2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph2.Format.SpaceBefore = 18f;
						paragraph2.Format.SpaceAfter = 0f;
					}
					else if (num18 > num9 && num18 < num7 && num9 > 0)
					{
						paragraph2.Range.Font.Size = size;
						paragraph2.Range.Font.Bold = 0;
						paragraph2.Range.Font.Italic = 0;
						paragraph2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						paragraph2.Format.SpaceBefore = 0f;
						paragraph2.Format.SpaceAfter = 6f;
						paragraph2.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					}
					else if (flag4 && RegexPatterns.MilitaryRank.IsMatch(text5))
					{
						paragraph2.Range.Font.Size = size2;
						paragraph2.Range.Font.Bold = bold3;
						paragraph2.Range.Font.Italic = italic3;
						paragraph2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					}
					else if (IsSignAuthorityHeaderLine(text5, unsignedUpper))
					{
						flag6 = true;
						paragraph2.Range.Font.Size = size;
						paragraph2.Range.Font.Bold = bold;
						paragraph2.Range.Font.Italic = italic;
						paragraph2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					}
					else if (flag6 && !flag7 && num18 < num9 && !LooksLikeSignPositionLine(text5, unsignedUpper))
					{
						paragraph2.Range.Font.Size = size;
						paragraph2.Range.Font.Bold = bold;
						paragraph2.Range.Font.Italic = italic;
						paragraph2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					}
					else if (text5.Length > 0)
					{
						flag7 = true;
						paragraph2.Range.Font.Size = size;
						paragraph2.Range.Font.Bold = bold2;
						paragraph2.Range.Font.Italic = italic2;
						paragraph2.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					}
				}
				if (tbl.Rows.Count < 2)
				{
					return;
				}
				try
				{
					Row row = tbl.Rows[tbl.Rows.Count];
					row.HeightRule = WdRowHeightRule.wdRowHeightAtLeast;
					row.Height = UnitConverter.MmToPt(38f);
					int num21 = ((row.Cells.Count < 2) ? 1 : 2);
					if (row.Cells.Count >= num21)
					{
						Cell cell4 = row.Cells[num21];
						cell4.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
						cell4.Range.Font.Name = "Times New Roman";
						cell4.Range.Font.Size = 14f;
						cell4.Range.Font.Bold = -1;
						cell4.Range.ParagraphFormat.SpaceBefore = UnitConverter.MmToPt(30f);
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

		public static Table RebuildSignatureCleanly(Document doc, SignatureData data, RulePackType rulePack, Table existingTable = null, int? targetInsertPos = null, ProfileModel profile = null, bool allowPlaceholders = false)
		{
			if (doc == null)
			{
				return null;
			}
			if (data == null)
			{
				data = ComponentDataExtractor.ExtractSignatureData(doc, existingTable, rulePack, allowPlaceholders);
			}
			int num = -1;
			if (existingTable == null)
			{
				existingTable = FindExistingSignatureTable(doc);
			}
			if (existingTable != null)
			{
				if (HeaderRebuilder.HasVisualContent(doc, existingTable.Range, ignoreHorizontalLines: true))
				{
					UnderlineFormatter.DeleteHeaderHorizontalLineShapes(doc, existingTable.Range);
					FormatExistingSignatureTable(existingTable, rulePack, profile);
					return existingTable;
				}
				try
				{
					UnderlineFormatter.DeleteHeaderHorizontalLineShapes(doc, existingTable.Range);
					num = existingTable.Range.Start;
					int end = existingTable.Range.End;
					Table table = null;
					try
					{
						for (int i = 1; i <= doc.Tables.Count; i++)
						{
							Table table2 = doc.Tables[i];
							if (table2.Range.Start != num && table2.Range.Start >= end && table2.Range.Start <= end + 150 && HnaVB.WordEngine.Interop.DocMark.Is(table2.Title, "HNA_SignatureTemplate") && IsLikelySignatureTable(doc, table2))
							{
								table = table2;
								break;
							}
						}
					}
					catch
					{
					}
					existingTable.Delete();
					if (table != null)
					{
						try
						{
							table.Delete();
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
			else if (!allowPlaceholders)
			{
				try
				{
					int num2 = LastContentParagraphIndex(doc);
					int num3 = Math.Max(1, num2 - 30);
					int num4 = 0;
					int num5 = 0;
					bool flag = false;
					for (int j = num3; j <= num2; j++)
					{
						Paragraph paragraph = doc.Paragraphs[j];
						if (paragraph.Range.Tables.Count != 0)
						{
							continue;
						}
						string text = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
							.Trim();
						if (text.Length == 0 || IsDecorativeSeparatorLine(text))
						{
							if (flag)
							{
								num5 = j;
							}
						}
						else if (!flag)
						{
							if (HasStrictSignatureAnchorLine(text))
							{
								flag = true;
								num4 = j;
								num5 = j;
							}
						}
						else
						{
							if (text.Length > 120)
							{
								break;
							}
							num5 = j;
						}
					}
					if (num4 > 0 && num5 >= num4)
					{
						num = doc.Paragraphs[num4].Range.Start;
						try
						{
							object Start = doc.Paragraphs[num4].Range.Start;
							object End = doc.Paragraphs[num5].Range.End;
							Range comObj = doc.Range(ref Start, ref End);
							UnderlineFormatter.DeleteHeaderHorizontalLineShapes(doc, comObj);
							ComReleaser.Release(ref comObj);
						}
						catch
						{
						}
						for (int num6 = num5; num6 >= num4; num6--)
						{
							try
							{
								Paragraph paragraph2 = doc.Paragraphs[num6];
								if (paragraph2.Range.Tables.Count == 0)
								{
									object Unit = Missing.Value;
									object Count = Missing.Value;
									paragraph2.Range.Delete(ref Unit, ref Count);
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
			Range range;
			if (num >= 0)
			{
				int num7 = Math.Min(num, Math.Max(0, doc.Content.End - 1));
				object Start2 = num7;
				object End2 = num7;
				range = doc.Range(ref Start2, ref End2);
			}
			else if (targetInsertPos.HasValue)
			{
				int num8 = Math.Min(targetInsertPos.Value, Math.Max(0, doc.Content.End - 1));
				object Start3 = num8;
				object End3 = num8;
				range = doc.Range(ref Start3, ref End3);
			}
			else
			{
				Range content = doc.Content;
				object Direction = WdCollapseDirection.wdCollapseEnd;
				content.Collapse(ref Direction);
				content.InsertParagraphAfter();
				range = doc.Content;
				Range range2 = range;
				object Direction2 = WdCollapseDirection.wdCollapseEnd;
				range2.Collapse(ref Direction2);
			}
			int num9 = HeaderRebuilder.EnsureNotAdjacentToTable(doc, range.Start);
			object Start4 = num9;
			object End4 = num9;
			range = doc.Range(ref Start4, ref End4);
			Tables tables = doc.Tables;
			Range range3 = range;
			object DefaultTableBehavior = Missing.Value;
			object AutoFitBehavior = Missing.Value;
			Table table3 = tables.Add(range3, 1, 2, ref DefaultTableBehavior, ref AutoFitBehavior);
			table3.Borders.Enable = 0;
			List<string> list = new List<string>();
			if (data.Recipients != null && data.Recipients.Count > 0)
			{
				list.Add("Nơi nhận:");
				list.AddRange(data.Recipients);
			}
			else if (allowPlaceholders)
			{
				list.Add("Nơi nhận:");
				if (rulePack == RulePackType.HD05_VPTW)
				{
					list.Add("- Như trên,");
					list.Add("- Lưu Văn phòng.");
				}
				else
				{
					list.Add("- Như trên;");
					list.Add(RulePackTraits.IsYouthUnion(rulePack) ? "- Lưu VP." : "- Lưu: VT.");
				}
			}
			table3.Cell(1, 1).Range.Text = ((list.Count > 0) ? string.Join("\r", list.ToArray()) : "");
			List<string> list2 = new List<string>();
			if (!string.IsNullOrEmpty(data.Authority))
			{
				string[] array = data.Authority.Split(new char[2] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
				for (int k = 0; k < array.Length; k++)
				{
					string text2 = array[k].Trim();
					if (!string.IsNullOrEmpty(text2))
					{
						list2.Add(text2);
					}
				}
			}
			if (!string.IsNullOrEmpty(data.Title))
			{
				string[] array = data.Title.Split(new char[2] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
				for (int k = 0; k < array.Length; k++)
				{
					string text3 = array[k].Trim();
					if (!string.IsNullOrEmpty(text3))
					{
						list2.Add(text3);
					}
				}
			}
			string text4 = ((!string.IsNullOrEmpty(data.SignerName)) ? data.SignerName : (allowPlaceholders ? "Nguyễn Văn A" : ""));
			if (RulePackTraits.UsesRankBeforeSignerName(rulePack) && !string.IsNullOrEmpty(data.MilitaryRank) && !string.IsNullOrEmpty(text4) && !text4.ToLowerInvariant().Contains(data.MilitaryRank.ToLowerInvariant()))
			{
				text4 = data.MilitaryRank.Trim() + " " + text4.Trim();
			}
			if (!string.IsNullOrEmpty(text4))
			{
				list2.Add("");
				list2.Add("");
				list2.Add("");
				list2.Add("");
				list2.Add(text4);
			}
			table3.Cell(1, 2).Range.Text = ((list2.Count > 0) ? string.Join("\r", list2.ToArray()) : "");
			ResetInheritedFormatting(table3);
			FormatExistingSignatureTable(table3, rulePack, profile);
			try
			{
				Range range4 = table3.Range;
				object Direction3 = WdCollapseDirection.wdCollapseEnd;
				range4.Collapse(ref Direction3);
				if (range4.End >= doc.Content.End - 2)
				{
					range4.InsertParagraphAfter();
					range4.Collapse(ref Direction3);
				}
				range4.Select();
			}
			catch
			{
			}
			return table3;
		}

		public static Table AutoInsertMissingSignature(Document doc, RulePackType rulePack, ProfileModel profile = null, UserPersonalization personalization = null, bool skipExistingChecks = false)
		{
			if (doc == null)
			{
				return null;
			}
			if (!skipExistingChecks)
			{
				if (IsDocumentAttachedToDecision(doc) && FindExistingSignatureTable(doc) == null)
				{
					Range content = doc.Content;
					object Direction = WdCollapseDirection.wdCollapseEnd;
					content.Collapse(ref Direction);
					content.InsertAfter("\r\n./.");
					return null;
				}
				if (FindExistingSignatureTable(doc) != null || IsDocEndingWithSignatureBlock(doc) || HasRawSignatureCueNearEnd(doc))
				{
					return null;
				}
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
			SignerProfile signer = userPersonalization?.GetSelectedSigner();
			RecipientProfile recipient = userPersonalization?.GetSelectedRecipient();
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
			return SignerBlockBuilder.InsertOrUpdateSignerTable(doc, profileModel, signer, recipient, skipExistingSearch: true, moveSelection: false);
		}

		private static bool IsSignAuthorityHeaderLine(string rawText, string unsignedUpper)
		{
			if (string.IsNullOrWhiteSpace(rawText))
			{
				return false;
			}
			if (RegexPatterns.SignAuthority.IsMatch(rawText))
			{
				return true;
			}
			string text = unsignedUpper ?? "";
			if (!text.StartsWith("TM.") && !text.StartsWith("TM ") && !text.StartsWith("KT.") && !text.StartsWith("KT ") && !text.StartsWith("TL.") && !text.StartsWith("TL ") && !text.StartsWith("TUQ.") && !text.StartsWith("TUQ ") && !text.StartsWith("T/M") && !text.StartsWith("K/T") && !text.StartsWith("T/L") && !text.StartsWith("Q. ") && !text.StartsWith("THAY MAT") && !text.StartsWith("KY THAY") && !text.StartsWith("THUA LENH"))
			{
				return text.StartsWith("THUA UY QUYEN");
			}
			return true;
		}

		private static bool LooksLikeSignPositionLine(string rawText, string unsignedUpper)
		{
			if (string.IsNullOrWhiteSpace(rawText))
			{
				return false;
			}
			if (RegexPatterns.SignPosition.IsMatch(rawText))
			{
				return true;
			}
			string text = unsignedUpper ?? "";
			if (!text.StartsWith("BI THU") && !text.StartsWith("PHO BI THU") && !text.StartsWith("TONG BI THU") && !text.StartsWith("CHU NHIEM") && !text.StartsWith("PHO CHU NHIEM") && !text.StartsWith("TRUONG BAN") && !text.StartsWith("PHO TRUONG BAN") && !text.StartsWith("CHANH VAN PHONG") && !text.StartsWith("PHO CHANH VAN PHONG") && !text.StartsWith("CHU TICH") && !text.StartsWith("PHO CHU TICH") && !text.StartsWith("GIAM DOC") && !text.StartsWith("PHO GIAM DOC") && !text.StartsWith("UY VIEN") && !text.StartsWith("CUC TRUONG") && !text.StartsWith("VIEN TRUONG") && !text.StartsWith("HIEU TRUONG") && !text.StartsWith("BO TRUONG") && !text.StartsWith("THU TRUONG") && !text.StartsWith("TRUONG PHONG") && !text.StartsWith("CHINH UY") && !text.StartsWith("TU LENH"))
			{
				return text.StartsWith("CHI HUY");
			}
			return true;
		}
	}
}
