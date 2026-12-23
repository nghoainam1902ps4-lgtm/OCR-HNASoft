using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using HnaVB.Core.Rules;
using HnaVB.Core.Serialization;

namespace HnaVB.WordEngine.Builders
{
	public static class ComponentDataExtractor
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

		public static HeaderData ExtractHeaderData(Document doc, Table existingTable, RulePackType rulePack)
		{
			return ExtractHeaderData(doc, existingTable, rulePack, allowPlaceholders: false);
		}

		public static HeaderData ExtractHeaderData(Document doc, Table existingTable, RulePackType rulePack, bool allowPlaceholders)
		{
			HeaderData headerData = new HeaderData();
			if (doc == null)
			{
				return headerData;
			}
			List<string> list = new List<string>();
			string text = string.Empty;
			string text2 = string.Empty;
			if (existingTable != null)
			{
				try
				{
					int count = existingTable.Rows.Count;
					_ = existingTable.Columns.Count;
					for (int i = 1; i <= count; i++)
					{
						Row row = existingTable.Rows[i];
						for (int j = 1; j <= row.Cells.Count; j++)
						{
							string text3 = (row.Cells[j].Range.Text ?? "").Replace("\a", "").Trim();
							if (string.IsNullOrEmpty(text3))
							{
								continue;
							}
							string[] array = text3.Split(new char[3] { '\r', '\n', '\v' }, StringSplitOptions.RemoveEmptyEntries);
							bool recipientCell = false;
							for (int k = 0; k < array.Length; k++)
							{
								string text4 = array[k].Trim();
								if (string.IsNullOrEmpty(text4))
								{
									continue;
								}
								if (recipientCell)
								{
									headerData.RecipientLines.Add(text4);
									continue;
								}
								string text5 = ConvertToUnsigned(text4).ToUpperInvariant();
								if (text5.Contains("CONG HOA XA HOI") || HeaderRebuilder.IsMottoLine(text5) || HeaderRebuilder.ContainsOrganizationTitle(text5))
								{
									continue;
								}
								if (HeaderRebuilder.IsAsteriskLine(text4))
								{
									headerData.HasAsterisk = true;
								}
								else
								{
									if (HeaderRebuilder.IsSeparatorLine(text4))
									{
										continue;
									}
									if (HeaderRebuilder.IsDocNumberLine(text4) || RegexPatterns.DocumentNumberGeneral.IsMatch(text4))
									{
										if (string.IsNullOrEmpty(text))
										{
											text = text4;
										}
									}
									else if (HeaderRebuilder.IsHeaderDateText(text5))
									{
										if (string.IsNullOrEmpty(text2))
										{
											text2 = text4;
										}
									}
									else
									{
										if (text5.StartsWith("KINH GUI") || text5.StartsWith("KINH TRINH") || RegexPatterns.DirectRecipient.IsMatch(text4))
										{
											recipientCell = true;
											headerData.RecipientLines.Add(text4);
											continue;
										}
										if (RegexPatterns.DispatchSubject.IsMatch(text4) || text5.StartsWith("V/V ") || text5.StartsWith("V/V:") || text5.StartsWith("V/V.") || (!string.IsNullOrEmpty(headerData.DispatchSubject) && !HeaderRebuilder.IsNationalOrMottoText(text5) && !RegexPatterns.AdminAgency.IsMatch(text4) && !RegexPatterns.PartyAgency.IsMatch(text4)))
										{
											if (string.IsNullOrEmpty(headerData.DispatchSubject))
											{
												headerData.DispatchSubject = text4;
											}
											else
											{
												headerData.DispatchSubject = headerData.DispatchSubject + " " + text4;
											}
										}
										else
										{
											if (!string.IsNullOrEmpty(headerData.DispatchSubject))
											{
												continue;
											}
											List<string> list2 = HeaderRebuilder.SplitCompoundAgencyLine(text4);
											if (list2 != null && list2.Count > 0)
											{
												foreach (string item in list2)
												{
													if (!list.Contains(item))
													{
														list.Add(item);
													}
												}
											}
											else if (!list.Contains(text4))
											{
												list.Add(text4);
											}
										}
									}
								}
							}
						}
					}
					if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(text2))
					{
						int end = existingTable.Range.End;
						for (int l = 1; l <= Math.Min(doc.Paragraphs.Count, 15); l++)
						{
							Paragraph paragraph = doc.Paragraphs[l];
							if (paragraph.Range.Start < end || paragraph.Range.Tables.Count != 0)
							{
								continue;
							}
							string text6 = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
								.Trim();
							if (!string.IsNullOrEmpty(text6))
							{
								if (HeaderRebuilder.IsDocumentTitle(text6))
								{
									break;
								}
								string text7 = ConvertToUnsigned(text6).ToUpperInvariant();
								if (string.IsNullOrEmpty(text) && (HeaderRebuilder.IsDocNumberLine(text6) || RegexPatterns.DocumentNumberGeneral.IsMatch(text6)))
								{
									text = text6;
								}
								else if (string.IsNullOrEmpty(text2) && HeaderRebuilder.IsHeaderDateText(text7))
								{
									text2 = text6;
								}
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
				int num = Math.Min(doc.Paragraphs.Count, 12);
				int num2 = Math.Min(doc.Paragraphs.Count, 80);
				bool flag = false;
				for (int m = 1; m <= num; m++)
				{
					Paragraph paragraph2 = doc.Paragraphs[m];
					if (paragraph2.Range.Tables.Count > 0)
					{
						if (num < num2)
						{
							num++;
						}
						continue;
					}
					string text8 = (paragraph2.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim();
					if (string.IsNullOrEmpty(text8))
					{
						continue;
					}
					string text9 = ConvertToUnsigned(text8).ToUpperInvariant();
					if (HeaderRebuilder.IsDocumentTitle(text9) || RegexPatterns.DirectRecipient.IsMatch(text8) || RegexPatterns.LegalGround.IsMatch(text8) || text9.StartsWith("KINH GUI") || text9.StartsWith("CAN CU") || Regex.IsMatch(text9, "^(DIEU\\s+\\d+|CHUONG\\s+[IVXLCDM\\d]+|[IVXLCDM]+\\.)\\b") || (text8.Length > 90 && (text8.EndsWith(".") || text8.EndsWith(";"))))
					{
						break;
					}
					string[] array = (text8.Contains("\t") ? text8.Split('\t') : new string[1] { text8 });
					for (int k = 0; k < array.Length; k++)
					{
						string text10 = array[k].Trim();
						if (string.IsNullOrEmpty(text10))
						{
							continue;
						}
						string text11 = ConvertToUnsigned(text10).ToUpperInvariant();
						if (HeaderRebuilder.IsNationalOrMottoText(text11) || Regex.IsMatch(text11, "^VIET\\s*NAM\\.?$"))
						{
							flag = true;
						}
						else if (HeaderRebuilder.IsAsteriskLine(text10))
						{
							headerData.HasAsterisk = true;
						}
						else
						{
							if (HeaderRebuilder.IsSeparatorLine(text10))
							{
								continue;
							}
							if (HeaderRebuilder.IsDocNumberLine(text10) || RegexPatterns.DocumentNumberGeneral.IsMatch(text10))
							{
								flag = true;
								if (string.IsNullOrEmpty(text))
								{
									text = text10;
								}
							}
							else if (HeaderRebuilder.IsHeaderDateText(text11))
							{
								flag = true;
								if (string.IsNullOrEmpty(text2))
								{
									text2 = text10;
								}
							}
							else
							{
								if (text11.StartsWith("KINH GUI") || text11.StartsWith("KINH TRINH") || RegexPatterns.DirectRecipient.IsMatch(text10))
								{
									continue;
								}
								if (RegexPatterns.DispatchSubject.IsMatch(text10) || text11.StartsWith("V/V ") || text11.StartsWith("V/V:") || text11.StartsWith("V/V.") || !string.IsNullOrEmpty(headerData.DispatchSubject))
								{
									if (string.IsNullOrEmpty(headerData.DispatchSubject))
									{
										headerData.DispatchSubject = text10;
									}
									else
									{
										headerData.DispatchSubject = headerData.DispatchSubject + "\r" + text10;
									}
								}
								else
								{
									if (!string.IsNullOrEmpty(headerData.DispatchSubject) || (!RegexPatterns.PartyAgency.IsMatch(text10) && !RegexPatterns.YouthUnionAgency.IsMatch(text10) && !RegexPatterns.MilitaryAgency.IsMatch(text10) && !RegexPatterns.AdminAgency.IsMatch(text10) && (!flag || list.Count >= 2 || text10.Length > 80 || text10.EndsWith("."))))
									{
										continue;
									}
									List<string> list3 = HeaderRebuilder.SplitCompoundAgencyLine(text10);
									if (list3 != null && list3.Count > 0)
									{
										foreach (string item2 in list3)
										{
											if (!list.Contains(item2))
											{
												list.Add(item2);
											}
										}
									}
									else if (!list.Contains(text10))
									{
										list.Add(text10);
									}
								}
							}
						}
					}
				}
			}
			if (list.Count == 1)
			{
				headerData.IssuingAgency = list[0].Trim();
				headerData.SuperiorAgency = "";
				headerData.HasExtractedAgency = true;
			}
			else if (list.Count == 2)
			{
				if (HeaderRebuilder.IsSingleAgencySplitInTwo(list[0], list[1]))
				{
					headerData.SuperiorAgency = "";
					headerData.IssuingAgency = list[0].Trim() + " " + list[1].Trim();
				}
				else
				{
					headerData.SuperiorAgency = list[0].Trim();
					headerData.IssuingAgency = list[1].Trim();
				}
				headerData.HasExtractedAgency = true;
			}
			else if (list.Count == 3)
			{
				if (HeaderRebuilder.IsSingleAgencySplitInTwo(list[0], list[1]) && HeaderRebuilder.StartsWithAgencyKeyword(list[2]))
				{
					headerData.SuperiorAgency = list[0].Trim() + " " + list[1].Trim();
					headerData.IssuingAgency = list[2].Trim();
				}
				else if (!HeaderRebuilder.StartsWithAgencyKeyword(list[2]) || HeaderRebuilder.IsSingleAgencySplitInTwo(list[1], list[2]))
				{
					headerData.SuperiorAgency = list[0].Trim();
					headerData.IssuingAgency = list[1].Trim() + " " + list[2].Trim();
				}
				else
				{
					headerData.SuperiorAgency = list[0].Trim() + " " + list[1].Trim();
					headerData.IssuingAgency = list[2].Trim();
				}
				headerData.HasExtractedAgency = true;
			}
			else if (list.Count >= 4)
			{
				if (HeaderRebuilder.IsSingleAgencySplitInTwo(list[list.Count - 2], list[list.Count - 1]) || !HeaderRebuilder.StartsWithAgencyKeyword(list[list.Count - 1]))
				{
					headerData.IssuingAgency = list[list.Count - 2].Trim() + " " + list[list.Count - 1].Trim();
					headerData.SuperiorAgency = string.Join(" ", list.GetRange(0, list.Count - 2).ToArray()).Trim();
				}
				else
				{
					headerData.IssuingAgency = list[list.Count - 1].Trim();
					headerData.SuperiorAgency = string.Join(" ", list.GetRange(0, list.Count - 1).ToArray()).Trim();
				}
				headerData.HasExtractedAgency = true;
			}
			if (allowPlaceholders && !headerData.HasExtractedAgency)
			{
				AgencyProfile agencyProfile = null;
				try
				{
					agencyProfile = new JsonProfileRepository().LoadPersonalization()?.GetSelectedAgency();
				}
				catch
				{
				}
				if (agencyProfile != null && (!string.IsNullOrEmpty(agencyProfile.AgencyName) || !string.IsNullOrEmpty(agencyProfile.ParentAgency)))
				{
					headerData.SuperiorAgency = agencyProfile.ParentAgency ?? "";
					headerData.IssuingAgency = agencyProfile.AgencyName ?? "";
					headerData.Location = agencyProfile.Location ?? "";
					if (string.IsNullOrEmpty(text))
					{
						string text12 = ((!string.IsNullOrEmpty(agencyProfile.CodePrefix)) ? agencyProfile.CodePrefix : (RulePackTraits.IsYouthUnion(rulePack) ? "ĐTN" : (RulePackTraits.UsesOrganizationHeader(rulePack) ? "ĐU" : "UBND")));
						headerData.DocNumber = (RulePackTraits.IsYouthUnion(rulePack) ? ("Số:     -.../" + text12) : (RulePackTraits.UsesOrganizationHeader(rulePack) ? ("Số     -" + text12) : ("Số:       /" + text12)));
					}
					if (string.IsNullOrEmpty(text2))
					{
						string text13 = ((!string.IsNullOrEmpty(agencyProfile.Location)) ? agencyProfile.Location.Trim() : "...");
						headerData.DateText = text13 + ", ngày       tháng       năm 20...";
					}
				}
				else if (string.IsNullOrEmpty(headerData.IssuingAgency))
				{
					if (rulePack == RulePackType.HD05_VPTW)
					{
						headerData.SuperiorAgency = "TỈNH ỦY...";
						headerData.IssuingAgency = "ĐẢNG ỦY...";
						headerData.HasAsterisk = true;
					}
					else if (RulePackTraits.IsYouthUnion(rulePack))
					{
						headerData.SuperiorAgency = "TỈNH ĐOÀN...";
						headerData.IssuingAgency = "BCH ĐOÀN...";
						headerData.HasAsterisk = true;
					}
					else if (rulePack == RulePackType.TT68_2023_BQP)
					{
						headerData.SuperiorAgency = "BỘ QUỐC PHÒNG";
						headerData.IssuingAgency = "BỘ CHỈ HUY QUÂN SỰ...";
					}
					else
					{
						headerData.SuperiorAgency = "ỦY BAN NHÂN DÂN TỈNH...";
						headerData.IssuingAgency = "SỞ...";
					}
				}
			}
			if (!string.IsNullOrEmpty(text))
			{
				headerData.DocNumber = HeaderRebuilder.NormalizeDocNumber(text, rulePack);
			}
			if (!string.IsNullOrEmpty(text2))
			{
				headerData.DateText = HeaderRebuilder.NormalizeDocDate(text2);
			}
			return headerData;
		}

		public static SignatureData ExtractSignatureData(Document doc, Table existingTable, RulePackType rulePack)
		{
			return ExtractSignatureData(doc, existingTable, rulePack, allowPlaceholders: false);
		}

		public static SignatureData ExtractSignatureData(Document doc, Table existingTable, RulePackType rulePack, bool allowPlaceholders)
		{
			SignatureData signatureData = new SignatureData();
			if (doc == null)
			{
				return signatureData;
			}
			List<string> list = new List<string>();
			List<string> list2 = new List<string>();
			bool flag = false;
			if (existingTable != null)
			{
				try
				{
					int count = existingTable.Rows.Count;
					for (int i = 1; i <= count; i++)
					{
						Row row = existingTable.Rows[i];
						int count2 = row.Cells.Count;
						for (int j = 1; j <= count2; j++)
						{
							string text = (row.Cells[j].Range.Text ?? "").Replace("\a", "").Trim();
							if (string.IsNullOrEmpty(text))
							{
								continue;
							}
							string[] array = text.Split(new char[3] { '\r', '\n', '\v' }, StringSplitOptions.RemoveEmptyEntries);
							List<string> list3 = new List<string>();
							string[] array2 = array;
							for (int k = 0; k < array2.Length; k++)
							{
								string text2 = array2[k].Trim();
								if (text2.Length == 0)
								{
									continue;
								}
								Match match = Regex.Match(text2, "^N[ơo]i\\s+nh[ậa]n\\s*(?::\\s*|[\\s\\t\\u00a0\\u3000]+)(.+)$", RegexOptions.IgnoreCase);
								if (match.Success)
								{
									list3.Add("Nơi nhận:");
									string text3 = match.Groups[1].Value.Trim();
									if (!string.IsNullOrEmpty(text3) && !SignatureRebuilder.IsDecorativeSeparatorLine(text3))
									{
										list3.Add(text3);
									}
								}
								else
								{
									list3.Add(text2);
								}
							}
							string[] array3 = list3.ToArray();
							bool flag2 = ConvertToUnsigned(text).ToUpperInvariant().Contains("NOI NHAN");
							bool flag3 = false;
							array2 = array3;
							for (int k = 0; k < array2.Length; k++)
							{
								string text4 = array2[k].Trim();
								if (text4.Length > 0 && (SignatureRebuilder.IsSignerTitleOrAuthorityLine(text4) || RegexPatterns.MilitaryRank.IsMatch(text4)))
								{
									flag3 = true;
									break;
								}
							}
							bool flag4 = flag3 && !flag2;
							bool flag5 = flag2 && !flag3;
							array2 = array3;
							for (int k = 0; k < array2.Length; k++)
							{
								string text5 = array2[k].Trim();
								if (text5.Length == 0 || SignatureRebuilder.IsDecorativeSeparatorLine(text5))
								{
									continue;
								}
								string text6 = ConvertToUnsigned(text5).ToUpperInvariant();
								bool num = text6.StartsWith("NOI NHAN") || text5.StartsWith("-") || text5.StartsWith("+") || text5.StartsWith("•") || text5.StartsWith("–") || text6.StartsWith("LUU") || text6.Contains("LUU:") || text6.Contains("NHU TREN") || text6.Contains("NHU THANH PHAN");
								bool flag6 = SignatureRebuilder.IsSignerTitleOrAuthorityLine(text5) || RegexPatterns.MilitaryRank.IsMatch(text5);
								if (num && !flag6)
								{
									if (!list.Contains(text5))
									{
										list.Add(text5);
									}
								}
								else if (flag6 || flag4)
								{
									list2.Add(text5);
								}
								else if (flag5)
								{
									if (!list.Contains(text5))
									{
										list.Add(text5);
									}
								}
								else if (j == count2 && count2 >= 2)
								{
									list2.Add(text5);
								}
								else if (count2 == 1 && !flag2)
								{
									list2.Add(text5);
								}
								else if (!list.Contains(text5))
								{
									list.Add(text5);
								}
							}
						}
					}
					bool flag7 = false;
					foreach (string item in list2)
					{
						ConvertToUnsigned(item).ToUpperInvariant();
						if (!SignatureRebuilder.IsSignerTitleOrAuthorityLine(item) && !RegexPatterns.MilitaryRank.IsMatch(item) && item.Length >= 4 && item.Length <= 40)
						{
							flag7 = true;
							break;
						}
					}
					if (!flag7)
					{
						try
						{
							int end = existingTable.Range.End;
							for (int l = 1; l <= doc.Tables.Count; l++)
							{
								Table table = doc.Tables[l];
								if (table.Range.Start == existingTable.Range.Start || table.Range.Start < end || table.Range.Start > end + 150 || !SignatureRebuilder.IsLikelySignatureTable(doc, table))
								{
									continue;
								}
								for (int m = 1; m <= table.Rows.Count; m++)
								{
									Row row2 = table.Rows[m];
									int count3 = row2.Cells.Count;
									if (count3 >= 1)
									{
										string text7 = (row2.Cells[count3].Range.Text ?? "").Replace("\a", "").Trim();
										if (text7.Length > 0 && !list2.Contains(text7))
										{
											list2.Add(text7);
										}
									}
								}
								break;
							}
						}
						catch
						{
						}
						try
						{
							int end2 = existingTable.Range.End;
							int count4 = doc.Paragraphs.Count;
							for (int n = Math.Max(1, count4 - 6); n <= count4; n++)
							{
								Paragraph paragraph = doc.Paragraphs[n];
								if (paragraph.Range.Start >= end2 && paragraph.Range.Tables.Count == 0)
								{
									string text8 = (paragraph.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
										.Trim();
									if (text8.Length >= 4 && text8.Length <= 40 && !text8.Contains(":") && !text8.StartsWith("-") && !list2.Contains(text8))
									{
										list2.Add(text8);
									}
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
			else
			{
				int num2 = SignatureRebuilder.LastContentParagraphIndex(doc);
				int num3 = Math.Max(1, num2 - 30);
				bool flag8 = false;
				bool flag9 = false;
				for (int num4 = num3; num4 <= num2; num4++)
				{
					Paragraph paragraph2 = doc.Paragraphs[num4];
					if (paragraph2.Range.Tables.Count != 0)
					{
						continue;
					}
					string[] array2 = (paragraph2.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Split(new char[1] { '\v' }, StringSplitOptions.RemoveEmptyEntries);
					foreach (string text9 in array2)
					{
						string text10 = text9.Trim();
						if (string.IsNullOrEmpty(text10))
						{
							continue;
						}
						if (text10.Length > 120)
						{
							if (flag8)
							{
								num4 = num2 + 1;
								break;
							}
							continue;
						}
						string text11 = ConvertToUnsigned(text10).ToUpperInvariant();
						if (text11.StartsWith("DIEU ") || text11.Contains("CHIU TRACH NHIEM") || text11.Contains("THI HANH"))
						{
							if (flag8)
							{
								num4 = num2 + 1;
								break;
							}
						}
						else
						{
							if (!SignatureRebuilder.HasStrictSignatureAnchorLine(text9) && !flag8)
							{
								continue;
							}
							flag8 = true;
							flag = true;
							bool flag10 = text9.StartsWith("\t") || text9.StartsWith("   ") || paragraph2.Format.Alignment == WdParagraphAlignment.wdAlignParagraphRight;
							string leftRecipient = "";
							string rightSigner = "";
							string[] array4 = Regex.Split(text9.Trim(), "\\t+|\\s{2,}");
							List<string> list4 = new List<string>();
							string[] array5 = array4;
							foreach (string text12 in array5)
							{
								if (!string.IsNullOrEmpty(text12) && !string.IsNullOrEmpty(text12.Trim()))
								{
									list4.Add(text12.Trim());
								}
							}
							if (list4.Count >= 2 && (list4[0] == "-" || list4[0] == "+" || list4[0] == "*" || list4[0] == "–" || list4[0] == "—"))
							{
								list4[1] = list4[0] + " " + list4[1];
								list4.RemoveAt(0);
							}
							string[] array6 = list4.ToArray();
							if (array6.Length >= 2)
							{
								SignatureRebuilder.SplitTabSignatureColumns(array6, out leftRecipient, out rightSigner);
							}
							else if (array6.Length == 1)
							{
								string text13 = array6[0];
								string text14 = ConvertToUnsigned(text13).ToUpperInvariant();
								if (text14.Contains("NOI NHAN") || text13.StartsWith("-") || text13.StartsWith("+") || text13.StartsWith("•") || text13.StartsWith("–") || text14.Contains("LUU") || text14.Contains("NHU TREN") || text14.Contains("NHU THANH PHAN"))
								{
									flag9 = true;
									leftRecipient = text13;
								}
								else if (SignatureRebuilder.IsSignerTitleOrAuthorityLine(text13) || RegexPatterns.MilitaryRank.IsMatch(text13))
								{
									flag9 = false;
									rightSigner = text13;
								}
								else if (flag10 && !text13.EndsWith(";"))
								{
									flag9 = false;
									rightSigner = text13;
								}
								else if (flag9 && (text13.EndsWith(";") || text13.EndsWith(",") || text13.Split(new char[1] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Length > 5))
								{
									leftRecipient = text13;
								}
								else if (text13.Split(new char[1] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Length <= 5 && !text13.StartsWith("-") && !text13.EndsWith(";") && !text13.EndsWith(","))
								{
									rightSigner = text13;
								}
								else
								{
									leftRecipient = text13;
								}
							}
							string text15 = "";
							if (!string.IsNullOrEmpty(rightSigner))
							{
								string text16 = ConvertToUnsigned(rightSigner).ToUpperInvariant();
								if (!SignatureRebuilder.IsSignerTitleOrAuthorityLine(rightSigner) && (text16.StartsWith("LUU") || text16.Contains("LUU:") || text16.Contains("LUU ") || text16.Contains("LUU.") || text16.Contains("NHU TREN") || text16.Contains("NHU THANH PHAN") || text16.Contains("NOI NHAN") || rightSigner.StartsWith("-") || rightSigner.StartsWith("+")))
								{
									if (string.IsNullOrEmpty(leftRecipient))
									{
										leftRecipient = rightSigner;
									}
									else if (SignatureRebuilder.IsRecipientHeaderOnly(leftRecipient) || rightSigner.StartsWith("-") || rightSigner.StartsWith("+"))
									{
										text15 = rightSigner;
									}
									else
									{
										leftRecipient = leftRecipient + " " + rightSigner;
									}
									rightSigner = "";
								}
							}
							if (!string.IsNullOrEmpty(rightSigner) && (rightSigner.ToUpperInvariant().Contains("NOI NHAN") || rightSigner.ToLowerInvariant().Contains("nơi nhận")))
							{
								rightSigner = Regex.Replace(rightSigner, "(?i)nơi\\s*nhận\\s*:?\\s*", "").Trim();
								bool flag11 = false;
								foreach (string item2 in list)
								{
									if (item2.ToLowerInvariant().Contains("nơi nhận"))
									{
										flag11 = true;
										break;
									}
								}
								if (!flag11 && !leftRecipient.ToLowerInvariant().Contains("nơi nhận"))
								{
									if (!string.IsNullOrEmpty(leftRecipient))
									{
										list.Add("Nơi nhận:");
									}
									else
									{
										leftRecipient = "Nơi nhận:";
									}
								}
							}
							if (!string.IsNullOrEmpty(leftRecipient))
							{
								Match match2 = Regex.Match(leftRecipient, "^N[ơo]i\\s+nh[ậa]n\\s*(?::\\s*|[\\s\\t\\u00a0\\u3000]+)(.+)$", RegexOptions.IgnoreCase);
								if (match2.Success)
								{
									if (!list.Contains("Nơi nhận:"))
									{
										list.Add("Nơi nhận:");
									}
									string text17 = match2.Groups[1].Value.Trim();
									if (!string.IsNullOrEmpty(text17) && !list.Contains(text17))
									{
										list.Add(text17);
									}
								}
								else if (!list.Contains(leftRecipient))
								{
									list.Add(leftRecipient);
								}
							}
							if (!string.IsNullOrEmpty(text15) && !list.Contains(text15))
							{
								list.Add(text15);
							}
							if (!string.IsNullOrEmpty(rightSigner))
							{
								list2.Add(rightSigner);
							}
						}
					}
				}
			}
			foreach (string item3 in list)
			{
				string text18 = Regex.Replace(item3, "[\\t\\u00a0\\u3000]+", " ").Trim();
				if (text18.Length == 0 || SignatureRebuilder.IsDecorativeSeparatorLine(text18) || ConvertToUnsigned(text18).ToUpperInvariant().StartsWith("NOI NHAN"))
				{
					continue;
				}
				switch (text18)
				{
				case "-":
				case "+":
				case "•":
				case "–":
				case "—":
					continue;
				}
				text18 = ((!text18.StartsWith("-") && !text18.StartsWith("+") && !text18.StartsWith("–") && !text18.StartsWith("—") && !text18.StartsWith("*")) ? ("- " + text18) : Regex.Replace(text18, "^[-+*–—]\\s*", "- "));
				if (!signatureData.Recipients.Contains(text18))
				{
					signatureData.Recipients.Add(text18);
				}
			}
			if (allowPlaceholders && signatureData.Recipients.Count == 0)
			{
				signatureData.Recipients.Add("- Như trên;");
				signatureData.Recipients.Add("- Lưu: VT.");
			}
			List<string> list5 = new List<string>();
			string text19 = string.Empty;
			for (int num6 = 0; num6 < list2.Count; num6++)
			{
				string text20 = list2[num6].Trim();
				string text21 = ConvertToUnsigned(text20).ToUpperInvariant();
				if (RegexPatterns.SignAuthority.IsMatch(text20) || text21.StartsWith("TM.") || text21.StartsWith("KT.") || text21.StartsWith("TL.") || text21.StartsWith("TUQ.") || text21.StartsWith("T/M") || text21.StartsWith("K/T") || text21.StartsWith("T/L") || text21.StartsWith("Q. "))
				{
					signatureData.Authority = (string.IsNullOrEmpty(signatureData.Authority) ? text20 : (signatureData.Authority + "\r\n" + text20));
				}
				else if (RegexPatterns.MilitaryRank.IsMatch(text20))
				{
					if (string.IsNullOrEmpty(signatureData.MilitaryRank))
					{
						Match match3 = RegexPatterns.MilitaryRank.Match(text20);
						if (match3.Success)
						{
							signatureData.MilitaryRank = match3.Value.Trim();
						}
					}
					if (text20.Length > 10 && string.IsNullOrEmpty(text19))
					{
						text19 = text20;
					}
				}
				else if (SignatureRebuilder.IsSignerTitleOrAuthorityLine(text20))
				{
					signatureData.Title = (string.IsNullOrEmpty(signatureData.Title) ? text20 : (signatureData.Title + "\r\n" + text20));
				}
				else if (num6 == list2.Count - 1 && text20.Length >= 4 && text20.Length <= 40 && !text21.Contains("KY") && !text21.Contains("DONG DAU"))
				{
					text19 = text20;
				}
				else
				{
					list5.Add(text20);
				}
			}
			if (string.IsNullOrEmpty(signatureData.Title) && list5.Count > 0)
			{
				if (list5.Count == 1)
				{
					signatureData.Title = list5[0];
				}
				else
				{
					if (string.IsNullOrEmpty(signatureData.Authority))
					{
						signatureData.Authority = list5[0];
					}
					signatureData.Title = list5[list5.Count - 1];
				}
			}
			if (!(signatureData.HasExtractedSignature = ((existingTable == null) ? (flag && (list.Count > 0 || list2.Count > 0 || !string.IsNullOrEmpty(text19))) : (list.Count > 0 || list2.Count > 0))))
			{
				if (!allowPlaceholders)
				{
					return signatureData;
				}
				SignerProfile signerProfile = null;
				RecipientProfile recipientProfile = null;
				try
				{
					UserPersonalization userPersonalization = new JsonProfileRepository().LoadPersonalization();
					signerProfile = userPersonalization?.GetSelectedSigner();
					recipientProfile = userPersonalization?.GetSelectedRecipient();
				}
				catch
				{
				}
				if (signerProfile != null)
				{
					string text22 = (signerProfile.AuthorityTitle ?? "").Trim();
					string text23 = (signerProfile.Position ?? "").Trim();
					if (!string.IsNullOrEmpty(text22))
					{
						string[] array7 = text22.Split(new char[2] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
						if (!string.IsNullOrEmpty(text23))
						{
							bool flag13 = false;
							string[] array2 = array7;
							for (int k = 0; k < array2.Length; k++)
							{
								if (array2[k].Trim().Equals(text23.Trim(), StringComparison.OrdinalIgnoreCase))
								{
									flag13 = true;
									break;
								}
							}
							if (flag13)
							{
								if (array7.Length >= 2)
								{
									signatureData.Authority = string.Join("\r\n", from text25 in array7.Take(array7.Length - 1)
										select text25.Trim());
									signatureData.Title = array7[array7.Length - 1].Trim();
								}
								else
								{
									signatureData.Authority = "";
									signatureData.Title = array7[0].Trim();
								}
							}
							else
							{
								signatureData.Authority = string.Join("\r\n", array7.Select((string text25) => text25.Trim()));
								signatureData.Title = text23.Trim();
							}
						}
						else if (array7.Length >= 2)
						{
							signatureData.Authority = string.Join("\r\n", from text25 in array7.Take(array7.Length - 1)
								select text25.Trim());
							signatureData.Title = array7[array7.Length - 1].Trim();
						}
						else
						{
							signatureData.Authority = array7[0].Trim();
							signatureData.Title = "";
						}
					}
					else
					{
						signatureData.Authority = "";
						signatureData.Title = text23;
					}
					signatureData.SignerName = signerProfile.FullName ?? "";
					signatureData.MilitaryRank = signerProfile.MilitaryRank ?? "";
					if (!string.IsNullOrEmpty(signerProfile.RecipientList))
					{
						signatureData.Recipients.Clear();
						string[] array2 = signerProfile.RecipientList.Split(new char[2] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
						for (int k = 0; k < array2.Length; k++)
						{
							string text24 = array2[k].Trim();
							if (!string.IsNullOrEmpty(text24))
							{
								signatureData.Recipients.Add(text24);
							}
						}
					}
					else if (recipientProfile != null && recipientProfile.GetFormattedItems().Count > 0)
					{
						signatureData.Recipients.Clear();
						signatureData.Recipients.AddRange(recipientProfile.GetFormattedItems());
					}
				}
				else
				{
					signatureData.SignerName = "Nguyễn Văn A";
					if (rulePack == RulePackType.HD05_VPTW)
					{
						signatureData.Authority = "T/M BAN CHẤP HÀNH";
						signatureData.Title = "BÍ THƯ";
					}
					else if (RulePackTraits.IsYouthUnion(rulePack))
					{
						signatureData.Authority = "TM. BAN THƯỜNG VỤ";
						signatureData.Title = "BÍ THƯ";
					}
					else
					{
						signatureData.Authority = "TM. ỦY BAN NHÂN DÂN";
						signatureData.Title = "CHỦ TỊCH";
					}
				}
			}
			else
			{
				signatureData.SignerName = ((!string.IsNullOrEmpty(text19)) ? text19 : (allowPlaceholders ? "Nguyễn Văn A" : ""));
				if (allowPlaceholders && string.IsNullOrEmpty(signatureData.Title))
				{
					if (rulePack == RulePackType.HD05_VPTW)
					{
						if (string.IsNullOrEmpty(signatureData.Authority))
						{
							signatureData.Authority = "T/M BAN CHẤP HÀNH";
						}
						signatureData.Title = "BÍ THƯ";
					}
					else if (RulePackTraits.IsYouthUnion(rulePack))
					{
						if (string.IsNullOrEmpty(signatureData.Authority))
						{
							signatureData.Authority = "TM. BAN THƯỜNG VỤ";
						}
						signatureData.Title = "BÍ THƯ";
					}
					else
					{
						if (string.IsNullOrEmpty(signatureData.Authority))
						{
							signatureData.Authority = "TM. ỦY BAN NHÂN DÂN";
						}
						signatureData.Title = "CHỦ TỊCH";
					}
				}
			}
			return signatureData;
		}

		public static TitleAbstractData ExtractTitleAbstractData(Document doc)
		{
			TitleAbstractData titleAbstractData = new TitleAbstractData();
			if (doc == null)
			{
				return titleAbstractData;
			}
			int num = Math.Min(doc.Paragraphs.Count, 25);
			int num2 = -1;
			for (int i = 1; i <= num; i++)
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
					string text2 = ConvertToUnsigned(text).ToUpperInvariant();
					if (HeaderRebuilder.IsDocumentTitle(text))
					{
						titleAbstractData.DocumentType = text.ToUpperInvariant();
						titleAbstractData.IsDispatch = false;
						num2 = i;
						break;
					}
					if (RegexPatterns.DispatchSubject.IsMatch(text) || text2.StartsWith("V/V ") || text2.StartsWith("V/V:"))
					{
						titleAbstractData.IsDispatch = true;
						titleAbstractData.SubjectText = text;
						return titleAbstractData;
					}
				}
			}
			if (num2 > 0)
			{
				List<string> list = new List<string>();
				int num3 = Math.Min(doc.Paragraphs.Count, num2 + 5);
				for (int j = num2 + 1; j <= num3; j++)
				{
					Paragraph paragraph2 = doc.Paragraphs[j];
					if (paragraph2.Range.Tables.Count > 0)
					{
						break;
					}
					string text3 = (paragraph2.Range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "")
						.Trim();
					if (!string.IsNullOrEmpty(text3) && !HeaderRebuilder.IsSeparatorLine(text3))
					{
						if (RegexPatterns.LegalGround.IsMatch(text3) || text3.StartsWith("Căn cứ ") || text3.StartsWith("Điều ") || text3.StartsWith("I.") || text3.StartsWith("1."))
						{
							break;
						}
						list.Add(text3);
					}
				}
				titleAbstractData.SubjectText = string.Join("\r\n", list.ToArray());
			}
			return titleAbstractData;
		}
	}
}
