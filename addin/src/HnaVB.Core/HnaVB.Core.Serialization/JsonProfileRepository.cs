using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Web.Script.Serialization;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Interfaces;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using HnaVB.Core.Rules;

namespace HnaVB.Core.Serialization
{
	public class JsonProfileRepository : IProfileRepository
	{
		private readonly string _configFilePath;

		private readonly JavaScriptSerializer _serializer;

		public JsonProfileRepository(string customConfigPath = null)
		{
			_configFilePath = ((!string.IsNullOrEmpty(customConfigPath)) ? customConfigPath : Constants.ConfigFilePath);
			_serializer = new JavaScriptSerializer
			{
				MaxJsonLength = 10485760
			};
		}

		public List<ProfileModel> GetAllProfiles()
		{
			return new List<ProfileModel>
			{
				ND30Rules.CreateProfile(),
				HD05Rules.CreateProfile(),
				TT68Rules.CreateProfile(),
				HD29Rules.CreateProfile(),
				CANDRules.CreateProfile(),
				CongDoanRules.CreateProfile()
			};
		}

		public ProfileModel GetProfile(string profileId)
		{
			if (string.IsNullOrEmpty(profileId))
			{
				return ND30Rules.CreateProfile();
			}
			string text = profileId.ToUpperInvariant();
			if (text.Contains("CDVN") || text.Contains("QD933") || text.Contains("CONGDOAN"))
			{
				return CongDoanRules.CreateProfile();
			}
			if (text.Contains("CAND") || text.Contains("CONG_AN") || text.Contains("BCA"))
			{
				return CANDRules.CreateProfile();
			}
			if (text.Contains("DOAN") || text.Contains("HD29") || text.Contains("TWDTN") || text.Contains("YOUTH"))
			{
				return HD29Rules.CreateProfile();
			}
			if (text.Contains("DANG") || text.Contains("HD05") || text.Contains("05HD"))
			{
				return HD05Rules.CreateProfile();
			}
			if (text.Contains("TT68") || text.Contains("BQP") || text.Contains("MILITARY"))
			{
				return TT68Rules.CreateProfile();
			}
			return ND30Rules.CreateProfile();
		}

		public ProfileModel GetDefaultProfile(RulePackType rulePack)
		{
			switch (rulePack)
			{
			case RulePackType.HD05_VPTW:
				return HD05Rules.CreateProfile();
			case RulePackType.TT68_2023_BQP:
				return TT68Rules.CreateProfile();
			case RulePackType.HD29_TWDTN:
				return HD29Rules.CreateProfile();
			case RulePackType.CAND_TT26_BCA:
				return CANDRules.CreateProfile();
			case RulePackType.CONGDOAN_QD933_TLD:
				return CongDoanRules.CreateProfile();
			default:
				return ND30Rules.CreateProfile();
			}
		}

		public void SaveProfile(ProfileModel profile)
		{
		}

		/// <summary>Tệp mặc định của add-in: phần quy chuẩn thể thức đọc / ghi ở cấu hình chung với app OCR.</summary>
		private bool UsesShared => string.Equals(_configFilePath, Constants.ConfigFilePath, StringComparison.OrdinalIgnoreCase);

		public UserPersonalization LoadPersonalization()
		{
			UserPersonalization personalization = LoadLocal();
			if (UsesShared)
			{
				KieuBridge.Attach(personalization);
			}
			return personalization;
		}

		private UserPersonalization LoadLocal()
		{
			try
			{
				if (File.Exists(_configFilePath))
				{
					try
					{
						string json = File.ReadAllText(_configFilePath, Encoding.UTF8);
						UserPersonalization userPersonalization = ParsePersonalizationJson(json);
						if (userPersonalization != null)
						{
							return userPersonalization;
						}
					}
					catch
					{
					}
				}
				string path = _configFilePath + ".bak";
				if (File.Exists(path))
				{
					try
					{
						string json2 = File.ReadAllText(path, Encoding.UTF8);
						UserPersonalization userPersonalization2 = ParsePersonalizationJson(json2);
						if (userPersonalization2 != null)
						{
							try
							{
								SavePersonalization(userPersonalization2);
							}
							catch
							{
							}
							return userPersonalization2;
						}
					}
					catch
					{
					}
				}
				string directoryName = Path.GetDirectoryName(_configFilePath);
				if (!string.IsNullOrEmpty(directoryName))
				{
					string path2 = Path.Combine(directoryName, "user_presets.json");
					if (File.Exists(path2))
					{
						try
						{
							string json3 = File.ReadAllText(path2, Encoding.UTF8);
							UserPersonalization userPersonalization3 = ParsePersonalizationJson(json3);
							if (userPersonalization3 != null)
							{
								try
								{
									SavePersonalization(userPersonalization3);
								}
								catch
								{
								}
								return userPersonalization3;
							}
						}
						catch
						{
						}
					}
				}
				string path3 = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "user_presets.json");
				if (File.Exists(path3))
				{
					try
					{
						string json4 = File.ReadAllText(path3, Encoding.UTF8);
						UserPersonalization userPersonalization4 = ParsePersonalizationJson(json4);
						if (userPersonalization4 != null)
						{
							try
							{
								SavePersonalization(userPersonalization4);
							}
							catch
							{
							}
							return userPersonalization4;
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
			UserPersonalization userPersonalization5 = UserPersonalization.CreateDefault();
			try
			{
				SavePersonalization(userPersonalization5);
			}
			catch
			{
			}
			return userPersonalization5;
		}

		private static List<Dictionary<string, object>> SerializeAgencies(List<AgencyProfile> agencies, bool includeLegacyPartyKeys = false)
		{
			List<Dictionary<string, object>> list = new List<Dictionary<string, object>>();
			if (agencies == null)
			{
				return list;
			}
			foreach (AgencyProfile agency in agencies)
			{
				if (agency != null)
				{
					Dictionary<string, object> dictionary = new Dictionary<string, object>
					{
						{
							"id",
							agency.Id ?? string.Empty
						},
						{
							"alias",
							agency.Alias ?? string.Empty
						},
						{
							"parent_agency",
							agency.ParentAgency ?? string.Empty
						},
						{
							"agency_name",
							agency.AgencyName ?? string.Empty
						},
						{
							"extra_agency_line",
							agency.UseThreeLines ? (agency.ExtraAgencyLine ?? string.Empty) : string.Empty
						},
						{
							"extra_agency_line_2",
							(agency.UseThreeLines && agency.UseFourLines) ? (agency.ExtraAgencyLine2 ?? string.Empty) : string.Empty
						},
						{ "use_three_lines", agency.UseThreeLines },
						{
							"use_four_lines",
							agency.UseThreeLines && agency.UseFourLines
						},
						{ "middle_line_bold", agency.MiddleLineBold },
						{ "third_line_bold", agency.ThirdLineBold },
						{
							"location",
							agency.Location ?? string.Empty
						},
						{
							"code_prefix",
							agency.CodePrefix ?? string.Empty
						},
						{
							"rule_pack",
							(int)agency.RulePack
						},
						{ "rule_pack_id", agency.RulePackId ?? string.Empty }
					};
					if (includeLegacyPartyKeys)
					{
						dictionary["parent_party"] = agency.ParentAgency ?? string.Empty;
						dictionary["party_name"] = agency.AgencyName ?? string.Empty;
					}
					list.Add(dictionary);
				}
			}
			return list;
		}

		private static List<AgencyProfile> DeserializeAgencies(ArrayList arr, RulePackType defaultRulePack, bool checkLegacyPartyKeys = false)
		{
			List<AgencyProfile> list = new List<AgencyProfile>();
			if (arr == null)
			{
				return list;
			}
			foreach (object item in arr)
			{
				if (!(item is Dictionary<string, object> dictionary))
				{
					continue;
				}
				string parentAgency = ((checkLegacyPartyKeys && dictionary.ContainsKey("parent_party") && !dictionary.ContainsKey("parent_agency")) ? GetString(dictionary, "parent_party") : ((checkLegacyPartyKeys && string.IsNullOrEmpty(GetString(dictionary, "parent_agency")) && dictionary.ContainsKey("parent_party")) ? GetString(dictionary, "parent_party") : GetString(dictionary, "parent_agency")));
				parentAgency = parentAgency?.Replace("VÀ PHÁT TRIỂN NÔNG THÔN\r\nVIỆT NAM – CHI NHÁNH ...", "VÀ PHÁT TRIỂN NÔNG THÔN VIỆT NAM\r\nCHI NHÁNH ...");          // mẫu đặt sẵn của bản trước ngắt dòng trước chữ VIỆT NAM
				string agencyName = ((checkLegacyPartyKeys && dictionary.ContainsKey("party_name") && !dictionary.ContainsKey("agency_name")) ? GetString(dictionary, "party_name") : ((checkLegacyPartyKeys && string.IsNullOrEmpty(GetString(dictionary, "agency_name")) && dictionary.ContainsKey("party_name")) ? GetString(dictionary, "party_name") : GetString(dictionary, "agency_name")));
				RulePackType rulePack = defaultRulePack;
				if (dictionary.ContainsKey("rule_pack") && dictionary["rule_pack"] != null)
				{
					try
					{
						int num = Convert.ToInt32(dictionary["rule_pack"]);
						if (Enum.IsDefined(typeof(RulePackType), num))
						{
							rulePack = (RulePackType)num;
						}
					}
					catch
					{
					}
				}
				string text = GetString(dictionary, "extra_agency_line");
				string text2 = GetString(dictionary, "extra_agency_line_2");
				bool flag = GetBool(dictionary, "use_four_lines", !string.IsNullOrWhiteSpace(text2));
				bool useThreeLines = GetBool(dictionary, "use_three_lines", flag || !string.IsNullOrWhiteSpace(text));
				bool middleLineBold = GetBool(dictionary, "middle_line_bold", defaultValue: true);
				bool thirdLineBold = GetBool(dictionary, "third_line_bold", defaultValue: true);
				list.Add(new AgencyProfile(GetString(dictionary, "id"), GetString(dictionary, "alias"), parentAgency, agencyName, GetString(dictionary, "location"), GetString(dictionary, "code_prefix"), rulePack, text, useThreeLines, middleLineBold, text2, flag, thirdLineBold)
					{ RulePackId = dictionary.ContainsKey("rule_pack_id") ? GetString(dictionary, "rule_pack_id") : string.Empty });
			}
			return list;
		}

		public Dictionary<string, object> BuildPersonalizationDictionary(UserPersonalization personalization)
		{
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			dictionary["agencies_admin"] = SerializeAgencies(personalization.AgenciesAdmin);
			dictionary["agencies_party"] = SerializeAgencies(personalization.AgenciesParty, includeLegacyPartyKeys: true);
			dictionary["agencies_military"] = SerializeAgencies(personalization.AgenciesMilitary);
			dictionary["agencies_custom"] = SerializeAgencies(personalization.AgenciesCustom);
			dictionary["agencies_youth"] = SerializeAgencies(personalization.AgenciesYouth);
			dictionary["signers_admin"] = SerializeSigners(personalization.SignersAdmin);
			dictionary["signers_party"] = SerializeSigners(personalization.SignersParty);
			dictionary["signers_military"] = SerializeSigners(personalization.SignersMilitary);
			dictionary["signers_custom"] = SerializeSigners(personalization.SignersCustom);
			dictionary["signers_youth"] = SerializeSigners(personalization.SignersYouth);
			dictionary["signers_list"] = SerializeSigners((personalization.SignersCustom != null && personalization.SignersCustom.Count > 0) ? personalization.SignersCustom : personalization.Signers);
			List<Dictionary<string, object>> list = new List<Dictionary<string, object>>();
			if (personalization.Recipients != null)
			{
				foreach (RecipientProfile recipient in personalization.Recipients)
				{
					list.Add(new Dictionary<string, object>
					{
						{ "id", recipient.Id },
						{ "title", recipient.Title },
						{ "content", recipient.Content },
						{
							"rule_pack",
							(int)recipient.RulePack
						}
					});
				}
			}
			dictionary["recipients_list"] = list;
			if (personalization.DocTitles != null)
			{
				List<Dictionary<string, object>> list2 = new List<Dictionary<string, object>>();
				foreach (DocTitleProfile docTitle in personalization.DocTitles)
				{
					list2.Add(new Dictionary<string, object>
					{
						{ "id", docTitle.Id },
						{ "alias", docTitle.Alias },
						{ "doc_type", docTitle.DocType },
						{ "subject", docTitle.Subject },
						{
							"rule_pack",
							(int)docTitle.RulePack
						},
						{ "rule_pack_id", docTitle.RulePackId ?? string.Empty }
					});
				}
				dictionary["doc_titles"] = list2;
			}
			if (personalization.SpecialMarks != null)
			{
				List<Dictionary<string, object>> list3 = new List<Dictionary<string, object>>();
				foreach (SpecialMarkProfile specialMark in personalization.SpecialMarks)
				{
					list3.Add(new Dictionary<string, object>
					{
						{ "id", specialMark.Id },
						{ "alias", specialMark.Alias },
						{ "mark_text", specialMark.MarkText },
						{ "is_red", specialMark.IsRed },
						{
							"rule_pack",
							(int)specialMark.RulePack
						},
						{ "rule_pack_id", specialMark.RulePackId ?? string.Empty }
					});
				}
				dictionary["special_marks"] = list3;
			}
			if (personalization.RulePackConfigs != null && personalization.RulePackConfigs.Count > 0)
			{
				List<Dictionary<string, object>> list4 = new List<Dictionary<string, object>>();
				foreach (RulePackConfig rulePackConfig in personalization.RulePackConfigs)
				{
					list4.Add(new Dictionary<string, object>
					{
						{ "id", rulePackConfig.Id },
						{ "name", rulePackConfig.Name },
						{ "description", rulePackConfig.Description },
						{ "is_builtin", rulePackConfig.IsBuiltIn },
						{
							"base_type",
							(int)rulePackConfig.BaseType
						},
						{ "paper_size", rulePackConfig.PaperSize },
						{ "is_portrait", rulePackConfig.IsPortrait },
						{ "margin_top_mm", rulePackConfig.MarginTopMm },
						{ "margin_bottom_mm", rulePackConfig.MarginBottomMm },
						{ "margin_left_mm", rulePackConfig.MarginLeftMm },
						{ "margin_right_mm", rulePackConfig.MarginRightMm },
						{ "margin_gutter_mm", rulePackConfig.MarginGutterMm },
						{ "gutter_position", rulePackConfig.GutterPosition },
						{ "mirror_margins", rulePackConfig.MirrorMargins },
						{ "right_header_title", rulePackConfig.RightHeaderTitle },
						{ "size_quoc_hieu", rulePackConfig.SizeQuocHieu },
						{ "bold_quoc_hieu", rulePackConfig.BoldQuocHieu },
						{ "italic_quoc_hieu", rulePackConfig.ItalicQuocHieu },
						{ "has_tieu_ngu", rulePackConfig.HasTieuNgu },
						{ "tieu_ngu_text", rulePackConfig.TieuNguText },
						{ "size_tieu_ngu", rulePackConfig.SizeTieuNgu },
						{ "bold_tieu_ngu", rulePackConfig.BoldTieuNgu },
						{ "italic_tieu_ngu", rulePackConfig.ItalicTieuNgu },
						{ "right_header_line_style", rulePackConfig.RightHeaderLineStyle },
						{ "size_co_quan_cap_tren", rulePackConfig.SizeCoQuanCapTren },
						{ "bold_co_quan_cap_tren", rulePackConfig.BoldCoQuanCapTren },
						{ "italic_co_quan_cap_tren", rulePackConfig.ItalicCoQuanCapTren },
						{ "uppercase_co_quan_cap_tren", rulePackConfig.UppercaseCoQuanCapTren },
						{ "size_co_quan", rulePackConfig.SizeCoQuan },
						{ "bold_co_quan", rulePackConfig.BoldCoQuan },
						{ "italic_co_quan", rulePackConfig.ItalicCoQuan },
						{ "uppercase_co_quan", rulePackConfig.UppercaseCoQuan },
						{ "agency_separator_style", rulePackConfig.AgencySeparatorStyle },
						{ "size_so_ky_hieu", rulePackConfig.SizeSoKyHieu },
						{ "bold_so_ky_hieu", rulePackConfig.BoldSoKyHieu },
						{ "italic_so_ky_hieu", rulePackConfig.ItalicSoKyHieu },
						{ "size_dia_danh", rulePackConfig.SizeDiaDanh },
						{ "bold_dia_danh", rulePackConfig.BoldDiaDanh },
						{ "italic_dia_danh", rulePackConfig.ItalicDiaDanh },
						{ "size_ten_loai", rulePackConfig.SizeTenLoai },
						{ "bold_ten_loai", rulePackConfig.BoldTenLoai },
						{ "italic_ten_loai", rulePackConfig.ItalicTenLoai },
						{ "size_trich_yeu", rulePackConfig.SizeTrichYeu },
						{ "bold_trich_yeu", rulePackConfig.BoldTrichYeu },
						{ "italic_trich_yeu", rulePackConfig.ItalicTrichYeu },
						{ "size_trich_yeu_cong_van", rulePackConfig.SizeTrichYeuCongVan },
						{ "bold_trich_yeu_cong_van", rulePackConfig.BoldTrichYeuCongVan },
						{ "italic_trich_yeu_cong_van", rulePackConfig.ItalicTrichYeuCongVan },
						{ "subject_separator_style", rulePackConfig.SubjectSeparatorStyle },
						{ "underline_subject", rulePackConfig.UnderlineSubject },
						{ "font_name", rulePackConfig.FontName },
						{ "font_size", rulePackConfig.FontSize },
						{ "size_footnote", rulePackConfig.SizeFootnote },
						{ "bold_than_bai", rulePackConfig.BoldThanBai },
						{ "italic_than_bai", rulePackConfig.ItalicThanBai },
						{ "line_spacing", rulePackConfig.LineSpacing },
						{ "spacing_before_pt", rulePackConfig.SpacingBeforePt },
						{ "spacing_after_pt", rulePackConfig.SpacingAfterPt },
						{ "first_line_indent_cm", rulePackConfig.FirstLineIndentCm },
						{ "recipient_header_text", rulePackConfig.RecipientHeaderText },
						{ "size_tieu_de_noi_nhan", rulePackConfig.SizeTieuDeNoiNhan },
						{ "bold_tieu_de_noi_nhan", rulePackConfig.BoldTieuDeNoiNhan },
						{ "italic_tieu_de_noi_nhan", rulePackConfig.ItalicTieuDeNoiNhan },
						{ "underline_tieu_de_noi_nhan", rulePackConfig.UnderlineTieuDeNoiNhan },
						{ "size_noi_nhan", rulePackConfig.SizeNoiNhan },
						{ "bold_noi_nhan", rulePackConfig.BoldNoiNhan },
						{ "italic_noi_nhan", rulePackConfig.ItalicNoiNhan },
						{ "recipient_bullet_char", rulePackConfig.RecipientBulletChar },
						{ "recipient_item_punctuation", rulePackConfig.RecipientItemPunctuation },
						{ "size_quyen_han_ky", rulePackConfig.SizeQuyenHanKy },
						{ "bold_quyen_han_ky", rulePackConfig.BoldQuyenHanKy },
						{ "italic_quyen_han_ky", rulePackConfig.ItalicQuyenHanKy },
						{ "bold_chuc_vu_ky", rulePackConfig.BoldChucVuKy },
						{ "italic_chuc_vu_ky", rulePackConfig.ItalicChucVuKy },
						{ "size_chu_ky", rulePackConfig.SizeChuKy },
						{ "bold_chu_ky", rulePackConfig.BoldChuKy },
						{ "italic_chu_ky", rulePackConfig.ItalicChuKy },
						{ "signature_blank_lines", rulePackConfig.SignatureBlankLines },
						{ "page_number_position", rulePackConfig.PageNumberPosition },
						{ "page_number_align", rulePackConfig.PageNumberAlign },
						{ "hide_first_page_number", rulePackConfig.HideFirstPageNumber },
						{ "table_center", rulePackConfig.TableCenter },
						{ "repeat_table_header", rulePackConfig.RepeatTableHeader }
					});
				}
				dictionary["rule_pack_configs"] = list4;
			}
			if (UsesShared)
			{
				dictionary["kieu_da_chuyen"] = true;          // các quy chuẩn ở trên đã nằm trong cấu hình chung: lần mở sau không chuyển lại
			}
			dictionary["first_run_guide_dismissed"] = personalization.FirstRunGuideDismissed;
			if (personalization.FirstUseDate.HasValue)
			{
				dictionary["first_use_date"] = personalization.FirstUseDate.Value.ToString("yyyy-MM-dd");
			}
			if (personalization.LastFeedbackPromptDate.HasValue)
			{
				dictionary["last_feedback_prompt_date"] = personalization.LastFeedbackPromptDate.Value.ToString("yyyy-MM-dd");
			}
			dictionary["chinhta_scan_mode"] = (string.IsNullOrWhiteSpace(personalization.ChinhtaScanMode) ? "hybrid" : personalization.ChinhtaScanMode);
			dictionary["health_reminder_enabled"] = personalization.HealthReminderEnabled;
			dictionary["health_reminder_interval_minutes"] = personalization.HealthReminderIntervalMinutes;
			dictionary["health_reminder_snooze_minutes"] = personalization.HealthReminderSnoozeMinutes;
			dictionary["health_reminder_max_per_shift"] = personalization.HealthReminderMaxPerShift;
			dictionary["active_rule_pack_id"] = personalization.ActiveRulePackId;
			dictionary["agribank_default"] = true;
			dictionary["selected_agency_id"] = personalization.SelectedAgencyId;
			dictionary["selected_signer_id"] = personalization.SelectedSignerId;
			dictionary["selected_recipient_id"] = personalization.SelectedRecipientId;
			dictionary["active_rule_pack"] = (int)personalization.ActiveRulePack;
			dictionary["agency_standard"] = personalization.AgencyStandard;
			dictionary["signer_standard"] = personalization.SignerStandard;
			dictionary["margin_standard"] = personalization.MarginStandard;
			dictionary["typography_standard"] = personalization.TypographyStandard;
			dictionary["use_custom_agency"] = personalization.UseCustomAgency;
			dictionary["use_custom_signer"] = personalization.UseCustomSigner;
			dictionary["use_custom_margins"] = personalization.UseCustomMargins;
			dictionary["use_custom_typography"] = personalization.UseCustomTypography;
			dictionary["use_custom_paragraph"] = personalization.UseCustomParagraph;
			dictionary["amount_four_as_tu"] = personalization.AmountFourAsTu;
			dictionary["amount_capitalize_first"] = personalization.AmountCapitalizeFirst;
			dictionary["amount_zero_tens_as_le"] = personalization.AmountZeroTensAsLe;
			dictionary["amount_thousand_as_ngan"] = personalization.AmountThousandAsNgan;
			dictionary["margins_admin"] = SerializeMarginProfile(personalization.MarginsAdmin);
			dictionary["margins_party"] = SerializeMarginProfile(personalization.MarginsParty);
			dictionary["margins_military"] = SerializeMarginProfile(personalization.MarginsMilitary);
			dictionary["margins_custom"] = SerializeMarginProfile(personalization.MarginsCustom);
			dictionary["margins_youth"] = SerializeMarginProfile(personalization.MarginsYouth);
			dictionary["typography_admin"] = SerializeTypographyProfile(personalization.TypographyAdmin);
			dictionary["typography_party"] = SerializeTypographyProfile(personalization.TypographyParty);
			dictionary["typography_military"] = SerializeTypographyProfile(personalization.TypographyMilitary);
			dictionary["typography_custom"] = SerializeTypographyProfile(personalization.TypographyCustom);
			dictionary["typography_youth"] = SerializeTypographyProfile(personalization.TypographyYouth);
			dictionary["margin_top_mm"] = personalization.MarginTopMm;
			dictionary["margin_bottom_mm"] = personalization.MarginBottomMm;
			dictionary["margin_left_mm"] = personalization.MarginLeftMm;
			dictionary["margin_right_mm"] = personalization.MarginRightMm;
			dictionary["first_line_indent_cm"] = personalization.FirstLineIndentCm;
			dictionary["spacing_after_pt"] = personalization.SpacingAfterPt;
			dictionary["line_spacing_rule"] = personalization.LineSpacingRule ?? "1.15 lines";
			dictionary["size_quoc_hieu"] = personalization.SizeQuocHieu;
			dictionary["size_tieu_ngu"] = personalization.SizeTieuNgu;
			dictionary["size_co_quan"] = personalization.SizeCoQuan;
			dictionary["size_so_ky_hieu"] = personalization.SizeSoKyHieu;
			dictionary["size_dia_danh"] = personalization.SizeDiaDanh;
			dictionary["size_ten_loai"] = personalization.SizeTenLoai;
			dictionary["size_trich_yeu"] = personalization.SizeTrichYeu;
			dictionary["size_than_bai"] = personalization.SizeThanBai;
			dictionary["size_noi_nhan"] = personalization.SizeNoiNhan;
			dictionary["size_chu_ky"] = personalization.SizeChuKy;
			return dictionary;
		}

		public void SavePersonalization(UserPersonalization personalization)
		{
			if (UsesShared)
			{
				KieuBridge.SaveChanges(personalization);
			}
			if (personalization == null)
			{
				return;
			}
			try
			{
				string directoryName = Path.GetDirectoryName(_configFilePath);
				if (!string.IsNullOrEmpty(directoryName) && !Directory.Exists(directoryName))
				{
					Directory.CreateDirectory(directoryName);
				}
				Dictionary<string, object> obj = BuildPersonalizationDictionary(personalization);
				string text = _serializer.Serialize(obj);
				string text2 = _configFilePath + "." + Guid.NewGuid().ToString("N") + ".tmp";
				try
				{
					using (FileStream fileStream = new FileStream(text2, FileMode.CreateNew, FileAccess.Write, FileShare.None))
					{
						byte[] bytes = Encoding.UTF8.GetBytes(text);
						fileStream.Write(bytes, 0, bytes.Length);
						fileStream.Flush(flushToDisk: true);
					}
					if (File.Exists(_configFilePath))
					{
						bool flag = false;
						try
						{
							flag = _serializer.DeserializeObject(File.ReadAllText(_configFilePath)) is Dictionary<string, object>;
						}
						catch
						{
						}
						File.Replace(text2, _configFilePath, flag ? (_configFilePath + ".bak") : null);
					}
					else
					{
						File.Move(text2, _configFilePath);
					}
				}
				finally
				{
					if (File.Exists(text2))
					{
						File.Delete(text2);
					}
				}
				string path = Path.Combine(directoryName ?? "", "user_presets.json");
				if (!Path.GetFullPath(path).Equals(Path.GetFullPath(_configFilePath), StringComparison.OrdinalIgnoreCase))
				{
					try
					{
						File.WriteAllText(path, text, Encoding.UTF8);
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
				throw;
			}
		}

		/// <summary>Phần «kieu» (quy chuẩn thể thức) của tệp cài đặt, cùng dạng với tệp xuất từ app OCR.</summary>
		private bool ImportKinds(string json, out UserPersonalization imported, out string summary)
		{
			imported = null;
			summary = "Tệp không có quy chuẩn thể thức nào.";
			var data = OcrTiengViet.Json.Parse(json.TrimStart('\uFEFF')) as Dictionary<string, object>;
			if (data == null || !data.TryGetValue("kieu", out object v) || !(v is List<object> kinds) || kinds.Count == 0)
			{
				return false;
			}
			var req = new Dictionary<string, object> { { "luu", kinds } };
			if (data.ContainsKey("du_phong"))
			{
				req["du_phong"] = data["du_phong"];
			}
			OcrTiengViet.KieuStore.Edit(req);
			KieuBridge.NoteOwnWrite();
			imported = LoadPersonalization();
			summary = $"Đã nhập {kinds.Count} quy chuẩn thể thức.";
			return true;
		}

		public void ResetToDefaults()
		{
			UserPersonalization personalization = UserPersonalization.CreateDefault();
			SavePersonalization(personalization);
		}

		public void ExportSettingsBundle(UserPersonalization personalization, string exportFilePath, string correctWordsFilePath = null, string incorrectWordsFilePath = null)
		{
			if (personalization == null)
			{
				throw new ArgumentNullException("personalization");
			}
			if (string.IsNullOrWhiteSpace(exportFilePath))
			{
				throw new ArgumentException("Đường dẫn tệp xuất không hợp lệ.", "exportFilePath");
			}
			personalization.EnsureDefaultRulePacks();
			Dictionary<string, object> dictionary = new Dictionary<string, object>
			{
				{ "hna_backup_format", "hna_full_settings_v1" },
				{
					"exported_at_utc",
					DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture)
				},
				{ "app_version", "1.1.7" },
				{
					"personalization",
					BuildPersonalizationDictionary(personalization)
				},
				{ "kieu", personalization.RulePackConfigs.Select((RulePackConfig c) => (object)KieuBridge.ToKind(c)).ToList() },
				{ "du_phong", OcrTiengViet.KieuStore.FallbackId }
			};
			List<string> list = ReadWordListSafe(correctWordsFilePath);
			if (list != null)
			{
				dictionary["chinhta_tudung"] = list;
			}
			List<string> list2 = ReadWordListSafe(incorrectWordsFilePath);
			if (list2 != null)
			{
				dictionary["chinhta_tusai"] = list2;
			}
			string contents = FormatJsonPretty(_serializer.Serialize(dictionary));
			string directoryName = Path.GetDirectoryName(exportFilePath);
			if (!string.IsNullOrEmpty(directoryName) && !Directory.Exists(directoryName))
			{
				Directory.CreateDirectory(directoryName);
			}
			File.WriteAllText(exportFilePath, contents, new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
		}

		public bool ImportSettingsBundle(string importFilePath, out UserPersonalization imported, out string summary, string correctWordsFilePath = null, string incorrectWordsFilePath = null)
		{
			imported = null;
			summary = string.Empty;
			if (string.IsNullOrWhiteSpace(importFilePath) || !File.Exists(importFilePath))
			{
				summary = "Không tìm thấy tệp cấu hình để nhập.";
				return false;
			}
			string text = File.ReadAllText(importFilePath, Encoding.UTF8);
			if (string.IsNullOrWhiteSpace(text))
			{
				summary = "Tệp cấu hình rỗng.";
				return false;
			}
			Dictionary<string, object> dictionary;
			try
			{
				dictionary = _serializer.Deserialize<Dictionary<string, object>>(text);
			}
			catch (Exception ex)
			{
				summary = "Tệp JSON không đúng định dạng: " + ex.Message;
				return false;
			}
			if (dictionary == null || dictionary.Count == 0)
			{
				summary = "Tệp JSON không hợp lệ hoặc không chứa dữ liệu cài đặt HNA Văn bản.";
				return false;
			}
			Dictionary<string, object> dictionary2 = null;
			bool flag = dictionary.ContainsKey("personalization") && dictionary["personalization"] is Dictionary<string, object>;
			if (flag)
			{
				dictionary2 = (Dictionary<string, object>)dictionary["personalization"];
			}
			else
			{
				if (dictionary.ContainsKey("kieu") && !dictionary.ContainsKey("rule_pack_configs"))          // tệp xuất từ app OCR: chỉ có quy chuẩn thể thức
				{
					return ImportKinds(text, out imported, out summary);
				}
				if (!dictionary.ContainsKey("rule_pack_configs") && !dictionary.ContainsKey("agencies_custom") && !dictionary.ContainsKey("agencies_admin") && !dictionary.ContainsKey("signers_custom") && !dictionary.ContainsKey("doc_titles"))
				{
					summary = "Tệp không đúng định dạng preset cài đặt của HNA Văn bản.";
					return false;
				}
				dictionary2 = dictionary;
			}
			UserPersonalization userPersonalization = ParsePersonalizationDictionary(dictionary2);
			if (userPersonalization == null)
			{
				summary = "Không thể phân tích dữ liệu preset từ tệp đã chọn.";
				return false;
			}
			userPersonalization.EnsureDefaultRulePacks();
			if (userPersonalization.RulePackConfigs != null)
			{
				foreach (RulePackConfig rulePackConfig in userPersonalization.RulePackConfigs)
				{
					RulePackComplianceValidator.SanitizeSafeBounds(rulePackConfig);
				}
			}
			try
			{
				if (File.Exists(_configFilePath))
				{
					string directoryName = Path.GetDirectoryName(_configFilePath);
					string text2 = "hnavb_presets.before_import_" + DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture) + ".bak";
					string destFileName = (string.IsNullOrEmpty(directoryName) ? text2 : Path.Combine(directoryName, text2));
					File.Copy(_configFilePath, destFileName, overwrite: true);
				}
			}
			catch
			{
			}
			if (UsesShared)
			{
				if (!ImportKinds(text, out _, out _))                                                          // bản sao lưu của bản đầu tiên chưa có phần «kieu»
				{
					KieuBridge.SaveOld(userPersonalization.RulePackConfigs);
				}
			}
			SavePersonalization(userPersonalization);
			int num = 0;
			int num2 = 0;
			if (flag)
			{
				if (!string.IsNullOrWhiteSpace(correctWordsFilePath) && dictionary.ContainsKey("chinhta_tudung") && dictionary["chinhta_tudung"] is ArrayList incomingWords)
				{
					num = WriteWordListMergedSafe(correctWordsFilePath, incomingWords);
				}
				if (!string.IsNullOrWhiteSpace(incorrectWordsFilePath) && dictionary.ContainsKey("chinhta_tusai") && dictionary["chinhta_tusai"] is ArrayList incomingWords2)
				{
					num2 = WriteWordListMergedSafe(incorrectWordsFilePath, incomingWords2);
				}
			}
			imported = userPersonalization;
			int num3 = userPersonalization.RulePackConfigs?.Count ?? 0;
			int num4 = ((userPersonalization.AgenciesCustom != null && userPersonalization.AgenciesCustom.Count > 0) ? userPersonalization.AgenciesCustom.Count : (userPersonalization.AgenciesAdmin?.Count ?? 0));
			int num5 = userPersonalization.DocTitles?.Count ?? 0;
			int num6 = ((userPersonalization.SignersCustom != null && userPersonalization.SignersCustom.Count > 0) ? userPersonalization.SignersCustom.Count : (userPersonalization.SignersAdmin?.Count ?? 0));
			int num7 = userPersonalization.SpecialMarks?.Count ?? 0;
			string text3 = ((num > 0 || num2 > 0) ? $", {num} từ đúng & {num2} từ sai" : "");
			summary = $"Đã nhập thành công: {num3} quy chuẩn, {num4} cơ quan, {num5} tên loại, {num6} chữ ký, {num7} dấu đặc biệt{text3}.";
			return true;
		}

		private static List<string> ReadWordListSafe(string filePath)
		{
			if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
			{
				return null;
			}
			try
			{
				List<string> list = new List<string>();
				string[] array = File.ReadAllLines(filePath, Encoding.UTF8);
				for (int i = 0; i < array.Length; i++)
				{
					string text = (array[i] ?? string.Empty).Trim();
					if (!string.IsNullOrEmpty(text))
					{
						list.Add(text);
					}
				}
				return list;
			}
			catch
			{
				return null;
			}
		}

		private static int WriteWordListMergedSafe(string filePath, ArrayList incomingWords)
		{
			try
			{
				HashSet<string> hashSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
				if (File.Exists(filePath))
				{
					string[] array = File.ReadAllLines(filePath, Encoding.UTF8);
					for (int i = 0; i < array.Length; i++)
					{
						string text = (array[i] ?? string.Empty).Trim();
						if (!string.IsNullOrEmpty(text))
						{
							hashSet.Add(text);
						}
					}
				}
				int num = 0;
				foreach (object incomingWord in incomingWords)
				{
					string text2 = (incomingWord?.ToString() ?? string.Empty).Trim();
					if (!string.IsNullOrEmpty(text2))
					{
						hashSet.Add(text2);
						num++;
					}
				}
				string directoryName = Path.GetDirectoryName(filePath);
				if (!string.IsNullOrEmpty(directoryName) && !Directory.Exists(directoryName))
				{
					Directory.CreateDirectory(directoryName);
				}
				List<string> list = new List<string>(hashSet);
				list.Sort(StringComparer.OrdinalIgnoreCase);
				File.WriteAllLines(filePath, list, Encoding.UTF8);
				return num;
			}
			catch
			{
				return 0;
			}
		}

		private static string FormatJsonPretty(string json)
		{
			if (string.IsNullOrEmpty(json))
			{
				return json;
			}
			StringBuilder stringBuilder = new StringBuilder(json.Length * 2);
			int num = 0;
			bool flag = false;
			bool flag2 = false;
			foreach (char c in json)
			{
				if (flag)
				{
					stringBuilder.Append(c);
					if (flag2)
					{
						flag2 = false;
						continue;
					}
					switch (c)
					{
					case '\\':
						flag2 = true;
						break;
					case '"':
						flag = false;
						break;
					}
					continue;
				}
				switch (c)
				{
				case '"':
					flag = true;
					stringBuilder.Append(c);
					break;
				case '[':
				case '{':
					stringBuilder.Append(c);
					stringBuilder.AppendLine();
					num++;
					stringBuilder.Append(' ', num * 2);
					break;
				case ']':
				case '}':
					stringBuilder.AppendLine();
					num = Math.Max(0, num - 1);
					stringBuilder.Append(' ', num * 2);
					stringBuilder.Append(c);
					break;
				case ',':
					stringBuilder.Append(c);
					stringBuilder.AppendLine();
					stringBuilder.Append(' ', num * 2);
					break;
				case ':':
					stringBuilder.Append(": ");
					break;
				default:
					if (!char.IsWhiteSpace(c))
					{
						stringBuilder.Append(c);
					}
					break;
				}
			}
			return stringBuilder.ToString();
		}

		private UserPersonalization ParsePersonalizationJson(string json)
		{
			if (string.IsNullOrEmpty(json))
			{
				return null;
			}
			Dictionary<string, object> dictionary = _serializer.Deserialize<Dictionary<string, object>>(json);
			if (dictionary == null)
			{
				return UserPersonalization.CreateDefault();
			}
			if (dictionary.ContainsKey("personalization") && dictionary["personalization"] is Dictionary<string, object> dictionary2)
			{
				return ParsePersonalizationDictionary(dictionary2);
			}
			return ParsePersonalizationDictionary(dictionary);
		}

		private UserPersonalization ParsePersonalizationDictionary(Dictionary<string, object> dictionary)
		{
			UserPersonalization userPersonalization = UserPersonalization.CreateDefault();
			if (dictionary == null)
			{
				return userPersonalization;
			}
			if (dictionary.ContainsKey("agencies_admin") && dictionary["agencies_admin"] is ArrayList arrayList && arrayList.Count > 0)
			{
				userPersonalization.AgenciesAdmin = DeserializeAgencies(arrayList, RulePackType.ND30_2020);
			}
			if (dictionary.ContainsKey("agencies_party") && dictionary["agencies_party"] is ArrayList arrayList2 && arrayList2.Count > 0)
			{
				userPersonalization.AgenciesParty = DeserializeAgencies(arrayList2, RulePackType.HD05_VPTW, checkLegacyPartyKeys: true);
			}
			if (dictionary.ContainsKey("agencies_military") && dictionary["agencies_military"] is ArrayList arrayList3 && arrayList3.Count > 0)
			{
				userPersonalization.AgenciesMilitary = DeserializeAgencies(arrayList3, RulePackType.TT68_2023_BQP);
			}
			if (dictionary.ContainsKey("agencies_custom") && dictionary["agencies_custom"] is ArrayList arrayList4 && arrayList4.Count > 0)
			{
				userPersonalization.AgenciesCustom = DeserializeAgencies(arrayList4, RulePackType.ND30_2020);
			}
			if (dictionary.ContainsKey("agencies_youth") && dictionary["agencies_youth"] is ArrayList arrayList5 && arrayList5.Count > 0)
			{
				userPersonalization.AgenciesYouth = DeserializeAgencies(arrayList5, RulePackType.HD29_TWDTN);
			}
			if (dictionary.ContainsKey("signers_admin"))
			{
				List<SignerProfile> list = DeserializeSigners(dictionary["signers_admin"] as ArrayList);
				if (list != null && list.Count > 0)
				{
					userPersonalization.SignersAdmin = list;
				}
			}
			if (dictionary.ContainsKey("signers_party"))
			{
				List<SignerProfile> list2 = DeserializeSigners(dictionary["signers_party"] as ArrayList);
				if (list2 != null && list2.Count > 0)
				{
					userPersonalization.SignersParty = list2;
				}
			}
			if (dictionary.ContainsKey("signers_military"))
			{
				List<SignerProfile> list3 = DeserializeSigners(dictionary["signers_military"] as ArrayList);
				if (list3 != null && list3.Count > 0)
				{
					userPersonalization.SignersMilitary = list3;
				}
			}
			if (dictionary.ContainsKey("signers_youth"))
			{
				List<SignerProfile> list4 = DeserializeSigners(dictionary["signers_youth"] as ArrayList);
				if (list4 != null && list4.Count > 0)
				{
					foreach (SignerProfile item in list4)
					{
						item.RulePack = RulePackType.HD29_TWDTN;
					}
					userPersonalization.SignersYouth = list4;
				}
			}
			if (dictionary.ContainsKey("signers_custom"))
			{
				List<SignerProfile> list5 = DeserializeSigners(dictionary["signers_custom"] as ArrayList);
				if (list5 != null && list5.Count > 0)
				{
					userPersonalization.SignersCustom = list5;
				}
			}
			if (dictionary.ContainsKey("signers_list"))
			{
				List<SignerProfile> list6 = DeserializeSigners(dictionary["signers_list"] as ArrayList);
				if (list6 != null && list6.Count > 0)
				{
					userPersonalization.Signers = list6;
					if (!dictionary.ContainsKey("signers_custom"))
					{
						userPersonalization.SignersCustom.Clear();
						foreach (SignerProfile item2 in list6)
						{
							userPersonalization.SignersCustom.Add(item2.Clone());
						}
					}
				}
			}
			if (dictionary.ContainsKey("recipients_list") && dictionary["recipients_list"] is ArrayList arrayList6)
			{
				userPersonalization.Recipients.Clear();
				foreach (Dictionary<string, object> item3 in arrayList6)
				{
					int rulePack = ((!item3.ContainsKey("rule_pack")) ? 1 : Convert.ToInt32(item3["rule_pack"]));
					userPersonalization.Recipients.Add(new RecipientProfile(GetString(item3, "id"), GetString(item3, "title"), GetString(item3, "content"), (RulePackType)rulePack));
				}
			}
			if (dictionary.ContainsKey("doc_titles") && dictionary["doc_titles"] is ArrayList arrayList7)
			{
				userPersonalization.DocTitles.Clear();
				foreach (Dictionary<string, object> item4 in arrayList7)
				{
					int rulePack2 = ((!item4.ContainsKey("rule_pack")) ? 1 : Convert.ToInt32(item4["rule_pack"]));
					userPersonalization.DocTitles.Add(new DocTitleProfile(GetString(item4, "id"), GetString(item4, "alias"), GetString(item4, "doc_type"), GetString(item4, "subject"), (RulePackType)rulePack2)
						{ RulePackId = item4.ContainsKey("rule_pack_id") ? GetString(item4, "rule_pack_id") : string.Empty });
				}
			}
			if (dictionary.ContainsKey("special_marks") && dictionary["special_marks"] is ArrayList arrayList8)
			{
				userPersonalization.SpecialMarks.Clear();
				foreach (Dictionary<string, object> item5 in arrayList8)
				{
					bool isRed = !item5.ContainsKey("is_red") || Convert.ToBoolean(item5["is_red"]);
					int rulePack3 = ((!item5.ContainsKey("rule_pack")) ? 1 : Convert.ToInt32(item5["rule_pack"]));
					userPersonalization.SpecialMarks.Add(new SpecialMarkProfile(GetString(item5, "id"), GetString(item5, "alias"), GetString(item5, "mark_text"), isRed, (RulePackType)rulePack3)
						{ RulePackId = item5.ContainsKey("rule_pack_id") ? GetString(item5, "rule_pack_id") : string.Empty });
				}
			}
			userPersonalization.KindsMigrated = dictionary.ContainsKey("kieu_da_chuyen");
			if (dictionary.ContainsKey("rule_pack_configs") && dictionary["rule_pack_configs"] is ArrayList arrayList9)
			{
				userPersonalization.RulePackConfigs.Clear();
				foreach (Dictionary<string, object> item6 in arrayList9)
				{
					RulePackType rulePackType = (RulePackType)Convert.ToInt32(item6.ContainsKey("base_type") ? item6["base_type"] : ((object)1));
					RulePackConfig rulePackConfig = new RulePackConfig
					{
						Id = GetString(item6, "id"),
						Name = GetString(item6, "name"),
						Description = GetString(item6, "description"),
						IsBuiltIn = GetBool(item6, "is_builtin", defaultValue: false),
						BaseType = rulePackType
					};
					rulePackConfig.ApplyDefaultsForBaseType(rulePackType);
					if (!string.IsNullOrEmpty(GetString(item6, "paper_size")))
					{
						rulePackConfig.PaperSize = GetString(item6, "paper_size");
					}
					rulePackConfig.IsPortrait = GetBool(item6, "is_portrait", rulePackConfig.IsPortrait);
					rulePackConfig.MarginTopMm = GetFloat(item6, "margin_top_mm", rulePackConfig.MarginTopMm);
					rulePackConfig.MarginBottomMm = GetFloat(item6, "margin_bottom_mm", rulePackConfig.MarginBottomMm);
					rulePackConfig.MarginLeftMm = GetFloat(item6, "margin_left_mm", rulePackConfig.MarginLeftMm);
					rulePackConfig.MarginRightMm = GetFloat(item6, "margin_right_mm", rulePackConfig.MarginRightMm);
					rulePackConfig.MarginGutterMm = GetFloat(item6, "margin_gutter_mm", rulePackConfig.MarginGutterMm);
					if (item6.ContainsKey("gutter_position"))
					{
						rulePackConfig.GutterPosition = Convert.ToInt32(item6["gutter_position"]);
					}
					rulePackConfig.MirrorMargins = GetBool(item6, "mirror_margins", rulePackConfig.MirrorMargins);
					if (item6.ContainsKey("right_header_title"))
					{
						rulePackConfig.RightHeaderTitle = GetString(item6, "right_header_title");
					}
					rulePackConfig.SizeQuocHieu = GetFloat(item6, "size_quoc_hieu", rulePackConfig.SizeQuocHieu);
					rulePackConfig.BoldQuocHieu = GetBool(item6, "bold_quoc_hieu", rulePackConfig.BoldQuocHieu);
					rulePackConfig.ItalicQuocHieu = GetBool(item6, "italic_quoc_hieu", rulePackConfig.ItalicQuocHieu);
					rulePackConfig.HasTieuNgu = GetBool(item6, "has_tieu_ngu", rulePackConfig.HasTieuNgu);
					if (item6.ContainsKey("tieu_ngu_text"))
					{
						rulePackConfig.TieuNguText = GetString(item6, "tieu_ngu_text");
					}
					rulePackConfig.SizeTieuNgu = GetFloat(item6, "size_tieu_ngu", rulePackConfig.SizeTieuNgu);
					rulePackConfig.BoldTieuNgu = GetBool(item6, "bold_tieu_ngu", rulePackConfig.BoldTieuNgu);
					rulePackConfig.ItalicTieuNgu = GetBool(item6, "italic_tieu_ngu", rulePackConfig.ItalicTieuNgu);
					if (!string.IsNullOrEmpty(GetString(item6, "right_header_line_style")))
					{
						rulePackConfig.RightHeaderLineStyle = GetString(item6, "right_header_line_style");
					}
					rulePackConfig.SizeCoQuanCapTren = GetFloat(item6, "size_co_quan_cap_tren", rulePackConfig.SizeCoQuanCapTren);
					rulePackConfig.BoldCoQuanCapTren = GetBool(item6, "bold_co_quan_cap_tren", rulePackConfig.BoldCoQuanCapTren);
					rulePackConfig.ItalicCoQuanCapTren = GetBool(item6, "italic_co_quan_cap_tren", rulePackConfig.ItalicCoQuanCapTren);
					rulePackConfig.UppercaseCoQuanCapTren = GetBool(item6, "uppercase_co_quan_cap_tren", rulePackConfig.UppercaseCoQuanCapTren);
					rulePackConfig.SizeCoQuan = GetFloat(item6, "size_co_quan", rulePackConfig.SizeCoQuan);
					rulePackConfig.BoldCoQuan = GetBool(item6, "bold_co_quan", rulePackConfig.BoldCoQuan);
					rulePackConfig.ItalicCoQuan = GetBool(item6, "italic_co_quan", rulePackConfig.ItalicCoQuan);
					rulePackConfig.UppercaseCoQuan = GetBool(item6, "uppercase_co_quan", rulePackConfig.UppercaseCoQuan);
					if (!string.IsNullOrEmpty(GetString(item6, "agency_separator_style")))
					{
						rulePackConfig.AgencySeparatorStyle = GetString(item6, "agency_separator_style");
					}
					rulePackConfig.SizeSoKyHieu = GetFloat(item6, "size_so_ky_hieu", rulePackConfig.SizeSoKyHieu);
					rulePackConfig.BoldSoKyHieu = GetBool(item6, "bold_so_ky_hieu", rulePackConfig.BoldSoKyHieu);
					rulePackConfig.ItalicSoKyHieu = GetBool(item6, "italic_so_ky_hieu", rulePackConfig.ItalicSoKyHieu);
					rulePackConfig.SizeDiaDanh = GetFloat(item6, "size_dia_danh", rulePackConfig.SizeDiaDanh);
					rulePackConfig.BoldDiaDanh = GetBool(item6, "bold_dia_danh", rulePackConfig.BoldDiaDanh);
					rulePackConfig.ItalicDiaDanh = GetBool(item6, "italic_dia_danh", rulePackConfig.ItalicDiaDanh);
					rulePackConfig.SizeTenLoai = GetFloat(item6, "size_ten_loai", rulePackConfig.SizeTenLoai);
					rulePackConfig.BoldTenLoai = GetBool(item6, "bold_ten_loai", rulePackConfig.BoldTenLoai);
					rulePackConfig.ItalicTenLoai = GetBool(item6, "italic_ten_loai", rulePackConfig.ItalicTenLoai);
					rulePackConfig.SizeTrichYeu = GetFloat(item6, "size_trich_yeu", rulePackConfig.SizeTrichYeu);
					rulePackConfig.BoldTrichYeu = GetBool(item6, "bold_trich_yeu", rulePackConfig.BoldTrichYeu);
					rulePackConfig.ItalicTrichYeu = GetBool(item6, "italic_trich_yeu", rulePackConfig.ItalicTrichYeu);
					rulePackConfig.SizeTrichYeuCongVan = GetFloat(item6, "size_trich_yeu_cong_van", rulePackConfig.SizeTrichYeuCongVan);
					rulePackConfig.BoldTrichYeuCongVan = GetBool(item6, "bold_trich_yeu_cong_van", rulePackConfig.BoldTrichYeuCongVan);
					rulePackConfig.ItalicTrichYeuCongVan = GetBool(item6, "italic_trich_yeu_cong_van", rulePackConfig.ItalicTrichYeuCongVan);
					if (item6.ContainsKey("underline_subject"))
					{
						rulePackConfig.UnderlineSubject = GetBool(item6, "underline_subject", rulePackConfig.UnderlineSubject);
					}
					if (!string.IsNullOrEmpty(GetString(item6, "subject_separator_style")))
					{
						rulePackConfig.SubjectSeparatorStyle = GetString(item6, "subject_separator_style");
					}
					if (!string.IsNullOrEmpty(GetString(item6, "font_name")))
					{
						rulePackConfig.FontName = GetString(item6, "font_name");
					}
					rulePackConfig.FontSize = GetFloat(item6, "font_size", rulePackConfig.FontSize);
					rulePackConfig.SizeFootnote = GetFloat(item6, "size_footnote", rulePackConfig.SizeFootnote);
					rulePackConfig.BoldThanBai = GetBool(item6, "bold_than_bai", rulePackConfig.BoldThanBai);
					rulePackConfig.ItalicThanBai = GetBool(item6, "italic_than_bai", rulePackConfig.ItalicThanBai);
					if (!string.IsNullOrEmpty(GetString(item6, "line_spacing")))
					{
						rulePackConfig.LineSpacing = GetString(item6, "line_spacing");
					}
					rulePackConfig.SpacingBeforePt = GetFloat(item6, "spacing_before_pt", rulePackConfig.SpacingBeforePt);
					rulePackConfig.SpacingAfterPt = GetFloat(item6, "spacing_after_pt", rulePackConfig.SpacingAfterPt);
					rulePackConfig.FirstLineIndentCm = GetFloat(item6, "first_line_indent_cm", rulePackConfig.FirstLineIndentCm);
					if (!string.IsNullOrEmpty(GetString(item6, "recipient_header_text")))
					{
						rulePackConfig.RecipientHeaderText = GetString(item6, "recipient_header_text");
					}
					rulePackConfig.SizeTieuDeNoiNhan = GetFloat(item6, "size_tieu_de_noi_nhan", rulePackConfig.SizeTieuDeNoiNhan);
					rulePackConfig.BoldTieuDeNoiNhan = GetBool(item6, "bold_tieu_de_noi_nhan", rulePackConfig.BoldTieuDeNoiNhan);
					rulePackConfig.ItalicTieuDeNoiNhan = GetBool(item6, "italic_tieu_de_noi_nhan", rulePackConfig.ItalicTieuDeNoiNhan);
					rulePackConfig.UnderlineTieuDeNoiNhan = GetBool(item6, "underline_tieu_de_noi_nhan", rulePackConfig.UnderlineTieuDeNoiNhan);
					rulePackConfig.SizeNoiNhan = GetFloat(item6, "size_noi_nhan", rulePackConfig.SizeNoiNhan);
					rulePackConfig.BoldNoiNhan = GetBool(item6, "bold_noi_nhan", rulePackConfig.BoldNoiNhan);
					rulePackConfig.ItalicNoiNhan = GetBool(item6, "italic_noi_nhan", rulePackConfig.ItalicNoiNhan);
					if (!string.IsNullOrEmpty(GetString(item6, "recipient_bullet_char")))
					{
						rulePackConfig.RecipientBulletChar = GetString(item6, "recipient_bullet_char");
					}
					if (!string.IsNullOrEmpty(GetString(item6, "recipient_item_punctuation")))
					{
						rulePackConfig.RecipientItemPunctuation = GetString(item6, "recipient_item_punctuation");
					}
					rulePackConfig.SizeQuyenHanKy = GetFloat(item6, "size_quyen_han_ky", rulePackConfig.SizeQuyenHanKy);
					rulePackConfig.BoldQuyenHanKy = GetBool(item6, "bold_quyen_han_ky", rulePackConfig.BoldQuyenHanKy);
					rulePackConfig.ItalicQuyenHanKy = GetBool(item6, "italic_quyen_han_ky", rulePackConfig.ItalicQuyenHanKy);
					rulePackConfig.BoldChucVuKy = GetBool(item6, "bold_chuc_vu_ky", rulePackConfig.BoldChucVuKy);
					rulePackConfig.ItalicChucVuKy = GetBool(item6, "italic_chuc_vu_ky", rulePackConfig.ItalicChucVuKy);
					rulePackConfig.SizeChuKy = GetFloat(item6, "size_chu_ky", rulePackConfig.SizeChuKy);
					rulePackConfig.BoldChuKy = GetBool(item6, "bold_chu_ky", rulePackConfig.BoldChuKy);
					rulePackConfig.ItalicChuKy = GetBool(item6, "italic_chu_ky", rulePackConfig.ItalicChuKy);
					if (item6.ContainsKey("signature_blank_lines"))
					{
						rulePackConfig.SignatureBlankLines = Convert.ToInt32(item6["signature_blank_lines"]);
					}
					if (!string.IsNullOrEmpty(GetString(item6, "page_number_position")))
					{
						rulePackConfig.PageNumberPosition = GetString(item6, "page_number_position");
					}
					if (!string.IsNullOrEmpty(GetString(item6, "page_number_align")))
					{
						rulePackConfig.PageNumberAlign = GetString(item6, "page_number_align");
					}
					rulePackConfig.HideFirstPageNumber = GetBool(item6, "hide_first_page_number", rulePackConfig.HideFirstPageNumber);
					rulePackConfig.TableCenter = GetBool(item6, "table_center", rulePackConfig.TableCenter);
					rulePackConfig.RepeatTableHeader = GetBool(item6, "repeat_table_header", rulePackConfig.RepeatTableHeader);
					userPersonalization.RulePackConfigs.Add(rulePackConfig);
				}
			}
			userPersonalization.EnsureDefaultRulePacks();
			if (dictionary.ContainsKey("first_run_guide_dismissed"))
			{
				userPersonalization.FirstRunGuideDismissed = GetBool(dictionary, "first_run_guide_dismissed", defaultValue: false);
			}
			if (dictionary.ContainsKey("first_use_date") && DateTime.TryParse(GetString(dictionary, "first_use_date"), out var result))
			{
				userPersonalization.FirstUseDate = result;
			}
			if (dictionary.ContainsKey("last_feedback_prompt_date") && DateTime.TryParse(GetString(dictionary, "last_feedback_prompt_date"), out var result2))
			{
				userPersonalization.LastFeedbackPromptDate = result2;
			}
			if (dictionary.ContainsKey("chinhta_scan_mode"))
			{
				string text = GetString(dictionary, "chinhta_scan_mode");
				if (!string.IsNullOrWhiteSpace(text))
				{
					userPersonalization.ChinhtaScanMode = text.Trim();
				}
			}
			if (dictionary.ContainsKey("health_reminder_enabled"))
			{
				userPersonalization.HealthReminderEnabled = GetBool(dictionary, "health_reminder_enabled", defaultValue: true);
			}
			if (dictionary.ContainsKey("health_reminder_interval_minutes"))
			{
				try
				{
					userPersonalization.HealthReminderIntervalMinutes = Math.Max(5, Convert.ToInt32(dictionary["health_reminder_interval_minutes"]));
				}
				catch
				{
				}
			}
			if (dictionary.ContainsKey("health_reminder_snooze_minutes"))
			{
				try
				{
					userPersonalization.HealthReminderSnoozeMinutes = Math.Max(5, Convert.ToInt32(dictionary["health_reminder_snooze_minutes"]));
				}
				catch
				{
				}
			}
			if (dictionary.ContainsKey("health_reminder_max_per_shift"))
			{
				try
				{
					userPersonalization.HealthReminderMaxPerShift = Math.Max(1, Convert.ToInt32(dictionary["health_reminder_max_per_shift"]));
				}
				catch
				{
				}
			}
			if (dictionary.ContainsKey("active_rule_pack_id"))
			{
				userPersonalization.ActiveRulePackId = GetString(dictionary, "active_rule_pack_id");
				if (!dictionary.ContainsKey("agribank_default") && string.Equals(userPersonalization.ActiveRulePackId, "ND30_2020", StringComparison.OrdinalIgnoreCase))
				{
					userPersonalization.ActiveRulePackId = "AGRIBANK";          // cấu hình có trước quy chuẩn Agribank: ND30 chỉ là giá trị đặt sẵn
				}
			}
			if (dictionary.ContainsKey("selected_agency_id"))
			{
				userPersonalization.SelectedAgencyId = GetString(dictionary, "selected_agency_id");
			}
			if (dictionary.ContainsKey("selected_signer_id"))
			{
				userPersonalization.SelectedSignerId = GetString(dictionary, "selected_signer_id");
			}
			if (dictionary.ContainsKey("selected_recipient_id"))
			{
				userPersonalization.SelectedRecipientId = GetString(dictionary, "selected_recipient_id");
			}
			if (dictionary.ContainsKey("active_rule_pack"))
			{
				userPersonalization.ActiveRulePack = (RulePackType)Convert.ToInt32(dictionary["active_rule_pack"]);
			}
			if (dictionary.ContainsKey("agency_standard"))
			{
				userPersonalization.AgencyStandard = Convert.ToInt32(dictionary["agency_standard"]);
			}
			if (dictionary.ContainsKey("signer_standard"))
			{
				userPersonalization.SignerStandard = Convert.ToInt32(dictionary["signer_standard"]);
			}
			if (dictionary.ContainsKey("margin_standard"))
			{
				userPersonalization.MarginStandard = Convert.ToInt32(dictionary["margin_standard"]);
			}
			if (dictionary.ContainsKey("typography_standard"))
			{
				userPersonalization.TypographyStandard = Convert.ToInt32(dictionary["typography_standard"]);
			}
			userPersonalization.UseCustomAgency = GetBool(dictionary, "use_custom_agency", defaultValue: false);
			userPersonalization.UseCustomSigner = GetBool(dictionary, "use_custom_signer", defaultValue: false);
			userPersonalization.UseCustomMargins = GetBool(dictionary, "use_custom_margins", defaultValue: false);
			userPersonalization.UseCustomTypography = GetBool(dictionary, "use_custom_typography", defaultValue: false);
			userPersonalization.UseCustomParagraph = GetBool(dictionary, "use_custom_paragraph", defaultValue: false);
			userPersonalization.AmountFourAsTu = GetBool(dictionary, "amount_four_as_tu", defaultValue: false);
			userPersonalization.AmountCapitalizeFirst = GetBool(dictionary, "amount_capitalize_first", defaultValue: true);
			userPersonalization.AmountZeroTensAsLe = GetBool(dictionary, "amount_zero_tens_as_le", defaultValue: false);
			userPersonalization.AmountThousandAsNgan = GetBool(dictionary, "amount_thousand_as_ngan", defaultValue: false);
			if (dictionary.ContainsKey("margins_admin"))
			{
				userPersonalization.MarginsAdmin = DeserializeMarginProfile(dictionary["margins_admin"], userPersonalization.MarginsAdmin);
			}
			if (dictionary.ContainsKey("margins_party"))
			{
				userPersonalization.MarginsParty = DeserializeMarginProfile(dictionary["margins_party"], userPersonalization.MarginsParty);
			}
			if (dictionary.ContainsKey("margins_military"))
			{
				userPersonalization.MarginsMilitary = DeserializeMarginProfile(dictionary["margins_military"], userPersonalization.MarginsMilitary);
			}
			if (dictionary.ContainsKey("margins_custom"))
			{
				userPersonalization.MarginsCustom = DeserializeMarginProfile(dictionary["margins_custom"], userPersonalization.MarginsCustom);
			}
			if (dictionary.ContainsKey("margins_youth"))
			{
				userPersonalization.MarginsYouth = DeserializeMarginProfile(dictionary["margins_youth"], userPersonalization.MarginsYouth);
			}
			if (dictionary.ContainsKey("typography_admin"))
			{
				userPersonalization.TypographyAdmin = DeserializeTypographyProfile(dictionary["typography_admin"], userPersonalization.TypographyAdmin);
			}
			if (dictionary.ContainsKey("typography_party"))
			{
				userPersonalization.TypographyParty = DeserializeTypographyProfile(dictionary["typography_party"], userPersonalization.TypographyParty);
			}
			if (dictionary.ContainsKey("typography_military"))
			{
				userPersonalization.TypographyMilitary = DeserializeTypographyProfile(dictionary["typography_military"], userPersonalization.TypographyMilitary);
			}
			if (dictionary.ContainsKey("typography_custom"))
			{
				userPersonalization.TypographyCustom = DeserializeTypographyProfile(dictionary["typography_custom"], userPersonalization.TypographyCustom);
			}
			if (dictionary.ContainsKey("typography_youth"))
			{
				userPersonalization.TypographyYouth = DeserializeTypographyProfile(dictionary["typography_youth"], userPersonalization.TypographyYouth);
			}
			if (userPersonalization.TypographyAdmin != null)
			{
				userPersonalization.TypographyAdmin.ValidateAndClamp(RulePackType.ND30_2020);
			}
			if (userPersonalization.TypographyParty != null)
			{
				userPersonalization.TypographyParty.ValidateAndClamp(RulePackType.HD05_VPTW);
			}
			if (userPersonalization.TypographyMilitary != null)
			{
				userPersonalization.TypographyMilitary.ValidateAndClamp(RulePackType.TT68_2023_BQP);
			}
			if (userPersonalization.TypographyCustom != null)
			{
				userPersonalization.TypographyCustom.ValidateAndClamp(RulePackType.ND30_2020);
			}
			if (userPersonalization.TypographyYouth != null)
			{
				userPersonalization.TypographyYouth.ValidateAndClamp(RulePackType.HD29_TWDTN);
			}
			userPersonalization.MarginTopMm = GetFloat(dictionary, "margin_top_mm", userPersonalization.MarginTopMm);
			userPersonalization.MarginBottomMm = GetFloat(dictionary, "margin_bottom_mm", userPersonalization.MarginBottomMm);
			userPersonalization.MarginLeftMm = GetFloat(dictionary, "margin_left_mm", userPersonalization.MarginLeftMm);
			userPersonalization.MarginRightMm = GetFloat(dictionary, "margin_right_mm", userPersonalization.MarginRightMm);
			userPersonalization.FirstLineIndentCm = GetFloat(dictionary, "first_line_indent_cm", userPersonalization.FirstLineIndentCm);
			userPersonalization.SpacingAfterPt = GetFloat(dictionary, "spacing_after_pt", userPersonalization.SpacingAfterPt);
			if (dictionary.ContainsKey("line_spacing_rule"))
			{
				userPersonalization.LineSpacingRule = GetString(dictionary, "line_spacing_rule");
			}
			userPersonalization.SizeQuocHieu = (float)Math.Round(GetFloat(dictionary, "size_quoc_hieu", userPersonalization.SizeQuocHieu));
			userPersonalization.SizeTieuNgu = (float)Math.Round(GetFloat(dictionary, "size_tieu_ngu", userPersonalization.SizeTieuNgu));
			userPersonalization.SizeCoQuan = (float)Math.Round(GetFloat(dictionary, "size_co_quan", userPersonalization.SizeCoQuan));
			userPersonalization.SizeSoKyHieu = (float)Math.Round(GetFloat(dictionary, "size_so_ky_hieu", userPersonalization.SizeSoKyHieu));
			userPersonalization.SizeDiaDanh = (float)Math.Round(GetFloat(dictionary, "size_dia_danh", userPersonalization.SizeDiaDanh));
			userPersonalization.SizeTenLoai = (float)Math.Round(GetFloat(dictionary, "size_ten_loai", userPersonalization.SizeTenLoai));
			userPersonalization.SizeTrichYeu = (float)Math.Round(GetFloat(dictionary, "size_trich_yeu", userPersonalization.SizeTrichYeu));
			userPersonalization.SizeThanBai = (float)Math.Round(GetFloat(dictionary, "size_than_bai", userPersonalization.SizeThanBai));
			userPersonalization.SizeNoiNhan = (float)Math.Round(GetFloat(dictionary, "size_noi_nhan", userPersonalization.SizeNoiNhan));
			userPersonalization.SizeChuKy = (float)Math.Round(GetFloat(dictionary, "size_chu_ky", userPersonalization.SizeChuKy));
			if (userPersonalization.TypographyCustom != null)
			{
				userPersonalization.SizeQuocHieu = userPersonalization.TypographyCustom.SizeQuocHieu;
				userPersonalization.SizeTieuNgu = userPersonalization.TypographyCustom.SizeTieuNgu;
				userPersonalization.SizeCoQuan = userPersonalization.TypographyCustom.SizeCoQuan;
				userPersonalization.SizeSoKyHieu = userPersonalization.TypographyCustom.SizeSoKyHieu;
				userPersonalization.SizeDiaDanh = userPersonalization.TypographyCustom.SizeDiaDanh;
				userPersonalization.SizeTenLoai = userPersonalization.TypographyCustom.SizeTenLoai;
				userPersonalization.SizeTrichYeu = userPersonalization.TypographyCustom.SizeTrichYeu;
				userPersonalization.SizeThanBai = userPersonalization.TypographyCustom.SizeThanBai;
				userPersonalization.SizeNoiNhan = userPersonalization.TypographyCustom.SizeNoiNhan;
				userPersonalization.SizeChuKy = userPersonalization.TypographyCustom.SizeChuKy;
			}
			if (userPersonalization.TypographyAdmin != null && Math.Abs(userPersonalization.TypographyAdmin.SizeQuocHieu - 12f) < 0.1f)
			{
				userPersonalization.TypographyAdmin.SizeQuocHieu = 13f;
			}
			if (userPersonalization.TypographyCustom != null && Math.Abs(userPersonalization.TypographyCustom.SizeQuocHieu - 12f) < 0.1f)
			{
				userPersonalization.TypographyCustom.SizeQuocHieu = 13f;
			}
			if (Math.Abs(userPersonalization.SizeQuocHieu - 12f) < 0.1f)
			{
				userPersonalization.SizeQuocHieu = 13f;
			}
			return userPersonalization;
		}

		private static string GetString(Dictionary<string, object> dict, string key)
		{
			if (dict != null && dict.ContainsKey(key) && dict[key] != null)
			{
				return dict[key].ToString();
			}
			return string.Empty;
		}

		public static bool TryParseFlexibleFloat(string input, out float result)
		{
			result = 0f;
			if (string.IsNullOrWhiteSpace(input))
			{
				return false;
			}
			string text = input.Trim();
			int num = text.LastIndexOf('.');
			int num2 = text.LastIndexOf(',');
			text = ((num < 0 || num2 < 0) ? text.Replace(',', '.') : ((num2 <= num) ? text.Replace(",", "") : text.Replace(".", "").Replace(',', '.')));
			return float.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out result);
		}

		private static float GetFloat(Dictionary<string, object> dict, string key, float defaultValue)
		{
			if (dict != null && dict.ContainsKey(key) && dict[key] != null)
			{
				object obj = dict[key];
				float num = defaultValue;
				bool flag = false;
				float result;
				if (obj is float)
				{
					num = (float)obj;
					flag = true;
				}
				else if (obj is double)
				{
					num = (float)(double)obj;
					flag = true;
				}
				else if (obj is int)
				{
					num = (int)obj;
					flag = true;
				}
				else if (obj is long)
				{
					num = (long)obj;
					flag = true;
				}
				else if (obj is decimal)
				{
					num = (float)(decimal)obj;
					flag = true;
				}
				else if (TryParseFlexibleFloat(obj.ToString(), out result))
				{
					num = result;
					flag = true;
				}
				if (flag)
				{
					if (key == "first_line_indent_cm" && num >= 50f)
					{
						num /= 100f;
					}
					return num;
				}
			}
			return defaultValue;
		}

		private static bool GetBool(Dictionary<string, object> dict, string key, bool defaultValue)
		{
			if (dict != null && dict.ContainsKey(key) && dict[key] != null)
			{
				try
				{
					return Convert.ToBoolean(dict[key]);
				}
				catch
				{
				}
			}
			return defaultValue;
		}

		private static Dictionary<string, object> SerializeMarginProfile(MarginProfile m)
		{
			if (m == null)
			{
				return null;
			}
			return new Dictionary<string, object>
			{
				{ "margin_top_mm", m.MarginTopMm },
				{ "margin_bottom_mm", m.MarginBottomMm },
				{ "margin_left_mm", m.MarginLeftMm },
				{ "margin_right_mm", m.MarginRightMm },
				{ "first_line_indent_cm", m.FirstLineIndentCm },
				{ "spacing_after_pt", m.SpacingAfterPt },
				{
					"line_spacing_rule",
					m.LineSpacingRule ?? "1.15 lines"
				}
			};
		}

		private static MarginProfile DeserializeMarginProfile(object obj, MarginProfile defaultProfile)
		{
			if (!(obj is Dictionary<string, object> dictionary))
			{
				return defaultProfile;
			}
			MarginProfile marginProfile = ((defaultProfile != null) ? defaultProfile.Clone() : new MarginProfile());
			marginProfile.MarginTopMm = GetFloat(dictionary, "margin_top_mm", marginProfile.MarginTopMm);
			marginProfile.MarginBottomMm = GetFloat(dictionary, "margin_bottom_mm", marginProfile.MarginBottomMm);
			marginProfile.MarginLeftMm = GetFloat(dictionary, "margin_left_mm", marginProfile.MarginLeftMm);
			marginProfile.MarginRightMm = GetFloat(dictionary, "margin_right_mm", marginProfile.MarginRightMm);
			marginProfile.FirstLineIndentCm = GetFloat(dictionary, "first_line_indent_cm", marginProfile.FirstLineIndentCm);
			marginProfile.SpacingAfterPt = GetFloat(dictionary, "spacing_after_pt", marginProfile.SpacingAfterPt);
			if (dictionary.ContainsKey("line_spacing_rule"))
			{
				marginProfile.LineSpacingRule = GetString(dictionary, "line_spacing_rule");
			}
			return marginProfile;
		}

		private static Dictionary<string, object> SerializeTypographyProfile(TypographyProfile t)
		{
			if (t == null)
			{
				return null;
			}
			return new Dictionary<string, object>
			{
				{ "size_quoc_hieu", t.SizeQuocHieu },
				{ "size_tieu_ngu", t.SizeTieuNgu },
				{ "size_co_quan", t.SizeCoQuan },
				{ "size_so_ky_hieu", t.SizeSoKyHieu },
				{ "size_dia_danh", t.SizeDiaDanh },
				{ "size_ten_loai", t.SizeTenLoai },
				{ "size_trich_yeu", t.SizeTrichYeu },
				{ "size_trich_yeu_cong_van", t.SizeTrichYeuCongVan },
				{ "size_than_bai", t.SizeThanBai },
				{ "size_noi_nhan", t.SizeNoiNhan },
				{ "size_chu_ky", t.SizeChuKy },
				{ "bold_quoc_hieu", t.BoldQuocHieu },
				{ "italic_quoc_hieu", t.ItalicQuocHieu },
				{ "bold_tieu_ngu", t.BoldTieuNgu },
				{ "italic_tieu_ngu", t.ItalicTieuNgu },
				{ "bold_co_quan", t.BoldCoQuan },
				{ "italic_co_quan", t.ItalicCoQuan },
				{ "bold_so_ky_hieu", t.BoldSoKyHieu },
				{ "italic_so_ky_hieu", t.ItalicSoKyHieu },
				{ "bold_dia_danh", t.BoldDiaDanh },
				{ "italic_dia_danh", t.ItalicDiaDanh },
				{ "bold_ten_loai", t.BoldTenLoai },
				{ "italic_ten_loai", t.ItalicTenLoai },
				{ "bold_trich_yeu", t.BoldTrichYeu },
				{ "italic_trich_yeu", t.ItalicTrichYeu },
				{ "bold_trich_yeu_cong_van", t.BoldTrichYeuCongVan },
				{ "italic_trich_yeu_cong_van", t.ItalicTrichYeuCongVan },
				{ "bold_than_bai", t.BoldThanBai },
				{ "italic_than_bai", t.ItalicThanBai },
				{ "bold_noi_nhan", t.BoldNoiNhan },
				{ "italic_noi_nhan", t.ItalicNoiNhan },
				{ "bold_chu_ky", t.BoldChuKy },
				{ "italic_chu_ky", t.ItalicChuKy }
			};
		}

		private static TypographyProfile DeserializeTypographyProfile(object obj, TypographyProfile defaultProfile)
		{
			if (!(obj is Dictionary<string, object> dict))
			{
				return defaultProfile;
			}
			TypographyProfile typographyProfile = ((defaultProfile != null) ? defaultProfile.Clone() : new TypographyProfile());
			typographyProfile.SizeQuocHieu = GetFloat(dict, "size_quoc_hieu", typographyProfile.SizeQuocHieu);
			typographyProfile.SizeTieuNgu = GetFloat(dict, "size_tieu_ngu", typographyProfile.SizeTieuNgu);
			typographyProfile.SizeCoQuan = GetFloat(dict, "size_co_quan", typographyProfile.SizeCoQuan);
			typographyProfile.SizeSoKyHieu = GetFloat(dict, "size_so_ky_hieu", typographyProfile.SizeSoKyHieu);
			typographyProfile.SizeDiaDanh = GetFloat(dict, "size_dia_danh", typographyProfile.SizeDiaDanh);
			typographyProfile.SizeTenLoai = GetFloat(dict, "size_ten_loai", typographyProfile.SizeTenLoai);
			typographyProfile.SizeTrichYeu = GetFloat(dict, "size_trich_yeu", typographyProfile.SizeTrichYeu);
			typographyProfile.SizeTrichYeuCongVan = GetFloat(dict, "size_trich_yeu_cong_van", typographyProfile.SizeTrichYeuCongVan);
			typographyProfile.SizeThanBai = GetFloat(dict, "size_than_bai", typographyProfile.SizeThanBai);
			typographyProfile.SizeNoiNhan = GetFloat(dict, "size_noi_nhan", typographyProfile.SizeNoiNhan);
			typographyProfile.SizeChuKy = GetFloat(dict, "size_chu_ky", typographyProfile.SizeChuKy);
			typographyProfile.BoldQuocHieu = GetBool(dict, "bold_quoc_hieu", typographyProfile.BoldQuocHieu);
			typographyProfile.ItalicQuocHieu = GetBool(dict, "italic_quoc_hieu", typographyProfile.ItalicQuocHieu);
			typographyProfile.BoldTieuNgu = GetBool(dict, "bold_tieu_ngu", typographyProfile.BoldTieuNgu);
			typographyProfile.ItalicTieuNgu = GetBool(dict, "italic_tieu_ngu", typographyProfile.ItalicTieuNgu);
			typographyProfile.BoldCoQuan = GetBool(dict, "bold_co_quan", typographyProfile.BoldCoQuan);
			typographyProfile.ItalicCoQuan = GetBool(dict, "italic_co_quan", typographyProfile.ItalicCoQuan);
			typographyProfile.BoldSoKyHieu = GetBool(dict, "bold_so_ky_hieu", typographyProfile.BoldSoKyHieu);
			typographyProfile.ItalicSoKyHieu = GetBool(dict, "italic_so_ky_hieu", typographyProfile.ItalicSoKyHieu);
			typographyProfile.BoldDiaDanh = GetBool(dict, "bold_dia_danh", typographyProfile.BoldDiaDanh);
			typographyProfile.ItalicDiaDanh = GetBool(dict, "italic_dia_danh", typographyProfile.ItalicDiaDanh);
			typographyProfile.BoldTenLoai = GetBool(dict, "bold_ten_loai", typographyProfile.BoldTenLoai);
			typographyProfile.ItalicTenLoai = GetBool(dict, "italic_ten_loai", typographyProfile.ItalicTenLoai);
			typographyProfile.BoldTrichYeu = GetBool(dict, "bold_trich_yeu", typographyProfile.BoldTrichYeu);
			typographyProfile.ItalicTrichYeu = GetBool(dict, "italic_trich_yeu", typographyProfile.ItalicTrichYeu);
			typographyProfile.BoldTrichYeuCongVan = GetBool(dict, "bold_trich_yeu_cong_van", typographyProfile.BoldTrichYeuCongVan);
			typographyProfile.ItalicTrichYeuCongVan = GetBool(dict, "italic_trich_yeu_cong_van", typographyProfile.ItalicTrichYeuCongVan);
			typographyProfile.BoldThanBai = GetBool(dict, "bold_than_bai", typographyProfile.BoldThanBai);
			typographyProfile.ItalicThanBai = GetBool(dict, "italic_than_bai", typographyProfile.ItalicThanBai);
			typographyProfile.BoldNoiNhan = GetBool(dict, "bold_noi_nhan", typographyProfile.BoldNoiNhan);
			typographyProfile.ItalicNoiNhan = GetBool(dict, "italic_noi_nhan", typographyProfile.ItalicNoiNhan);
			typographyProfile.BoldChuKy = GetBool(dict, "bold_chu_ky", typographyProfile.BoldChuKy);
			typographyProfile.ItalicChuKy = GetBool(dict, "italic_chu_ky", typographyProfile.ItalicChuKy);
			return typographyProfile;
		}

		private static List<Dictionary<string, object>> SerializeSigners(List<SignerProfile> signers)
		{
			List<Dictionary<string, object>> list = new List<Dictionary<string, object>>();
			if (signers == null)
			{
				return list;
			}
			foreach (SignerProfile signer in signers)
			{
				list.Add(new Dictionary<string, object>
				{
					{ "id", signer.Id },
					{ "alias", signer.Alias },
					{ "title", signer.AuthorityTitle },
					{ "position", signer.Position },
					{ "fullname", signer.FullName },
					{
						"military_rank",
						signer.MilitaryRank ?? ""
					},
					{ "signer_type", signer.SignerType },
					{
						"rule_pack",
						(int)signer.RulePack
					},
					{ "rule_pack_id", signer.RulePackId ?? string.Empty },
					{
						"recipient_list",
						signer.RecipientList ?? ""
					},
					{
						"storage",
						signer.Storage ?? ""
					}
				});
			}
			return list;
		}

		private static List<SignerProfile> DeserializeSigners(ArrayList arr)
		{
			List<SignerProfile> list = new List<SignerProfile>();
			if (arr == null)
			{
				return list;
			}
			foreach (Dictionary<string, object> item in arr)
			{
				int rulePack = ((!item.ContainsKey("rule_pack")) ? 1 : Convert.ToInt32(item["rule_pack"]));
				string militaryRank = (item.ContainsKey("military_rank") ? GetString(item, "military_rank") : "");
				string recipientList = (item.ContainsKey("recipient_list") ? GetString(item, "recipient_list") : "");
				string storage = (item.ContainsKey("storage") ? GetString(item, "storage") : "");
				list.Add(new SignerProfile(GetString(item, "id"), GetString(item, "alias"), GetString(item, "title"), GetString(item, "position"), GetString(item, "fullname"), GetString(item, "signer_type"), militaryRank, (RulePackType)rulePack, recipientList, storage)
					{ RulePackId = item.ContainsKey("rule_pack_id") ? GetString(item, "rule_pack_id") : string.Empty });
			}
			return list;
		}
	}
}
