using System;
using System.Collections.Generic;
using System.Linq;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;

namespace HnaVB.Core.Personalization
{
	public class UserPersonalization
	{
		public List<RulePackConfig> RulePackConfigs { get; set; } = new List<RulePackConfig>();

		public string ActiveRulePackId { get; set; } = "AGRIBANK";

		public bool HealthReminderEnabled { get; set; } = true;

		public int HealthReminderIntervalMinutes { get; set; } = 60;

		public int HealthReminderSnoozeMinutes { get; set; } = 30;

		public int HealthReminderMaxPerShift { get; set; } = 2;

		public bool FirstRunGuideDismissed { get; set; }

		public DateTime? FirstUseDate { get; set; }

		public DateTime? LastFeedbackPromptDate { get; set; }

		public string ChinhtaScanMode { get; set; } = "ultra";

		public List<AgencyProfile> AgenciesAdmin { get; set; }

		public List<AgencyProfile> AgenciesParty { get; set; }

		public List<AgencyProfile> AgenciesMilitary { get; set; }

		public List<AgencyProfile> AgenciesCustom { get; set; }

		public List<AgencyProfile> AgenciesYouth { get; set; }

		public List<SignerProfile> SignersAdmin { get; set; }

		public List<SignerProfile> SignersParty { get; set; }

		public List<SignerProfile> SignersMilitary { get; set; }

		public List<SignerProfile> SignersCustom { get; set; }

		public List<SignerProfile> SignersYouth { get; set; }

		public List<SignerProfile> Signers { get; set; }

		public List<RecipientProfile> Recipients { get; set; }

		public List<DocTitleProfile> DocTitles { get; set; }

		public List<SpecialMarkProfile> SpecialMarks { get; set; }

		public string SelectedAgencyId { get; set; }

		public string SelectedSignerId { get; set; }

		public string SelectedRecipientId { get; set; }

		public RulePackType ActiveRulePack { get; set; }

		public int AgencyStandard { get; set; }

		public int SignerStandard { get; set; }

		public int MarginStandard { get; set; }

		public int TypographyStandard { get; set; }

		public bool UseCustomAgency { get; set; }

		public bool UseCustomSigner { get; set; }

		public bool UseCustomMargins { get; set; }

		public bool UseCustomTypography { get; set; }

		public bool UseCustomParagraph { get; set; }

		public bool AmountFourAsTu { get; set; }

		public bool AmountCapitalizeFirst { get; set; }

		public bool AmountZeroTensAsLe { get; set; }

		public bool AmountThousandAsNgan { get; set; }

		public MarginProfile MarginsAdmin { get; set; }

		public MarginProfile MarginsParty { get; set; }

		public MarginProfile MarginsMilitary { get; set; }

		public MarginProfile MarginsCustom { get; set; }

		public MarginProfile MarginsYouth { get; set; }

		public TypographyProfile TypographyAdmin { get; set; }

		public TypographyProfile TypographyParty { get; set; }

		public TypographyProfile TypographyMilitary { get; set; }

		public TypographyProfile TypographyCustom { get; set; }

		public TypographyProfile TypographyYouth { get; set; }

		public float MarginTopMm
		{
			get
			{
				if (MarginsCustom == null)
				{
					return 20f;
				}
				return MarginsCustom.MarginTopMm;
			}
			set
			{
				if (MarginsCustom != null)
				{
					MarginsCustom.MarginTopMm = value;
				}
			}
		}

		public float MarginBottomMm
		{
			get
			{
				if (MarginsCustom == null)
				{
					return 20f;
				}
				return MarginsCustom.MarginBottomMm;
			}
			set
			{
				if (MarginsCustom != null)
				{
					MarginsCustom.MarginBottomMm = value;
				}
			}
		}

		public float MarginLeftMm
		{
			get
			{
				if (MarginsCustom == null)
				{
					return 30f;
				}
				return MarginsCustom.MarginLeftMm;
			}
			set
			{
				if (MarginsCustom != null)
				{
					MarginsCustom.MarginLeftMm = value;
				}
			}
		}

		public float MarginRightMm
		{
			get
			{
				if (MarginsCustom == null)
				{
					return 15f;
				}
				return MarginsCustom.MarginRightMm;
			}
			set
			{
				if (MarginsCustom != null)
				{
					MarginsCustom.MarginRightMm = value;
				}
			}
		}

		public float FirstLineIndentCm
		{
			get
			{
				if (MarginsCustom == null)
				{
					return 1f;
				}
				return MarginsCustom.FirstLineIndentCm;
			}
			set
			{
				if (MarginsCustom != null)
				{
					MarginsCustom.FirstLineIndentCm = value;
				}
			}
		}

		public float SpacingAfterPt
		{
			get
			{
				if (MarginsCustom == null)
				{
					return 6f;
				}
				return MarginsCustom.SpacingAfterPt;
			}
			set
			{
				if (MarginsCustom != null)
				{
					MarginsCustom.SpacingAfterPt = value;
				}
			}
		}

		public string LineSpacingRule
		{
			get
			{
				if (MarginsCustom == null)
				{
					return "1.15 lines";
				}
				return MarginsCustom.LineSpacingRule;
			}
			set
			{
				if (MarginsCustom != null)
				{
					MarginsCustom.LineSpacingRule = value;
				}
			}
		}

		public float SizeQuocHieu
		{
			get
			{
				if (TypographyCustom == null)
				{
					return 13f;
				}
				return TypographyCustom.SizeQuocHieu;
			}
			set
			{
				if (TypographyCustom != null)
				{
					TypographyCustom.SizeQuocHieu = (float)Math.Round(value);
				}
			}
		}

		public float SizeTieuNgu
		{
			get
			{
				if (TypographyCustom == null)
				{
					return 13f;
				}
				return TypographyCustom.SizeTieuNgu;
			}
			set
			{
				if (TypographyCustom != null)
				{
					TypographyCustom.SizeTieuNgu = (float)Math.Round(value);
				}
			}
		}

		public float SizeCoQuan
		{
			get
			{
				if (TypographyCustom == null)
				{
					return 13f;
				}
				return TypographyCustom.SizeCoQuan;
			}
			set
			{
				if (TypographyCustom != null)
				{
					TypographyCustom.SizeCoQuan = (float)Math.Round(value);
				}
			}
		}

		public float SizeSoKyHieu
		{
			get
			{
				if (TypographyCustom == null)
				{
					return 14f;
				}
				return TypographyCustom.SizeSoKyHieu;
			}
			set
			{
				if (TypographyCustom != null)
				{
					TypographyCustom.SizeSoKyHieu = (float)Math.Round(value);
				}
			}
		}

		public float SizeDiaDanh
		{
			get
			{
				if (TypographyCustom == null)
				{
					return 14f;
				}
				return TypographyCustom.SizeDiaDanh;
			}
			set
			{
				if (TypographyCustom != null)
				{
					TypographyCustom.SizeDiaDanh = (float)Math.Round(value);
				}
			}
		}

		public float SizeTenLoai
		{
			get
			{
				if (TypographyCustom == null)
				{
					return 14f;
				}
				return TypographyCustom.SizeTenLoai;
			}
			set
			{
				if (TypographyCustom != null)
				{
					TypographyCustom.SizeTenLoai = (float)Math.Round(value);
				}
			}
		}

		public float SizeTrichYeu
		{
			get
			{
				if (TypographyCustom == null)
				{
					return 14f;
				}
				return TypographyCustom.SizeTrichYeu;
			}
			set
			{
				if (TypographyCustom != null)
				{
					TypographyCustom.SizeTrichYeu = (float)Math.Round(value);
				}
			}
		}

		public float SizeTrichYeuCongVan
		{
			get
			{
				if (TypographyCustom == null)
				{
					return 13f;
				}
				return TypographyCustom.SizeTrichYeuCongVan;
			}
			set
			{
				if (TypographyCustom != null)
				{
					TypographyCustom.SizeTrichYeuCongVan = (float)Math.Round(value);
				}
			}
		}

		public float SizeThanBai
		{
			get
			{
				if (TypographyCustom == null)
				{
					return 14f;
				}
				return TypographyCustom.SizeThanBai;
			}
			set
			{
				if (TypographyCustom != null)
				{
					TypographyCustom.SizeThanBai = (float)Math.Round(value);
				}
			}
		}

		public float SizeNoiNhan
		{
			get
			{
				if (TypographyCustom == null)
				{
					return 11f;
				}
				return TypographyCustom.SizeNoiNhan;
			}
			set
			{
				if (TypographyCustom != null)
				{
					TypographyCustom.SizeNoiNhan = (float)Math.Round(value);
				}
			}
		}

		public float SizeChuKy
		{
			get
			{
				if (TypographyCustom == null)
				{
					return 14f;
				}
				return TypographyCustom.SizeChuKy;
			}
			set
			{
				if (TypographyCustom != null)
				{
					TypographyCustom.SizeChuKy = (float)Math.Round(value);
				}
			}
		}

		public RulePackConfig GetRulePackConfig(string id)
		{
			EnsureDefaultRulePacks();
			if (!string.IsNullOrEmpty(id))
			{
				RulePackConfig rulePackConfig = RulePackConfigs.FirstOrDefault((RulePackConfig r) => string.Equals(r.Id, id, StringComparison.OrdinalIgnoreCase));
				if (rulePackConfig != null)
				{
					return rulePackConfig;
				}
				if (Enum.TryParse<RulePackType>(id, ignoreCase: true, out var result))
				{
					return GetRulePackConfig(result);
				}
			}
			return RulePackConfigs.FirstOrDefault() ?? CreateDefaultRulePackConfig(RulePackType.ND30_2020);
		}

		public RulePackConfig GetRulePackConfig(RulePackType type)
		{
			EnsureDefaultRulePacks();
			RulePackConfig rulePackConfig = RulePackConfigs.FirstOrDefault((RulePackConfig r) => r.BaseType == type);
			if (rulePackConfig != null)
			{
				return rulePackConfig;
			}
			return CreateDefaultRulePackConfig(type);
		}

		public RulePackConfig GetRulePackConfigFor(RulePackType type, string preferredId = null)
		{
			EnsureDefaultRulePacks();
			if (!string.IsNullOrWhiteSpace(preferredId))
			{
				RulePackConfig rulePackConfig = RulePackConfigs.FirstOrDefault((RulePackConfig r) => string.Equals(r.Id, preferredId, StringComparison.OrdinalIgnoreCase) && r.BaseType == type);
				if (rulePackConfig != null)
				{
					return rulePackConfig;
				}
			}
			return GetRulePackConfig(type);
		}

		/// <summary>Quy chuẩn của một mẫu đã lưu (tên loại, ký hiệu...); mẫu không ghi mã thì theo quy chuẩn đang dùng.</summary>
		public RulePackConfig GetTemplateConfig(RulePackType type, string configId)
		{
			return GetRulePackConfigFor(type, string.IsNullOrEmpty(configId) ? ActiveRulePackId : configId);
		}

		public void EnsureDefaultRulePacks()
		{
			if (RulePackConfigs == null)
			{
				RulePackConfigs = new List<RulePackConfig>();
			}
			if (RulePackConfigs.Count == 0)
			{
				EnsureAllBuiltInRulePacks();
				return;
			}
			if (RulePackConfigs.Count == 2 && RulePackConfigs.Any((RulePackConfig r) => string.Equals(r?.Id, "ND30_2020", StringComparison.OrdinalIgnoreCase)) && RulePackConfigs.Any((RulePackConfig r) => string.Equals(r?.Id, "HD05_VPTW", StringComparison.OrdinalIgnoreCase)))
			{
				EnsureAllBuiltInRulePacks();
			}
			foreach (RulePackConfig rulePackConfig in RulePackConfigs)
			{
				if (rulePackConfig != null && string.IsNullOrEmpty(rulePackConfig.RightHeaderTitle))
				{
					rulePackConfig.ApplyDefaultsForBaseType(rulePackConfig.BaseType);
				}
			}
		}

		/// <summary>Trạng thái các quy chuẩn lúc đọc từ cấu hình chung (KieuBridge); null: không đọc từ đó.</summary>
		public Dictionary<string, string> RulePackBaseline { get; set; }

		/// <summary>Các quy chuẩn trong tệp cấu hình riêng của add-in đã được chuyển sang cấu hình chung (kieu_da_chuyen).</summary>
		public bool KindsMigrated { get; set; }

		public void EnsureAllBuiltInRulePacks()
		{
			if (RulePackConfigs == null)
			{
				RulePackConfigs = new List<RulePackConfig>();
			}
			foreach (RulePackConfig std in HnaVB.Core.Serialization.KieuBridge.StandardAll())
			{
				if (!RulePackConfigs.Any((RulePackConfig r) => string.Equals(r?.Id, std.Id, StringComparison.OrdinalIgnoreCase)))
				{
					RulePackConfigs.Add(std);
				}
			}
		}

		private static RulePackConfig CreateDefaultRulePackConfig(RulePackType type)
		{
			return HnaVB.Core.Serialization.KieuBridge.Standard(type);
		}

		/// <summary>Sáu quy chuẩn có sẵn đúng như bản add-in đầu tiên đã ghi vào hnavb_presets.json.</summary>
		internal static List<RulePackConfig> FirstReleaseBuiltIns()
		{
			var list = new List<RulePackConfig>();
			void Add(string id, string name, string description, RulePackType type, float right, string lineSpacing, float indent)
			{
				var c = new RulePackConfig { Id = id, Name = name, Description = description, IsBuiltIn = true };
				c.ApplyFirstReleaseDefaults(type);
				c.MarginRightMm = right;
				c.LineSpacing = lineSpacing;
				c.FirstLineIndentCm = indent;
				list.Add(c);
			}
			Add("ND30_2020", "Văn bản Hành chính (NĐ 30/2020)", "Nghị định 30/2020/NĐ-CP về công tác văn thư", RulePackType.ND30_2020, 15f, "1.15 lines", 1f);
			Add("HD05_VPTW", "Văn bản Đảng (HD 05-HD/VPTW)", "Hướng dẫn 05-HD/VPTW của Văn phòng Trung ương Đảng", RulePackType.HD05_VPTW, 15f, "Exactly 20pt", 1f);
			Add("CAND_TT26_BCA", "Công an nhân dân (TT 26/2019/TT-BCA)", "Thông tư số 26/2019/TT-BCA & Thông tư 35/2021/TT-BCA", RulePackType.CAND_TT26_BCA, 15f, "1.15 lines", 1f);
			Add("TT68_2023_BQP", "Quân đội nhân dân (TT 68/2023/TT-BQP)", "Thông tư số 68/2023/TT-BQP của Bộ Quốc phòng", RulePackType.TT68_2023_BQP, 15f, "1.15 lines", 1f);
			Add("HD29_TWDTN", "Đoàn TNCS Hồ Chí Minh (HD 29-HD/TWĐTN)", "Hướng dẫn số 29-HD/TWĐTN-VP của Ban Bí thư Trung ương Đoàn", RulePackType.HD29_TWDTN, 20f, "1.15 lines", 1.27f);
			Add("CONGDOAN_QD933_TLD", "Công đoàn Việt Nam (QĐ 933/QĐ-TLĐ)", "Quyết định số 933/QĐ-TLĐ của Tổng Liên đoàn Lao động Việt Nam", RulePackType.CONGDOAN_QD933_TLD, 15f, "1.15 lines", 1f);
			return list;
		}

		public VndReadingOptions GetVndReadingOptions()
		{
			return new VndReadingOptions
			{
				FourAsTu = AmountFourAsTu,
				CapitalizeFirst = AmountCapitalizeFirst,
				ZeroTensAsLe = AmountZeroTensAsLe,
				ThousandAsNgan = AmountThousandAsNgan
			};
		}

		public UserPersonalization()
		{
			AgenciesAdmin = new List<AgencyProfile>();
			AgenciesParty = new List<AgencyProfile>();
			AgenciesMilitary = new List<AgencyProfile>();
			AgenciesCustom = new List<AgencyProfile>();
			AgenciesYouth = new List<AgencyProfile>();
			SignersAdmin = new List<SignerProfile>();
			SignersParty = new List<SignerProfile>();
			SignersMilitary = new List<SignerProfile>();
			SignersCustom = new List<SignerProfile>();
			SignersYouth = new List<SignerProfile>();
			Signers = new List<SignerProfile>();
			Recipients = new List<RecipientProfile>();
			DocTitles = new List<DocTitleProfile>();
			SpecialMarks = new List<SpecialMarkProfile>();
			ActiveRulePack = RulePackType.ND30_2020;
			AgencyStandard = 0;
			SignerStandard = 0;
			MarginStandard = 0;
			TypographyStandard = 0;
			UseCustomAgency = false;
			UseCustomSigner = false;
			UseCustomMargins = false;
			UseCustomTypography = false;
			UseCustomParagraph = false;
			AmountFourAsTu = false;
			AmountCapitalizeFirst = true;
			AmountZeroTensAsLe = false;
			AmountThousandAsNgan = false;
			MarginsAdmin = MarginProfile.CreateND30Default();
			MarginsParty = MarginProfile.CreateHD05Default();
			MarginsMilitary = MarginProfile.CreateTT68Default();
			MarginsCustom = MarginProfile.CreateND30Default();
			MarginsYouth = MarginProfile.CreateHD29Default();
			TypographyAdmin = TypographyProfile.CreateND30Default();
			TypographyParty = TypographyProfile.CreateHD05Default();
			TypographyMilitary = TypographyProfile.CreateTT68Default();
			TypographyCustom = TypographyProfile.CreateND30Default();
			TypographyYouth = TypographyProfile.CreateHD29Default();
			EnsureDefaultRulePacks();
		}

		public MarginProfile GetMarginsByStandard(int standard)
		{
			switch (standard)
			{
			case 1:
				return MarginsParty ?? (MarginsParty = MarginProfile.CreateHD05Default());
			case 2:
				return MarginsMilitary ?? (MarginsMilitary = MarginProfile.CreateTT68Default());
			case 3:
				return MarginsCustom ?? (MarginsCustom = MarginProfile.CreateND30Default());
			case 4:
				return MarginsYouth ?? (MarginsYouth = MarginProfile.CreateHD29Default());
			default:
				return MarginsAdmin ?? (MarginsAdmin = MarginProfile.CreateND30Default());
			}
		}

		public MarginProfile GetActiveMargins(RulePackType activeRulePack)
		{
			if (UseCustomMargins)
			{
				return MarginsCustom ?? (MarginsCustom = MarginProfile.CreateND30Default());
			}
			switch (activeRulePack)
			{
			case RulePackType.HD05_VPTW:
				return MarginsParty ?? (MarginsParty = MarginProfile.CreateHD05Default());
			case RulePackType.TT68_2023_BQP:
				return MarginsMilitary ?? (MarginsMilitary = MarginProfile.CreateTT68Default());
			case RulePackType.HD29_TWDTN:
				return MarginsYouth ?? (MarginsYouth = MarginProfile.CreateHD29Default());
			default:
				return MarginsAdmin ?? (MarginsAdmin = MarginProfile.CreateND30Default());
			}
		}

		public TypographyProfile GetTypographyByStandard(int standard)
		{
			switch (standard)
			{
			case 1:
				return TypographyParty ?? (TypographyParty = TypographyProfile.CreateHD05Default());
			case 2:
				return TypographyMilitary ?? (TypographyMilitary = TypographyProfile.CreateTT68Default());
			case 3:
				return TypographyCustom ?? (TypographyCustom = TypographyProfile.CreateND30Default());
			case 4:
				return TypographyYouth ?? (TypographyYouth = TypographyProfile.CreateHD29Default());
			default:
				return TypographyAdmin ?? (TypographyAdmin = TypographyProfile.CreateND30Default());
			}
		}

		public TypographyProfile GetActiveTypography(RulePackType activeRulePack)
		{
			if (UseCustomTypography)
			{
				return TypographyCustom ?? (TypographyCustom = TypographyProfile.CreateND30Default());
			}
			switch (activeRulePack)
			{
			case RulePackType.HD05_VPTW:
				return TypographyParty ?? (TypographyParty = TypographyProfile.CreateHD05Default());
			case RulePackType.TT68_2023_BQP:
				return TypographyMilitary ?? (TypographyMilitary = TypographyProfile.CreateTT68Default());
			case RulePackType.HD29_TWDTN:
				return TypographyYouth ?? (TypographyYouth = TypographyProfile.CreateHD29Default());
			default:
				return TypographyAdmin ?? (TypographyAdmin = TypographyProfile.CreateND30Default());
			}
		}

		public List<AgencyProfile> GetAgenciesByRulePack(RulePackType rulePack)
		{
			switch (rulePack)
			{
			case RulePackType.HD05_VPTW:
				return AgenciesParty;
			case RulePackType.TT68_2023_BQP:
				return AgenciesMilitary;
			case RulePackType.HD29_TWDTN:
				return AgenciesYouth;
			default:
				return AgenciesAdmin;
			}
		}

		public List<AgencyProfile> GetAgenciesByStandard(int standard)
		{
			switch (standard)
			{
			case 1:
				return AgenciesParty;
			case 2:
				return AgenciesMilitary;
			case 3:
				return AgenciesCustom;
			case 4:
				return AgenciesYouth;
			default:
				return AgenciesAdmin;
			}
		}

		public List<SignerProfile> GetSignersByRulePack(RulePackType rulePack)
		{
			switch (rulePack)
			{
			case RulePackType.HD05_VPTW:
				return SignersParty;
			case RulePackType.TT68_2023_BQP:
				return SignersMilitary;
			case RulePackType.HD29_TWDTN:
				return SignersYouth;
			default:
				return SignersAdmin;
			}
		}

		public List<SignerProfile> GetSignersByStandard(int standard)
		{
			switch (standard)
			{
			case 1:
				return SignersParty;
			case 2:
				return SignersMilitary;
			case 3:
				return SignersCustom;
			case 4:
				return SignersYouth;
			default:
				return SignersAdmin;
			}
		}

		public IEnumerable<AgencyProfile> GetAllAgencies()
		{
			if (AgenciesCustom != null)
			{
				foreach (AgencyProfile item in AgenciesCustom)
				{
					if (item != null)
					{
						yield return item;
					}
				}
			}
			if (AgenciesAdmin != null)
			{
				foreach (AgencyProfile item2 in AgenciesAdmin)
				{
					if (item2 != null)
					{
						yield return item2;
					}
				}
			}
			if (AgenciesParty != null)
			{
				foreach (AgencyProfile item3 in AgenciesParty)
				{
					if (item3 != null)
					{
						yield return item3;
					}
				}
			}
			if (AgenciesMilitary != null)
			{
				foreach (AgencyProfile item4 in AgenciesMilitary)
				{
					if (item4 != null)
					{
						yield return item4;
					}
				}
			}
			if (AgenciesYouth == null)
			{
				yield break;
			}
			foreach (AgencyProfile item5 in AgenciesYouth)
			{
				if (item5 != null)
				{
					yield return item5;
				}
			}
		}

		public IEnumerable<SignerProfile> GetAllSigners()
		{
			if (SignersCustom != null)
			{
				foreach (SignerProfile item in SignersCustom)
				{
					if (item != null)
					{
						yield return item;
					}
				}
			}
			if (SignersAdmin != null)
			{
				foreach (SignerProfile item2 in SignersAdmin)
				{
					if (item2 != null)
					{
						yield return item2;
					}
				}
			}
			if (SignersParty != null)
			{
				foreach (SignerProfile item3 in SignersParty)
				{
					if (item3 != null)
					{
						yield return item3;
					}
				}
			}
			if (SignersMilitary != null)
			{
				foreach (SignerProfile item4 in SignersMilitary)
				{
					if (item4 != null)
					{
						yield return item4;
					}
				}
			}
			if (SignersYouth != null)
			{
				foreach (SignerProfile item5 in SignersYouth)
				{
					if (item5 != null)
					{
						yield return item5;
					}
				}
			}
			if (Signers == null)
			{
				yield break;
			}
			foreach (SignerProfile signer in Signers)
			{
				if (signer != null)
				{
					yield return signer;
				}
			}
		}

		public AgencyProfile GetSelectedAgency()
		{
			if (!string.IsNullOrEmpty(SelectedAgencyId))
			{
				AgencyProfile agencyProfile = GetAllAgencies().FirstOrDefault((AgencyProfile a) => a != null && a.Id == SelectedAgencyId);
				if (agencyProfile != null)
				{
					return agencyProfile;
				}
			}
			return ((AgenciesCustom != null && AgenciesCustom.Count > 0) ? AgenciesCustom : ((AgenciesAdmin != null && AgenciesAdmin.Count > 0) ? AgenciesAdmin : GetAgenciesByRulePack(ActiveRulePack)))?.FirstOrDefault();
		}

		public SignerProfile GetSelectedSigner()
		{
			if (!string.IsNullOrEmpty(SelectedSignerId))
			{
				SignerProfile signerProfile = GetAllSigners().FirstOrDefault((SignerProfile s) => s != null && s.Id == SelectedSignerId);
				if (signerProfile != null)
				{
					return signerProfile;
				}
			}
			return ((SignersCustom != null && SignersCustom.Count > 0) ? SignersCustom : ((Signers != null && Signers.Count > 0) ? Signers : ((SignersAdmin != null && SignersAdmin.Count > 0) ? SignersAdmin : GetSignersByRulePack(ActiveRulePack))))?.FirstOrDefault();
		}

		public RecipientProfile GetSelectedRecipient()
		{
			SignerProfile selectedSigner = GetSelectedSigner();
			if (selectedSigner != null && !string.IsNullOrEmpty(selectedSigner.RecipientList))
			{
				return new RecipientProfile(selectedSigner.Id + "_rec", selectedSigner.Alias ?? "Nơi nhận", selectedSigner.RecipientList, selectedSigner.RulePack);
			}
			if (!string.IsNullOrEmpty(SelectedRecipientId) && Recipients != null)
			{
				RecipientProfile recipientProfile = Recipients.FirstOrDefault((RecipientProfile r) => r != null && r.Id == SelectedRecipientId);
				if (recipientProfile != null)
				{
					return recipientProfile;
				}
			}
			object obj = Recipients?.FirstOrDefault((RecipientProfile r) => r != null && r.RulePack == ActiveRulePack);
			if (obj == null)
			{
				List<RecipientProfile> recipients = Recipients;
				if (recipients == null)
				{
					return null;
				}
				obj = recipients.FirstOrDefault();
			}
			return (RecipientProfile)obj;
		}

		public static UserPersonalization CreateDefault()
		{
			UserPersonalization userPersonalization = new UserPersonalization();
			userPersonalization.EnsureDefaultRulePacks();
			userPersonalization.MarginsCustom.MarginRightMm = 20f;
			userPersonalization.UseCustomAgency = true;
			userPersonalization.UseCustomSigner = true;
			userPersonalization.UseCustomMargins = false;
			userPersonalization.UseCustomTypography = false;
			AgencyProfile agencyProfile = new AgencyProfile("agency_agribank_chinhanh", "Agribank chi nhánh", "NGÂN HÀNG NÔNG NGHIỆP\r\nVÀ PHÁT TRIỂN NÔNG THÔN VIỆT NAM", "CHI NHÁNH ...", "...", "NHNo.[chi nhánh]-[phòng]");
			AgencyProfile agencyProfile2 = new AgencyProfile("agency_agribank_phong", "Phòng giao dịch", "NGÂN HÀNG NÔNG NGHIỆP\r\nVÀ PHÁT TRIỂN NÔNG THÔN VIỆT NAM\r\nCHI NHÁNH ...", "PHÒNG GIAO DỊCH ...", "...", "[ký hiệu phòng]");
			userPersonalization.AgenciesAdmin.Add(agencyProfile.Clone());
			userPersonalization.AgenciesAdmin.Add(agencyProfile2.Clone());
			userPersonalization.AgenciesParty.Add(agencyProfile.Clone());
			userPersonalization.AgenciesParty.Add(agencyProfile2.Clone());
			userPersonalization.AgenciesMilitary.Add(agencyProfile.Clone());
			userPersonalization.AgenciesMilitary.Add(agencyProfile2.Clone());
			userPersonalization.AgenciesYouth.Add(agencyProfile.Clone());
			userPersonalization.AgenciesYouth.Add(agencyProfile2.Clone());
			userPersonalization.AgenciesCustom.Add(agencyProfile.Clone());
			userPersonalization.AgenciesCustom.Add(agencyProfile2.Clone());
			SignerProfile signerProfile = new SignerProfile("signer_giam_doc", "Giám đốc chi nhánh", "GIÁM ĐỐC", "", "...", "Giám đốc chi nhánh", "", RulePackType.ND30_2020, "- Như trên;\r\n- Ban Giám đốc;\r\n- Lưu: VT, ...");
			SignerProfile signerProfile2 = new SignerProfile("signer_pho_giam_doc", "Phó Giám đốc (ký thay)", "KT. GIÁM ĐỐC", "PHÓ GIÁM ĐỐC", "...", "Ký thay Giám đốc", "", RulePackType.ND30_2020, "- Như trên;\r\n- Ban Giám đốc;\r\n- Lưu: VT, ...", "- Lưu: VT, ...");
			userPersonalization.SignersAdmin.Add(signerProfile.Clone());
			userPersonalization.SignersAdmin.Add(signerProfile2.Clone());
			userPersonalization.SignersParty.Add(signerProfile.Clone());
			userPersonalization.SignersParty.Add(signerProfile2.Clone());
			userPersonalization.SignersMilitary.Add(signerProfile.Clone());
			userPersonalization.SignersMilitary.Add(signerProfile2.Clone());
			userPersonalization.SignersYouth.Add(signerProfile.Clone());
			userPersonalization.SignersYouth.Add(signerProfile2.Clone());
			userPersonalization.SignersCustom.Add(signerProfile.Clone());
			userPersonalization.SignersCustom.Add(signerProfile2.Clone());
			userPersonalization.Signers.Add(signerProfile.Clone());
			userPersonalization.Signers.Add(signerProfile2.Clone());
			userPersonalization.Recipients.Add(new RecipientProfile("signer_giam_doc_rec", "Giám đốc chi nhánh", "- Như trên;\r\n- Ban Giám đốc;\r\n- Lưu: VT, ..."));
			userPersonalization.Recipients.Add(new RecipientProfile("signer_pho_giam_doc_rec", "Phó Giám đốc (ký thay)", "- Như trên;\r\n- Lưu: VT, ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_congvan", "1. Công văn hành chính / chỉ đạo", "CÔNG VĂN", "V/v ... / Kính gửi: ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_quyetdinh", "2. Tiêu đề QUYẾT ĐỊNH cá biệt", "QUYẾT ĐỊNH", "Về việc ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_qdquyche", "3. Tiêu đề QUYẾT ĐỊNH kèm Quy chế", "QUYẾT ĐỊNH", "Ban hành (Phê duyệt) Quy chế ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_nghiquyet", "4. Tiêu đề NGHỊ QUYẾT", "NGHỊ QUYẾT", "Về việc ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_totrinh", "5. Tiêu đề TỜ TRÌNH", "TỜ TRÌNH", "Về việc đề nghị phê duyệt ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_kehoach", "6. Tiêu đề KẾ HOẠCH công tác", "KẾ HOẠCH", "Thực hiện nhiệm vụ ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_baocao", "7. Tiêu đề BÁO CÁO định kỳ", "BÁO CÁO", "Kết quả thực hiện nhiệm vụ ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_thongbao", "8. Tiêu đề THÔNG BÁO kết luận", "THÔNG BÁO", "Về việc ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_bienban", "9. Tiêu đề BIÊN BẢN cuộc họp", "BIÊN BẢN", "Hội nghị / Cuộc họp ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_thucongtac", "10. Tiêu đề THƯ CÔNG TÁC", "THƯ CÔNG TÁC", "Về việc ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_giaymoi", "11. Tiêu đề GIẤY MỜI dự họp", "GIẤY MỜI", "Dự cuộc họp ..."));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_giaygioithieu", "12. Tiêu đề GIẤY GIỚI THIỆU", "GIẤY GIỚI THIỆU", ""));
			userPersonalization.DocTitles.Add(new DocTitleProfile("dt_nghiphep", "13. Tiêu đề ĐƠN XIN NGHỈ PHÉP", "ĐƠN XIN NGHỈ PHÉP", ""));
			userPersonalization.SpecialMarks.Add(new SpecialMarkProfile("sm_hoatoc", "Chỉ thị Hỏa tốc", "HỎA TỐC"));
			userPersonalization.SpecialMarks.Add(new SpecialMarkProfile("sm_thuongkhan", "Thượng khẩn", "THƯỢNG KHẨN"));
			userPersonalization.SpecialMarks.Add(new SpecialMarkProfile("sm_khan", "Khẩn", "KHẨN"));
			userPersonalization.SpecialMarks.Add(new SpecialMarkProfile("sm_tralai", "Xem xong trả lại", "XEM XONG TRẢ LẠI", isRed: false));
			userPersonalization.SpecialMarks.Add(new SpecialMarkProfile("sm_mat", "Chỉ dẫn Mật", "MẬT", isRed: false));
			userPersonalization.SpecialMarks.Add(new SpecialMarkProfile("sm_toimat", "Chỉ dẫn Tối mật", "TỐI MẬT", isRed: false));
			userPersonalization.SpecialMarks.Add(new SpecialMarkProfile("sm_tuyetmat", "Chỉ dẫn Tuyệt mật", "TUYỆT MẬT", isRed: false));
			userPersonalization.SpecialMarks.Add(new SpecialMarkProfile("sm_noibo", "Phạm vi Lưu hành nội bộ", "LƯU HÀNH NỘI BỘ", isRed: false));
			foreach (List<AgencyProfile> agencies in new[] { userPersonalization.AgenciesAdmin, userPersonalization.AgenciesParty, userPersonalization.AgenciesMilitary, userPersonalization.AgenciesYouth, userPersonalization.AgenciesCustom })
			{
				agencies.ForEach(a => a.RulePackId = "AGRIBANK");
			}
			foreach (List<SignerProfile> signers in new[] { userPersonalization.SignersAdmin, userPersonalization.SignersParty, userPersonalization.SignersMilitary, userPersonalization.SignersYouth, userPersonalization.SignersCustom, userPersonalization.Signers })
			{
				signers.ForEach(s => s.RulePackId = "AGRIBANK");
			}
			userPersonalization.DocTitles.ForEach(d => d.RulePackId = "AGRIBANK");
			userPersonalization.SpecialMarks.ForEach(m => m.RulePackId = "AGRIBANK");
			userPersonalization.SelectedAgencyId = "agency_agribank_chinhanh";
			userPersonalization.SelectedSignerId = "signer_giam_doc";
			userPersonalization.SelectedRecipientId = "signer_giam_doc_rec";
			return userPersonalization;
		}
	}
}
