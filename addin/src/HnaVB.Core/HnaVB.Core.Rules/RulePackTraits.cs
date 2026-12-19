using HnaVB.Core.Enums;

namespace HnaVB.Core.Rules
{
	public static class RulePackTraits
	{
		public const string PartyHeaderText = "ĐẢNG CỘNG SẢN VIỆT NAM";

		public const string YouthUnionHeaderText = "ĐOÀN TNCS HỒ CHÍ MINH";

		public const int StandardIndexAdmin = 0;

		public const int StandardIndexParty = 1;

		public const int StandardIndexMilitary = 2;

		public const int StandardIndexCustom = 3;

		public const int StandardIndexYouth = 4;

		public static bool UsesOrganizationHeader(RulePackType rulePack)
		{
			if (rulePack != RulePackType.HD05_VPTW)
			{
				return rulePack == RulePackType.HD29_TWDTN;
			}
			return true;
		}

		public static bool IsParty(RulePackType rulePack)
		{
			return rulePack == RulePackType.HD05_VPTW;
		}

		public static bool IsYouthUnion(RulePackType rulePack)
		{
			return rulePack == RulePackType.HD29_TWDTN;
		}

		public static bool IsMilitary(RulePackType rulePack)
		{
			return rulePack == RulePackType.TT68_2023_BQP;
		}

		public static bool IsPublicSecurity(RulePackType rulePack)
		{
			return rulePack == RulePackType.CAND_TT26_BCA;
		}

		public static bool IsTradeUnion(RulePackType rulePack)
		{
			return rulePack == RulePackType.CONGDOAN_QD933_TLD;
		}

		public static bool UsesRankBeforeSignerName(RulePackType rulePack)
		{
			if (rulePack != RulePackType.TT68_2023_BQP)
			{
				return rulePack == RulePackType.CAND_TT26_BCA;
			}
			return true;
		}

		public static bool UsesNationalHeader(RulePackType rulePack)
		{
			return !UsesOrganizationHeader(rulePack);
		}

		public static string GetOrganizationHeaderText(RulePackType rulePack)
		{
			if (!IsYouthUnion(rulePack))
			{
				return "ĐẢNG CỘNG SẢN VIỆT NAM";
			}
			return "ĐOÀN TNCS HỒ CHÍ MINH";
		}

		public static string GetAgencySeparator(RulePackType rulePack)
		{
			if (IsYouthUnion(rulePack))
			{
				return "***";
			}
			if (IsParty(rulePack))
			{
				return "*";
			}
			return string.Empty;
		}

		public static bool IsAsteriskSeparator(string text)
		{
			if (string.IsNullOrWhiteSpace(text))
			{
				return false;
			}
			string text2 = text.Replace("\r", "").Replace("\n", "").Replace("\a", "")
				.Replace("\v", "")
				.Replace(" ", "")
				.Replace("\t", "")
				.Trim();
			if (text2.Length == 0 || text2.Length > 5)
			{
				return false;
			}
			string text3 = text2;
			foreach (char c in text3)
			{
				if (c != '*' && c != '∗' && c != '⁎' && c != '＊')
				{
					return false;
				}
			}
			return true;
		}

		public static string GetNumberPrefix(RulePackType rulePack)
		{
			if (!IsParty(rulePack))
			{
				return "Số: ";
			}
			return "Số ";
		}

		public static bool UsesDashNumberSymbol(RulePackType rulePack)
		{
			return UsesOrganizationHeader(rulePack);
		}

		public static bool UsesTextSeparatorBelowExcerpt(RulePackType rulePack)
		{
			return UsesOrganizationHeader(rulePack);
		}

		public static string GetExcerptSeparatorText(RulePackType rulePack)
		{
			if (!IsYouthUnion(rulePack))
			{
				return "-----";
			}
			return "---------------";
		}

		public static bool ExcerptSeparatorBold(RulePackType rulePack)
		{
			return !IsYouthUnion(rulePack);
		}

		public static bool UsesSlashAuthority(RulePackType rulePack)
		{
			return IsParty(rulePack);
		}

		public static string GetShortName(RulePackType rulePack)
		{
			switch (rulePack)
			{
			case RulePackType.HD05_VPTW:
				return "Văn bản Đảng (HD 05)";
			case RulePackType.TT68_2023_BQP:
				return "Bộ Quốc phòng (TT 68)";
			case RulePackType.HD29_TWDTN:
				return "Văn bản Đoàn (HD 29)";
			case RulePackType.CAND_TT26_BCA:
				return "Công an nhân dân (CAND)";
			case RulePackType.CONGDOAN_QD933_TLD:
				return "Công đoàn (QĐ 933)";
			default:
				return "Hành chính Nhà nước (Nghị định 30)";
			}
		}

		public static string GetSourceTitle(RulePackType rulePack)
		{
			if (rulePack == RulePackType.HD05_VPTW)
			{
				return "2. Văn bản Đảng (HD 05-HD/VPTW)";
			}
			return "1. Văn bản Hành chính (Nghị định 30/2020/NĐ-CP)";
		}

		public static int ToStandardIndex(RulePackType rulePack)
		{
			if (rulePack == RulePackType.HD05_VPTW)
			{
				return 1;
			}
			return 0;
		}

		public static RulePackType FromStandardIndex(int standard)
		{
			if (standard == 1)
			{
				return RulePackType.HD05_VPTW;
			}
			return RulePackType.ND30_2020;
		}
	}
}
