using System;
using System.Text;
using System.Text.RegularExpressions;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;

namespace HnaVB.Core.Rules
{
	public static class DocumentStyleResolver
	{
		public static ComponentStyle Resolve(ProfileModel profile, SemanticRole role, string documentType)
		{
			if (profile == null)
			{
				throw new ArgumentNullException("profile");
			}
			ComponentStyle componentStyle = profile.GetComponentStyle(role);
			if (role != SemanticRole.LegalGround)
			{
				return componentStyle;
			}
			ComponentStyle componentStyle2 = componentStyle.Clone();
			componentStyle2.Bold = false;
			componentStyle2.Italic = (profile.CustomConfig != null ? profile.CustomConfig.ItalicCanCu : profile.RulePack == RulePackType.ND30_2020 || profile.RulePack == RulePackType.CAND_TT26_BCA) || (profile.RulePack == RulePackType.TT68_2023_BQP && UsesItalicGrounds(documentType));
			componentStyle2.SizePt = LegalFontSizeStandards.EnsureLegalInteger(profile.RulePack, role, componentStyle.SizePt);
			return componentStyle2;
		}

		public static bool UsesItalicGrounds(string documentType)
		{
			return Regex.IsMatch(Regex.Replace(Regex.Replace((documentType ?? "").Normalize(NormalizationForm.FormD), "\\p{IsCombiningDiacriticalMarks}+", "").Replace('đ', 'd').Replace('Đ', 'D'), "\\s+", " ").Trim().ToUpperInvariant(), "^(NGHI QUYET|QUYET DINH|QUY CHE|QUY DINH)(\\s*\\(CA BIET\\))?\\s*:?$");
		}
	}
}
