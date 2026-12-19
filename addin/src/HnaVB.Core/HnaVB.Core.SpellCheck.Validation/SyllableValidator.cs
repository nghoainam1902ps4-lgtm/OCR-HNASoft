using System;
using System.Collections.Generic;

namespace HnaVB.Core.SpellCheck.Validation
{
	public static class SyllableValidator
	{
		private static readonly HashSet<char> Vowels = new HashSet<char>("aàáảãạăằắẳẵặâầấẩẫậeèéẻẽẹêềếểễệiìíỉĩịoòóỏõọôồốổỗộơờớởỡợuùúủũụưừứửữựyỳýỷỹỵ");

		private static readonly string[] ValidOnsets = new string[28]
		{
			"ngh", "ng", "nh", "ch", "gh", "gi", "kh", "ph", "qu", "th",
			"tr", "b", "c", "d", "đ", "g", "h", "k", "l", "m",
			"n", "p", "r", "s", "t", "v", "x", ""
		};

		private static readonly string[] ValidCodas = new string[9] { "ng", "nh", "ch", "c", "m", "n", "p", "t", "" };

		public static SyllableValidationResult Validate(string word)
		{
			if (string.IsNullOrEmpty(word))
			{
				return SyllableValidationResult.InvalidSyllable;
			}
			string text = word.ToLowerInvariant();
			string text2 = text;
			foreach (char c in text2)
			{
				if (c == 'f' || c == 'j' || c == 'w' || c == 'z')
				{
					return SyllableValidationResult.ForeignOrUnknown;
				}
			}
			bool flag = false;
			for (int j = 0; j < text.Length; j++)
			{
				if (Vowels.Contains(text[j]))
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				return SyllableValidationResult.InvalidSyllable;
			}
			string text3 = null;
			for (int k = 0; k < ValidOnsets.Length; k++)
			{
				string text4 = ValidOnsets[k];
				if (text4.Length <= 0 || !text.StartsWith(text4, StringComparison.Ordinal))
				{
					continue;
				}
				string text5 = text.Substring(text4.Length);
				bool flag2 = false;
				for (int l = 0; l < text5.Length; l++)
				{
					if (Vowels.Contains(text5[l]))
					{
						flag2 = true;
						break;
					}
				}
				if (flag2)
				{
					text3 = text4;
					break;
				}
			}
			if (text3 == null)
			{
				text3 = "";
			}
			string text6 = text.Substring(text3.Length);
			string text7 = "";
			for (int m = 0; m < ValidCodas.Length; m++)
			{
				string text8 = ValidCodas[m];
				if (text8.Length > 0 && text6.EndsWith(text8, StringComparison.Ordinal))
				{
					text7 = text8;
					break;
				}
			}
			string text9 = ((text7.Length > 0) ? text6.Substring(0, text6.Length - text7.Length) : text6);
			if (text9.Length == 0 || text9.Length > 3)
			{
				return SyllableValidationResult.InvalidSyllable;
			}
			for (int n = 0; n < text9.Length; n++)
			{
				if (!Vowels.Contains(text9[n]))
				{
					return SyllableValidationResult.InvalidSyllable;
				}
			}
			return SyllableValidationResult.ValidSyllable;
		}
	}
}
