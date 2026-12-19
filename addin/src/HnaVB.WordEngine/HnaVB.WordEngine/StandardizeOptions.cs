namespace HnaVB.WordEngine
{
	public sealed class StandardizeOptions
	{
		public bool PageSetup { get; set; }

		public bool FontAndSize { get; set; }

		public bool ParagraphSpacing { get; set; }

		public bool HeaderBlock { get; set; }

		public bool TitleAndSubject { get; set; }

		public bool SignatureBlock { get; set; }

		public bool Tables { get; set; }

		public bool PageNumbers { get; set; }

		public bool PunctuationAndSpaces { get; set; }

		public bool ItalicQuotes { get; set; }

		public bool AntiRunt { get; set; }

		public bool RemoveBlankPages { get; set; }

		public bool Formulas { get; set; }

		public bool CleanAIText { get; set; }

		public bool Typography
		{
			get
			{
				if (!FontAndSize && !ParagraphSpacing && !HeaderBlock && !TitleAndSubject && !SignatureBlock)
				{
					return PunctuationAndSpaces;
				}
				return true;
			}
			set
			{
				FontAndSize = value;
				ParagraphSpacing = value;
				HeaderBlock = value;
				TitleAndSubject = value;
				SignatureBlock = value;
				PunctuationAndSpaces = value;
			}
		}

		public static StandardizeOptions All => new StandardizeOptions();

		public bool IsEmpty
		{
			get
			{
				if (!PageSetup && !FontAndSize && !ParagraphSpacing && !HeaderBlock && !TitleAndSubject && !SignatureBlock && !Tables && !PageNumbers && !PunctuationAndSpaces && !ItalicQuotes && !AntiRunt && !RemoveBlankPages && !Formulas)
				{
					return !CleanAIText;
				}
				return false;
			}
		}

		public StandardizeOptions()
		{
			PageSetup = true;
			FontAndSize = true;
			ParagraphSpacing = true;
			HeaderBlock = true;
			TitleAndSubject = true;
			SignatureBlock = true;
			Tables = true;
			PageNumbers = true;
			PunctuationAndSpaces = true;
			ItalicQuotes = false;
			AntiRunt = false;
			RemoveBlankPages = true;
			Formulas = false;
			CleanAIText = false;
		}
	}
}
