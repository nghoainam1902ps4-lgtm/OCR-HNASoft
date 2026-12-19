namespace HnaVB.Core.Personalization
{
	public class MarginProfile
	{
		private float _firstLineIndentCm = 1f;

		public float MarginTopMm { get; set; }

		public float MarginBottomMm { get; set; }

		public float MarginLeftMm { get; set; }

		public float MarginRightMm { get; set; }

		public float FirstLineIndentCm
		{
			get
			{
				return _firstLineIndentCm;
			}
			set
			{
				_firstLineIndentCm = ((value >= 50f) ? (value / 100f) : value);
			}
		}

		public float SpacingAfterPt { get; set; }

		public string LineSpacingRule { get; set; }

		public MarginProfile()
		{
			MarginTopMm = 20f;
			MarginBottomMm = 20f;
			MarginLeftMm = 30f;
			MarginRightMm = 15f;
			FirstLineIndentCm = 1f;
			SpacingAfterPt = 6f;
			LineSpacingRule = "1.15 lines";
		}

		public MarginProfile(float topMm, float bottomMm, float leftMm, float rightMm, float indentCm, float spacingAfterPt, string lineSpacingRule)
		{
			MarginTopMm = topMm;
			MarginBottomMm = bottomMm;
			MarginLeftMm = leftMm;
			MarginRightMm = rightMm;
			FirstLineIndentCm = indentCm;
			SpacingAfterPt = spacingAfterPt;
			LineSpacingRule = lineSpacingRule ?? "1.15 lines";
		}

		public MarginProfile Clone()
		{
			return new MarginProfile(MarginTopMm, MarginBottomMm, MarginLeftMm, MarginRightMm, FirstLineIndentCm, SpacingAfterPt, LineSpacingRule);
		}

		public static MarginProfile CreateND30Default()
		{
			return new MarginProfile(20f, 20f, 30f, 15f, 1f, 6f, "1.15 lines");
		}

		public static MarginProfile CreateHD05Default()
		{
			return new MarginProfile(20f, 20f, 30f, 15f, 1f, 6f, "Exactly 20 pt");
		}

		public static MarginProfile CreateTT68Default()
		{
			return new MarginProfile(20f, 20f, 30f, 15f, 1f, 6f, "1.15 lines");
		}

		public static MarginProfile CreateHD29Default()
		{
			return new MarginProfile(20f, 20f, 30f, 20f, 1.27f, 6f, "1.15 lines");
		}
	}
}
