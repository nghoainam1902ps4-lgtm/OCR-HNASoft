using System;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;

namespace HnaVB.Core.Models
{
	public class TypographyPreset
	{
		private float _bodySizePt = 14f;

		public string FontName { get; set; }

		public string Encoding { get; set; }

		public string FontColorHex { get; set; }

		public float BodySizePt
		{
			get
			{
				return _bodySizePt;
			}
			set
			{
				_bodySizePt = (float)Math.Round(value);
			}
		}

		public LineSpacingType LineSpacingRule { get; set; }

		public float LineSpacingValue { get; set; }

		public float FirstLineIndentMm { get; set; }

		public float SpacingBeforePt { get; set; }

		public float SpacingAfterPt { get; set; }

		public AlignmentType Alignment { get; set; }

		public float FirstLineIndentPt => UnitConverter.MmToPt(FirstLineIndentMm);

		public TypographyPreset()
		{
			FontName = "Times New Roman";
			Encoding = "Unicode TCVN 6909:2001";
			FontColorHex = "#000000";
			BodySizePt = 14f;
			LineSpacingRule = LineSpacingType.Multiple;
			LineSpacingValue = 1.15f;
			FirstLineIndentMm = 10f;
			SpacingBeforePt = 0f;
			SpacingAfterPt = 6f;
			Alignment = AlignmentType.Justify;
		}

		public TypographyPreset Clone()
		{
			return new TypographyPreset
			{
				FontName = FontName,
				Encoding = Encoding,
				FontColorHex = FontColorHex,
				BodySizePt = BodySizePt,
				LineSpacingRule = LineSpacingRule,
				LineSpacingValue = LineSpacingValue,
				FirstLineIndentMm = FirstLineIndentMm,
				SpacingBeforePt = SpacingBeforePt,
				SpacingAfterPt = SpacingAfterPt,
				Alignment = Alignment
			};
		}
	}
}
