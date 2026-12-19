using System;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;

namespace HnaVB.Core.Models
{
	public class ComponentStyle
	{
		private float _sizePt = 14f;

		public SemanticRole Role { get; set; }

		public float SizePt
		{
			get
			{
				return _sizePt;
			}
			set
			{
				_sizePt = (float)(Math.Round((double)value * 2.0) / 2.0);
			}
		}

		public bool Bold { get; set; }

		public bool Italic { get; set; }

		public UnderlineRuleType UnderlineRule { get; set; }

		public AlignmentType Alignment { get; set; }

		public bool IsUppercase { get; set; }

		public bool IsTitleCase { get; set; }

		public string Prefix { get; set; }

		public string Suffix { get; set; }

		public float? SpacingBeforePt { get; set; }

		public float? SpacingAfterPt { get; set; }

		public LineSpacingType? LineSpacingRule { get; set; }

		public float? LineSpacingValue { get; set; }

		public float? FirstLineIndentMm { get; set; }

		public bool? KeepWithNext { get; set; }

		public bool? KeepLinesTogether { get; set; }

		public bool HasBorderBox { get; set; }

		public float? FirstLineIndentPt
		{
			get
			{
				if (!FirstLineIndentMm.HasValue)
				{
					return null;
				}
				return UnitConverter.MmToPt(FirstLineIndentMm.Value);
			}
		}

		public ComponentStyle()
		{
			SizePt = 14f;
			Bold = false;
			Italic = false;
			UnderlineRule = UnderlineRuleType.None;
			Alignment = AlignmentType.Left;
			IsUppercase = false;
			IsTitleCase = false;
			Prefix = string.Empty;
			Suffix = string.Empty;
			HasBorderBox = false;
		}

		public ComponentStyle(SemanticRole role, float sizePt, bool bold = false, bool italic = false, AlignmentType alignment = AlignmentType.Left, UnderlineRuleType underline = UnderlineRuleType.None)
		{
			Role = role;
			SizePt = sizePt;
			Bold = bold;
			Italic = italic;
			Alignment = alignment;
			UnderlineRule = underline;
			IsUppercase = false;
			IsTitleCase = false;
			Prefix = string.Empty;
			Suffix = string.Empty;
			HasBorderBox = false;
		}

		public ComponentStyle Clone()
		{
			return new ComponentStyle
			{
				Role = Role,
				SizePt = SizePt,
				Bold = Bold,
				Italic = Italic,
				UnderlineRule = UnderlineRule,
				Alignment = Alignment,
				IsUppercase = IsUppercase,
				IsTitleCase = IsTitleCase,
				Prefix = Prefix,
				Suffix = Suffix,
				SpacingBeforePt = SpacingBeforePt,
				SpacingAfterPt = SpacingAfterPt,
				LineSpacingRule = LineSpacingRule,
				LineSpacingValue = LineSpacingValue,
				FirstLineIndentMm = FirstLineIndentMm,
				KeepWithNext = KeepWithNext,
				KeepLinesTogether = KeepLinesTogether,
				HasBorderBox = HasBorderBox
			};
		}
	}
}
