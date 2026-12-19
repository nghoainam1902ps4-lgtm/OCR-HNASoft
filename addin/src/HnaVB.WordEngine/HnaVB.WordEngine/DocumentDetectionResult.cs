using System.Collections.Generic;
using HnaVB.Core.Enums;

namespace HnaVB.WordEngine
{
	public class DocumentDetectionResult
	{
		public RulePackType RulePack { get; set; } = RulePackType.ND30_2020;

		public int Confidence { get; set; }

		public string BadgeText { get; set; } = "Tự động: Hành chính (NĐ 30)";

		public string Reason { get; set; } = string.Empty;

		public bool IsConfident { get; set; }

		public List<string> Evidence { get; } = new List<string>();
	}
}
