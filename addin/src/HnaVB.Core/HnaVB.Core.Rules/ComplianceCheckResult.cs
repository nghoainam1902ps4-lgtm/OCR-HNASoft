using System.Collections.Generic;

namespace HnaVB.Core.Rules
{
	public sealed class ComplianceCheckResult
	{
		public bool IsCompliant { get; set; } = true;

		public List<string> Adjustments { get; } = new List<string>();

		public string Summary
		{
			get
			{
				if (!IsCompliant)
				{
					return $"⚠ Có {Adjustments.Count} thông số vượt quy chuẩn" + ((Adjustments.Count > 0) ? (": " + string.Join("; ", Adjustments)) : "");
				}
				return "✓ Hợp chuẩn quy định thể thức hiện hành";
			}
		}
	}
}
