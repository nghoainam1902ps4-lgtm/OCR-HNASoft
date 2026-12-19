using System;
using System.Collections.Generic;
using System.Linq;
using HnaVB.Core.Enums;

namespace HnaVB.Core.Auditing
{
	public class FormatInspectionReport
	{
		public string DocumentName { get; set; }

		public RulePackType RulePack { get; set; }

		public string RulePackName { get; set; }

		public PrintLayoutMode PrintLayout { get; set; }

		public DateTime InspectionTime { get; set; } = DateTime.Now;

		public List<FormatInspectionGroup> Groups { get; set; } = new List<FormatInspectionGroup>();

		public List<FormatInspectionItem> AllItems => Groups.SelectMany((FormatInspectionGroup g) => g.Items).ToList();

		public int TotalChecks => AllItems.Count;

		public int IssuesCount => AllItems.Count((FormatInspectionItem i) => i.HasIssue);

		public int PassedCount => AllItems.Count((FormatInspectionItem i) => !i.HasIssue);
	}
}
