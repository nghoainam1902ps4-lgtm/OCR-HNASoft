using HnaVB.Core.Enums;

namespace HnaVB.UI.Personalization;

public class RulePackOptionItem
{
	public string Id { get; set; }

	public bool IsBuiltIn { get; set; }

	public RulePackType Type { get; set; }

	public string Name { get; set; }
}
