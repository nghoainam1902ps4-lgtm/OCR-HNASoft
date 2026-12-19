using HnaVB.Core.Enums;

namespace HnaVB.UI.TaskPane;

public class RulePackOption
{
	public string Id { get; set; }

	public RulePackType Type { get; set; }

	public string Title { get; set; }

	public string Subtitle { get; set; }

	public override string ToString()
	{
		return Title;
	}
}
