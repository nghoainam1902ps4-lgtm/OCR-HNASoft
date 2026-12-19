namespace HnaVB.UI.SpellCheck;

public class SuggestionViewModel
{
	public string Text { get; set; }

	public double Score { get; set; }

	public string Reason { get; set; }

	public string ScoreDisplay => $"{(int)(Score * 100.0)}% tin cậy";
}
