namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public class ChinhtaScanCommand
{
	public string cmd { get; set; } = "scan";

	public string requestId { get; set; }

	public string snapshotId { get; set; }

	public string mode { get; set; }

	public int dictionaryRevision { get; set; }

	public int dictionary_revision { get; set; }

	public int revision { get; set; }

	public string text { get; set; }
}
