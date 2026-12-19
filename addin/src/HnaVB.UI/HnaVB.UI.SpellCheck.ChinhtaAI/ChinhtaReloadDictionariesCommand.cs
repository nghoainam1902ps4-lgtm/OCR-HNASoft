namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public class ChinhtaReloadDictionariesCommand
{
	public string cmd { get; set; } = "reload_dictionaries";

	public int revision { get; set; }

	public int dictionaryRevision { get; set; }

	public int dictionary_revision { get; set; }
}
