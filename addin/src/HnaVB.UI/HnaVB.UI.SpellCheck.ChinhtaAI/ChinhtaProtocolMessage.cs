using System.Collections.Generic;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public class ChinhtaProtocolMessage
{
	public string type { get; set; }

	public string version { get; set; }

	public int pid { get; set; }

	public string stage { get; set; }

	public string message { get; set; }

	public string requestId { get; set; }

	public string snapshotId { get; set; }

	public string mode { get; set; }

	public int dictionaryRevision { get; set; }

	public int dictionary_revision { get; set; }

	public int revision { get; set; }

	public int current { get; set; }

	public int total { get; set; }

	public int custom_words_count { get; set; }

	public bool fatal { get; set; }

	public List<ChinhtaMistakeItem> mistakes { get; set; }

	public int GetDictionaryRevision()
	{
		if (dictionaryRevision > 0)
		{
			return dictionaryRevision;
		}
		if (dictionary_revision > 0)
		{
			return dictionary_revision;
		}
		if (revision > 0)
		{
			return revision;
		}
		return 0;
	}
}
