using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public static class ChinhtaAIWrongWordDictionary
{
	private static readonly object _syncLock = new object();

	private static HashSet<string> _words = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

	private static string _dictionaryPath;

	public static void Load()
	{
		lock (_syncLock)
		{
			try
			{
				_dictionaryPath = ChinhtaAISpellCheckHelper.GetIncorrectWordsFilePath();
				if (File.Exists(_dictionaryPath))
				{
					_words = new HashSet<string>(from l in File.ReadAllLines(_dictionaryPath, Encoding.UTF8)
						where !string.IsNullOrWhiteSpace(l) && !l.StartsWith("#")
						select l.Trim(), StringComparer.OrdinalIgnoreCase);
				}
				else
				{
					_words = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
				}
			}
			catch (Exception)
			{
			}
		}
	}

	public static void Save()
	{
		lock (_syncLock)
		{
			try
			{
				if (string.IsNullOrEmpty(_dictionaryPath))
				{
					_dictionaryPath = ChinhtaAISpellCheckHelper.GetIncorrectWordsFilePath();
				}
				string directoryName = Path.GetDirectoryName(_dictionaryPath);
				if (!string.IsNullOrEmpty(directoryName))
				{
					Directory.CreateDirectory(directoryName);
				}
				File.WriteAllLines(_dictionaryPath, _words.OrderBy((string w) => w), Encoding.UTF8);
			}
			catch (Exception)
			{
			}
		}
	}

	public static void Add(string word)
	{
		if (string.IsNullOrWhiteSpace(word))
		{
			return;
		}
		lock (_syncLock)
		{
			if (_words.Add(word.Trim()))
			{
				Save();
			}
		}
	}

	public static void Remove(string word)
	{
		if (string.IsNullOrWhiteSpace(word))
		{
			return;
		}
		lock (_syncLock)
		{
			if (_words.Remove(word.Trim()))
			{
				Save();
			}
		}
	}

	public static bool Contains(string word)
	{
		if (string.IsNullOrWhiteSpace(word))
		{
			return false;
		}
		lock (_syncLock)
		{
			return _words.Contains(word.Trim());
		}
	}

	public static List<string> GetAllWords()
	{
		lock (_syncLock)
		{
			return _words.OrderBy((string w) => w).ToList();
		}
	}
}
