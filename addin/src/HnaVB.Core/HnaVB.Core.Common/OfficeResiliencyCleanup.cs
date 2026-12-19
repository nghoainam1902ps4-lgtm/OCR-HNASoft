using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace HnaVB.Core.Common
{
	public static class OfficeResiliencyCleanup
	{
		private static readonly Regex OwnedIdentifier = new Regex("(?<![\\p{L}\\p{N}_.-])HnaVB\\.(?:Loader(?:32|64)\\.dll|Addin\\.dll|Addin\\.TaskPaneControl|Addin)(?![\\p{L}\\p{N}_.-])", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

		private static readonly Regex OwnedFriendlyName = new Regex("(?:^|\\x00)HNA Văn bản(?: \\d+(?:\\.\\d+)*)?(?:\\x00|$)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

		private static bool ContainsOwnedIdentifier(string text)
		{
			if (!OwnedIdentifier.IsMatch(text ?? ""))
			{
				return OwnedFriendlyName.IsMatch(text ?? "");
			}
			return true;
		}

		public static bool IdentifiesAddin(string name, object data)
		{
			if (ContainsOwnedIdentifier(name))
			{
				return true;
			}
			if (data is byte[] array)
			{
				if (!ContainsOwnedIdentifier(Encoding.Unicode.GetString(array)) && !ContainsOwnedIdentifier(Encoding.UTF8.GetString(array)))
				{
					if (array.Length > 1)
					{
						return ContainsOwnedIdentifier(Encoding.Unicode.GetString(array, 1, array.Length - 1));
					}
					return false;
				}
				return true;
			}
			if (data is string text)
			{
				return ContainsOwnedIdentifier(text);
			}
			if (data is string[] array2)
			{
				string[] array3 = array2;
				for (int i = 0; i < array3.Length; i++)
				{
					if (ContainsOwnedIdentifier(array3[i]))
					{
						return true;
					}
				}
			}
			return false;
		}

		public static void RemoveOwnValues(RegistryKey root, string path)
		{
			using (RegistryKey registryKey = root.OpenSubKey(path, writable: true))
			{
				if (registryKey == null)
				{
					return;
				}
				string[] valueNames = registryKey.GetValueNames();
				foreach (string name in valueNames)
				{
					if (IdentifiesAddin(name, registryKey.GetValue(name)))
					{
						registryKey.DeleteValue(name, throwOnMissingValue: false);
					}
				}
			}
		}
	}
}
