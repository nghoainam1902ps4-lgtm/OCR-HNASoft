#define TRACE
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public static class ChinhtaDocumentSession
{
	public const WdColorIndex HIGHLIGHT_COLOR = WdColorIndex.wdBrightGreen;

	public const WdColorIndex NO_HIGHLIGHT = WdColorIndex.wdAuto;

	public static bool GetDocumentSnapshot(Document doc, out string text, out string snapshotId)
	{
		text = null;
		snapshotId = null;
		if (doc == null)
		{
			return false;
		}
		try
		{
			text = doc.Content?.Text ?? "";
			snapshotId = $"{doc.Name}_{text.Length}_{DateTime.UtcNow.Ticks}";
			return !string.IsNullOrWhiteSpace(text) && text.Length >= 2;
		}
		catch (Exception)
		{
			return false;
		}
	}

	public static void HighlightMistakes(Document doc, IEnumerable<ChinhtaMistakeItem> mistakes)
	{
		if (doc == null || mistakes == null)
		{
			return;
		}
		try
		{
			HashSet<string> hashSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
			foreach (ChinhtaMistakeItem mistake in mistakes)
			{
				if (mistake == null || string.IsNullOrWhiteSpace(mistake.wrong))
				{
					continue;
				}
				string text = CleanWordForSearch(mistake.wrong);
				if (string.IsNullOrEmpty(text))
				{
					continue;
				}
				string text2 = CleanWordForSearch(mistake.pre);
				string text3 = CleanWordForSearch(mistake.post);
				bool flag = !string.IsNullOrEmpty(text2) || !string.IsNullOrEmpty(text3);
				string item = text + "|" + text2 + "|" + text3;
				if (hashSet.Contains(item))
				{
					continue;
				}
				hashSet.Add(item);
				bool matchCase = !string.IsNullOrEmpty(mistake.right) && string.Equals(text, CleanWordForSearch(mistake.right), StringComparison.OrdinalIgnoreCase) && !string.Equals(text, CleanWordForSearch(mistake.right), StringComparison.Ordinal);
				Range content = doc.Content;
				Find find = content.Find;
				find.ClearFormatting();
				find.Text = text;
				find.MatchCase = matchCase;
				find.MatchWholeWord = true;
				find.MatchWildcards = false;
				find.Forward = true;
				find.Wrap = WdFindWrap.wdFindStop;
				while (true)
				{
					object FindText = Type.Missing;
					object MatchCase = Type.Missing;
					object MatchWholeWord = Type.Missing;
					object MatchWildcards = Type.Missing;
					object MatchSoundsLike = Type.Missing;
					object MatchAllWordForms = Type.Missing;
					object Forward = Type.Missing;
					object Wrap = Type.Missing;
					object Format = Type.Missing;
					object ReplaceWith = Type.Missing;
					object Replace = Type.Missing;
					object MatchKashida = Type.Missing;
					object MatchDiacritics = Type.Missing;
					object MatchAlefHamza = Type.Missing;
					object MatchControl = Type.Missing;
					if (!find.Execute(ref FindText, ref MatchCase, ref MatchWholeWord, ref MatchWildcards, ref MatchSoundsLike, ref MatchAllWordForms, ref Forward, ref Wrap, ref Format, ref ReplaceWith, ref Replace, ref MatchKashida, ref MatchDiacritics, ref MatchAlefHamza, ref MatchControl))
					{
						break;
					}
					if (IsWordBoundary(doc, content.Start, content.End))
					{
						bool flag2 = true;
						if (flag)
						{
							if (!string.IsNullOrEmpty(text2))
							{
								int num = Math.Max(0, content.Start - 50);
								FindText = num;
								MatchCase = content.Start;
								if (!IsContextPreMatch(doc.Range(ref FindText, ref MatchCase).Text ?? "", text2))
								{
									flag2 = false;
								}
							}
							if (flag2 && !string.IsNullOrEmpty(text3))
							{
								int num2 = Math.Min(doc.Content.End, content.End + 50);
								MatchCase = content.End;
								FindText = num2;
								if (!IsContextPostMatch(doc.Range(ref MatchCase, ref FindText).Text ?? "", text3))
								{
									flag2 = false;
								}
							}
						}
						if (flag2)
						{
							content.HighlightColorIndex = WdColorIndex.wdBrightGreen;
						}
					}
					FindText = WdCollapseDirection.wdCollapseEnd;
					content.Collapse(ref FindText);
				}
			}
		}
		catch (Exception)
		{
		}
	}

	public static bool NavigateToWord(Document doc, string wrongText, string contextBefore = "", string contextAfter = "")
	{
		if (doc == null || string.IsNullOrWhiteSpace(wrongText))
		{
			return false;
		}
		try
		{
			string text = CleanWordForSearch(wrongText);
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			Selection selection = doc.Application.Selection;
			int start = selection.Range.Start;
			int end = selection.Range.End;
			Find find = selection.Find;
			find.ClearFormatting();
			find.Text = text;
			find.MatchCase = false;
			find.MatchWholeWord = true;
			find.Forward = true;
			find.Wrap = WdFindWrap.wdFindContinue;
			int num = -1;
			bool flag = false;
			int num2 = 0;
			string text2 = CleanWordForSearch(contextBefore);
			string text3 = CleanWordForSearch(contextAfter);
			bool flag2 = !string.IsNullOrEmpty(text2) || !string.IsNullOrEmpty(text3);
			Range range = null;
			while (num2++ < 100)
			{
				object FindText = Type.Missing;
				object MatchCase = Type.Missing;
				object MatchWholeWord = Type.Missing;
				object MatchWildcards = Type.Missing;
				object MatchSoundsLike = Type.Missing;
				object MatchAllWordForms = Type.Missing;
				object Forward = Type.Missing;
				object Wrap = Type.Missing;
				object Format = Type.Missing;
				object ReplaceWith = Type.Missing;
				object Replace = Type.Missing;
				object MatchKashida = Type.Missing;
				object MatchDiacritics = Type.Missing;
				object MatchAlefHamza = Type.Missing;
				object MatchControl = Type.Missing;
				if (!find.Execute(ref FindText, ref MatchCase, ref MatchWholeWord, ref MatchWildcards, ref MatchSoundsLike, ref MatchAllWordForms, ref Forward, ref Wrap, ref Format, ref ReplaceWith, ref Replace, ref MatchKashida, ref MatchDiacritics, ref MatchAlefHamza, ref MatchControl))
				{
					break;
				}
				int start2 = selection.Range.Start;
				int end2 = selection.Range.End;
				if (num == -1)
				{
					num = start2;
				}
				else if (start2 == num)
				{
					break;
				}
				if (!IsWordBoundary(doc, start2, end2))
				{
					continue;
				}
				if (range == null)
				{
					MatchCase = start2;
					FindText = end2;
					range = doc.Range(ref MatchCase, ref FindText);
				}
				if (flag2)
				{
					bool flag3 = true;
					if (!string.IsNullOrEmpty(text2))
					{
						int num3 = Math.Max(0, start2 - 50);
						FindText = num3;
						MatchCase = start2;
						if (!IsContextPreMatch(doc.Range(ref FindText, ref MatchCase).Text ?? "", text2))
						{
							flag3 = false;
						}
					}
					if (flag3 && !string.IsNullOrEmpty(text3))
					{
						int num4 = Math.Min(doc.Content.End, end2 + 50);
						MatchCase = end2;
						FindText = num4;
						if (!IsContextPostMatch(doc.Range(ref MatchCase, ref FindText).Text ?? "", text3))
						{
							flag3 = false;
						}
					}
					if (flag3)
					{
						flag = true;
						break;
					}
					continue;
				}
				flag = true;
				break;
			}
			if (!flag && !flag2 && range != null)
			{
				try
				{
					selection.Range.SetRange(range.Start, range.End);
				}
				catch
				{
				}
				flag = true;
			}
			if (flag)
			{
				try
				{
					doc.Application.Activate();
					Window window = doc.ActiveWindow ?? doc.Application.ActiveWindow;
					if (window != null)
					{
						Range range2 = selection.Range;
						object MatchControl = true;
						window.ScrollIntoView(range2, ref MatchControl);
						MatchControl = Type.Missing;
						object MatchAlefHamza = 8;
						object MatchDiacritics = Type.Missing;
						object MatchKashida = Type.Missing;
						window.SmallScroll(ref MatchControl, ref MatchAlefHamza, ref MatchDiacritics, ref MatchKashida);
					}
				}
				catch
				{
				}
				return true;
			}
			try
			{
				selection.SetRange(start, end);
			}
			catch
			{
			}
			return false;
		}
		catch (Exception)
		{
			return false;
		}
	}

	public static bool IgnoreWord(Document doc, string wrongText, string contextBefore = "", string contextAfter = "")
	{
		if (doc == null || string.IsNullOrWhiteSpace(wrongText))
		{
			return false;
		}
		try
		{
			string text = CleanWordForSearch(wrongText);
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			string text2 = CleanWordForSearch(contextBefore);
			string text3 = CleanWordForSearch(contextAfter);
			bool flag = !string.IsNullOrEmpty(text2) || !string.IsNullOrEmpty(text3);
			Range content = doc.Content;
			Find find = content.Find;
			find.ClearFormatting();
			find.Text = text;
			find.MatchCase = false;
			find.MatchWholeWord = true;
			find.Forward = true;
			find.Wrap = WdFindWrap.wdFindStop;
			int num = 0;
			while (true)
			{
				object FindText = Type.Missing;
				object MatchCase = Type.Missing;
				object MatchWholeWord = Type.Missing;
				object MatchWildcards = Type.Missing;
				object MatchSoundsLike = Type.Missing;
				object MatchAllWordForms = Type.Missing;
				object Forward = Type.Missing;
				object Wrap = Type.Missing;
				object Format = Type.Missing;
				object ReplaceWith = Type.Missing;
				object Replace = Type.Missing;
				object MatchKashida = Type.Missing;
				object MatchDiacritics = Type.Missing;
				object MatchAlefHamza = Type.Missing;
				object MatchControl = Type.Missing;
				if (!find.Execute(ref FindText, ref MatchCase, ref MatchWholeWord, ref MatchWildcards, ref MatchSoundsLike, ref MatchAllWordForms, ref Forward, ref Wrap, ref Format, ref ReplaceWith, ref Replace, ref MatchKashida, ref MatchDiacritics, ref MatchAlefHamza, ref MatchControl))
				{
					break;
				}
				if (IsWordBoundary(doc, content.Start, content.End))
				{
					bool flag2 = true;
					if (flag)
					{
						if (!string.IsNullOrEmpty(text2))
						{
							int num2 = Math.Max(0, content.Start - 50);
							FindText = num2;
							MatchCase = content.Start;
							if (!IsContextPreMatch(doc.Range(ref FindText, ref MatchCase).Text ?? "", text2))
							{
								flag2 = false;
							}
						}
						if (flag2 && !string.IsNullOrEmpty(text3))
						{
							int num3 = Math.Min(doc.Content.End, content.End + 50);
							MatchCase = content.End;
							FindText = num3;
							if (!IsContextPostMatch(doc.Range(ref MatchCase, ref FindText).Text ?? "", text3))
							{
								flag2 = false;
							}
						}
					}
					if (flag2)
					{
						content.HighlightColorIndex = WdColorIndex.wdAuto;
						num++;
					}
				}
				FindText = WdCollapseDirection.wdCollapseEnd;
				content.Collapse(ref FindText);
			}
			return num > 0;
		}
		catch (Exception)
		{
			return false;
		}
	}

	public static void ClearSessionHighlights(Document doc)
	{
		if (doc == null)
		{
			return;
		}
		bool screenUpdating = true;
		bool flag = false;
		try
		{
			try
			{
				screenUpdating = doc.Application.ScreenUpdating;
				doc.Application.ScreenUpdating = false;
				flag = true;
			}
			catch
			{
			}
			Range range = null;
			try
			{
				range = doc.Content;
			}
			catch
			{
			}
			if (range == null)
			{
				return;
			}
			Find find = range.Find;
			find.ClearFormatting();
			find.Highlight = 1;
			find.Forward = true;
			find.Wrap = WdFindWrap.wdFindStop;
			int num = -1;
			while (true)
			{
				object FindText = Type.Missing;
				object MatchCase = Type.Missing;
				object MatchWholeWord = Type.Missing;
				object MatchWildcards = Type.Missing;
				object MatchSoundsLike = Type.Missing;
				object MatchAllWordForms = Type.Missing;
				object Forward = Type.Missing;
				object Wrap = Type.Missing;
				object Format = Type.Missing;
				object ReplaceWith = Type.Missing;
				object Replace = Type.Missing;
				object MatchKashida = Type.Missing;
				object MatchDiacritics = Type.Missing;
				object MatchAlefHamza = Type.Missing;
				object MatchControl = Type.Missing;
				if (find.Execute(ref FindText, ref MatchCase, ref MatchWholeWord, ref MatchWildcards, ref MatchSoundsLike, ref MatchAllWordForms, ref Forward, ref Wrap, ref Format, ref ReplaceWith, ref Replace, ref MatchKashida, ref MatchDiacritics, ref MatchAlefHamza, ref MatchControl) && range.Start > num)
				{
					num = range.Start;
					if (range.HighlightColorIndex == WdColorIndex.wdBrightGreen)
					{
						range.HighlightColorIndex = WdColorIndex.wdAuto;
					}
					Range range2 = range;
					FindText = WdCollapseDirection.wdCollapseEnd;
					range2.Collapse(ref FindText);
					continue;
				}
				break;
			}
		}
		catch (Exception)
		{
		}
		finally
		{
			if (flag)
			{
				try
				{
					doc.Application.ScreenUpdating = screenUpdating;
				}
				catch
				{
				}
			}
		}
	}

	public static bool ReplaceWord(Document doc, string wrongText, string rightText, string contextBefore = "", string contextAfter = "")
	{
		if (doc == null || string.IsNullOrWhiteSpace(wrongText) || string.IsNullOrEmpty(rightText))
		{
			return false;
		}
		try
		{
			string text = CleanWordForSearch(wrongText);
			if (string.IsNullOrEmpty(text))
			{
				return false;
			}
			bool flag = string.Equals(text, CleanWordForSearch(rightText), StringComparison.OrdinalIgnoreCase) && !string.Equals(text, CleanWordForSearch(rightText), StringComparison.Ordinal);
			Range content = doc.Content;
			Find find = content.Find;
			find.ClearFormatting();
			find.Text = text;
			find.MatchCase = flag;
			find.MatchWholeWord = true;
			find.Forward = true;
			find.Wrap = WdFindWrap.wdFindStop;
			List<Range> list = new List<Range>();
			List<Range> list2 = new List<Range>();
			string text2 = CleanWordForSearch(contextBefore);
			string text3 = CleanWordForSearch(contextAfter);
			bool flag2 = !string.IsNullOrEmpty(text2) || !string.IsNullOrEmpty(text3);
			while (true)
			{
				object FindText = Type.Missing;
				object MatchCase = Type.Missing;
				object MatchWholeWord = Type.Missing;
				object MatchWildcards = Type.Missing;
				object MatchSoundsLike = Type.Missing;
				object MatchAllWordForms = Type.Missing;
				object Forward = Type.Missing;
				object Wrap = Type.Missing;
				object Format = Type.Missing;
				object ReplaceWith = Type.Missing;
				object Replace = Type.Missing;
				object MatchKashida = Type.Missing;
				object MatchDiacritics = Type.Missing;
				object MatchAlefHamza = Type.Missing;
				object MatchControl = Type.Missing;
				if (!find.Execute(ref FindText, ref MatchCase, ref MatchWholeWord, ref MatchWildcards, ref MatchSoundsLike, ref MatchAllWordForms, ref Forward, ref Wrap, ref Format, ref ReplaceWith, ref Replace, ref MatchKashida, ref MatchDiacritics, ref MatchAlefHamza, ref MatchControl))
				{
					break;
				}
				if (IsWordBoundary(doc, content.Start, content.End))
				{
					MatchCase = content.Start;
					FindText = content.End;
					Range item = doc.Range(ref MatchCase, ref FindText);
					list.Add(item);
					if (flag2)
					{
						bool flag3 = true;
						if (!string.IsNullOrEmpty(text2))
						{
							int num = Math.Max(0, content.Start - 50);
							FindText = num;
							MatchCase = content.Start;
							if (!IsContextPreMatch(doc.Range(ref FindText, ref MatchCase).Text ?? "", text2))
							{
								flag3 = false;
							}
						}
						if (flag3 && !string.IsNullOrEmpty(text3))
						{
							int num2 = Math.Min(doc.Content.End, content.End + 50);
							MatchCase = content.End;
							FindText = num2;
							if (!IsContextPostMatch(doc.Range(ref MatchCase, ref FindText).Text ?? "", text3))
							{
								flag3 = false;
							}
						}
						if (flag3)
						{
							list2.Add(item);
						}
					}
				}
				FindText = WdCollapseDirection.wdCollapseEnd;
				content.Collapse(ref FindText);
			}
			List<Range> obj = (flag2 ? list2 : list);
			int num3 = 0;
			obj.Reverse();
			foreach (Range item2 in obj)
			{
				try
				{
					string text4 = item2.Text;
					string text5 = (flag ? rightText : ChinhtaDocumentSession.MatchCase(text4, rightText));
					item2.Text = text5;
					item2.HighlightColorIndex = WdColorIndex.wdAuto;
					num3++;
				}
				catch
				{
				}
			}
			return num3 > 0;
		}
		catch (Exception ex)
		{
			Trace.WriteLine("ReplaceWord Error: " + ex.Message);
			return false;
		}
	}

	public static bool IsWordBoundary(Document doc, int start, int end)
	{
		if (doc == null)
		{
			return false;
		}
		try
		{
			if (start > 0)
			{
				object Start = start - 1;
				object End = start;
				string text = doc.Range(ref Start, ref End)?.Text;
				if (!string.IsNullOrEmpty(text))
				{
					char c = text[0];
					if (char.IsLetterOrDigit(c) || c == '_')
					{
						return false;
					}
				}
			}
			int end2 = doc.Content.End;
			if (end < end2)
			{
				object End = end;
				object Start = end + 1;
				string text2 = doc.Range(ref End, ref Start)?.Text;
				if (!string.IsNullOrEmpty(text2))
				{
					char c2 = text2[0];
					if (char.IsLetterOrDigit(c2) || c2 == '_')
					{
						return false;
					}
				}
			}
			return true;
		}
		catch
		{
			return true;
		}
	}

	public static string MatchCase(string original, string replacement)
	{
		if (string.IsNullOrEmpty(original) || string.IsNullOrEmpty(replacement))
		{
			return replacement ?? "";
		}
		if (original.Length > 1 && original == original.ToUpper())
		{
			return replacement.ToUpper();
		}
		if (char.IsUpper(original[0]))
		{
			if (replacement.Length == 1)
			{
				return replacement.ToUpper();
			}
			return char.ToUpper(replacement[0]) + replacement.Substring(1);
		}
		return replacement;
	}

	public static string CleanWordForSearch(string rawWord)
	{
		if (string.IsNullOrWhiteSpace(rawWord))
		{
			return "";
		}
		return Regex.Replace(Regex.Replace(rawWord, "[^\\w\\s]", ""), "\\s+", " ").Trim();
	}

	public static bool IsContextPreMatch(string preChunk, string cleanBefore)
	{
		if (string.IsNullOrEmpty(cleanBefore))
		{
			return true;
		}
		if (string.IsNullOrEmpty(preChunk))
		{
			return false;
		}
		try
		{
			string pattern = "\\b" + Regex.Escape(cleanBefore) + "\\s*[^\\w]*$";
			return Regex.IsMatch(preChunk, pattern, RegexOptions.IgnoreCase);
		}
		catch
		{
			return false;
		}
	}

	public static bool IsContextPostMatch(string postChunk, string cleanAfter)
	{
		if (string.IsNullOrEmpty(cleanAfter))
		{
			return true;
		}
		if (string.IsNullOrEmpty(postChunk))
		{
			return false;
		}
		try
		{
			string pattern = "^[^\\w]*\\s*" + Regex.Escape(cleanAfter) + "\\b";
			return Regex.IsMatch(postChunk, pattern, RegexOptions.IgnoreCase);
		}
		catch
		{
			return false;
		}
	}
}
