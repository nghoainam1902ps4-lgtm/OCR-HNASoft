#define TRACE
using System;
using System.Diagnostics;
using System.Windows.Input;
using Microsoft.Office.Interop.Word;
using HnaVB.UI.Common;

namespace HnaVB.UI.SpellCheck.ChinhtaAI;

public class ChinhtaMistakeViewModel : ViewModelBase
{
	private readonly ChinhtaMistakeItem _item;

	private readonly Func<Document> _getDocument;

	public string Wrong => _item?.wrong ?? "";

	public string Right => _item?.right ?? "";

	public string ContextBefore => _item?.pre ?? "";

	public string ContextAfter => _item?.post ?? "";

	public bool HasSuggestion => !string.IsNullOrWhiteSpace(_item?.right);

	public string Category => _item?.category ?? "spelling";

	public string Severity => _item?.severity ?? "error";

	public string Description => _item?.description ?? "";

	public string Source => _item?.source ?? "";

	public string CategoryBadge
	{
		get
		{
			string text = Category?.ToLowerInvariant();
			string text2 = Severity?.ToLowerInvariant();
			if (IsPresentationFormatting())
			{
				return "Trình bày";
			}
			if (text == "uncertain" || text == "warning" || text2 == "warning")
			{
				return "Nghi ngờ";
			}
			if (text == "formatting" || text == "tone")
			{
				return "Dấu thanh";
			}
			return "Chính tả";
		}
	}

	public string BadgeBackground
	{
		get
		{
			string text = Category?.ToLowerInvariant();
			string text2 = Severity?.ToLowerInvariant();
			if (IsPresentationFormatting())
			{
				return "#EDE9FE";
			}
			if (text == "uncertain" || text == "warning" || text2 == "warning")
			{
				return "#FEF9C3";
			}
			if (text == "formatting" || text == "tone")
			{
				return "#E0F2FE";
			}
			return "#FEE2E2";
		}
	}

	public string BadgeForeground
	{
		get
		{
			string text = Category?.ToLowerInvariant();
			string text2 = Severity?.ToLowerInvariant();
			if (IsPresentationFormatting())
			{
				return "#6D28D9";
			}
			if (text == "uncertain" || text == "warning" || text2 == "warning")
			{
				return "#854D0E";
			}
			if (text == "formatting" || text == "tone")
			{
				return "#0369A1";
			}
			return "#B91C1C";
		}
	}

	public string ContextPhrase
	{
		get
		{
			string text = ContextBefore?.Trim();
			string text2 = ContextAfter?.Trim();
			if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text2))
			{
				return text + " " + Wrong + " " + text2;
			}
			if (!string.IsNullOrEmpty(text))
			{
				return text + " " + Wrong;
			}
			if (!string.IsNullOrEmpty(text2))
			{
				return Wrong + " " + text2;
			}
			return Wrong;
		}
	}

	public string FullTooltip
	{
		get
		{
			string contextPhrase = ContextPhrase;
			string text = ((!string.IsNullOrWhiteSpace(Description)) ? Description : ((!string.IsNullOrWhiteSpace(Right)) ? ("Gợi ý: '" + Right + "'") : "Lỗi chính tả"));
			string text2 = ((!string.IsNullOrWhiteSpace(Source)) ? ("\n(Nguồn: " + Source + ")") : "");
			if (!string.IsNullOrEmpty(contextPhrase) && contextPhrase != Wrong)
			{
				return "Ngữ cảnh: \"" + contextPhrase + "\"\n" + text + text2 + "\n\n• Bấm từ đỏ để cuộn đến vị trí này trên Word\n• Bấm từ xanh để thay thế đúng ngữ cảnh";
			}
			return text + text2 + "\n\n• Bấm từ đỏ để cuộn đến vị trí này trên Word\n• Bấm từ xanh để thay thế";
		}
	}

	public ICommand NavigateCommand { get; }

	public ICommand ApplyCommand { get; }

	public ICommand AcceptCommand { get; }

	public ICommand IgnoreCommand { get; }

	public event Action<ChinhtaMistakeViewModel> RequestRemove;

	private bool IsPresentationFormatting()
	{
		if (Category?.ToLowerInvariant() != "formatting")
		{
			return false;
		}
		string text = Description ?? "";
		string text2 = Source ?? "";
		if (text.IndexOf("trình bày", StringComparison.OrdinalIgnoreCase) < 0 && text.IndexOf("lặp từ", StringComparison.OrdinalIgnoreCase) < 0 && text.IndexOf("hoa/thường", StringComparison.OrdinalIgnoreCase) < 0)
		{
			return text2.IndexOf("Trình bày", StringComparison.OrdinalIgnoreCase) >= 0;
		}
		return true;
	}

	public ChinhtaMistakeViewModel(ChinhtaMistakeItem item, Func<Document> getDocument)
	{
		_item = item;
		_getDocument = getDocument;
		NavigateCommand = new RelayCommand(Navigate);
		ApplyCommand = new RelayCommand(Apply);
		AcceptCommand = new RelayCommand(Accept);
		IgnoreCommand = new RelayCommand(Ignore);
	}

	private void Apply()
	{
		try
		{
			Document document = _getDocument?.Invoke();
			if (document != null && !string.IsNullOrWhiteSpace(_item?.right))
			{
				ChinhtaDocumentSession.ReplaceWord(document, _item.wrong, _item.right, _item.pre, _item.post);
			}
		}
		catch (Exception ex)
		{
			Trace.WriteLine("ChinhtaMistakeViewModel.Apply Error: " + ex.Message);
		}
		finally
		{
			this.RequestRemove?.Invoke(this);
		}
	}

	private void Navigate()
	{
		Document document = _getDocument?.Invoke();
		if (document != null)
		{
			ChinhtaDocumentSession.NavigateToWord(document, _item.wrong, _item.pre, _item.post);
		}
	}

	private void Accept()
	{
		try
		{
			ChinhtaAICustomDictionary.Add(_item.wrong);
			ChinhtaAICustomDictionary.Save();
			ChinhtaWorkerClient.Instance.ReloadDictionaries();
			Document document = _getDocument?.Invoke();
			if (document != null)
			{
				ChinhtaDocumentSession.IgnoreWord(document, _item.wrong, _item.pre, _item.post);
			}
		}
		catch
		{
		}
		finally
		{
			this.RequestRemove?.Invoke(this);
		}
	}

	private void Ignore()
	{
		try
		{
			Document document = _getDocument?.Invoke();
			if (document != null)
			{
				ChinhtaDocumentSession.IgnoreWord(document, _item.wrong, _item.pre, _item.post);
			}
		}
		catch
		{
		}
		finally
		{
			this.RequestRemove?.Invoke(this);
		}
	}
}
