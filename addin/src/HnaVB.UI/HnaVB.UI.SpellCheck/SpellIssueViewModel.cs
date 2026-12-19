using System.Windows.Media;
using HnaVB.Core.SpellCheck.Models;
using HnaVB.WordEngine.SpellCheck;

namespace HnaVB.UI.SpellCheck;

public class SpellIssueViewModel
{
	public WordSpellIssueContext Context { get; set; }

	public SpellCheckIssue Issue => Context.Issue;

	public string LocationDisplay => $"Đoạn {Context.ParagraphIndex}";

	public bool IsForeignTermNote
	{
		get
		{
			if (Issue.Type == SpellCheckIssueType.Spelling)
			{
				return Issue.Severity == SpellCheckSeverity.Info;
			}
			return false;
		}
	}

	public string TagLabel
	{
		get
		{
			if (IsForeignTermNote)
			{
				return "Thuật ngữ nước ngoài";
			}
			if (Issue.Type == SpellCheckIssueType.Spelling && Issue.Severity == SpellCheckSeverity.Warning)
			{
				return "Từ lạ – cần xem lại";
			}
			return Issue.Type switch
			{
				SpellCheckIssueType.Spelling => "Lỗi chính tả", 
				SpellCheckIssueType.Capitalization => "Viết hoa", 
				SpellCheckIssueType.Abbreviation => "Viết tắt", 
				SpellCheckIssueType.Variant => "Biến thể", 
				SpellCheckIssueType.Repetition => "Lặp từ", 
				_ => "Cần xem lại", 
			};
		}
	}

	public Brush TagColor
	{
		get
		{
			if (IsForeignTermNote)
			{
				return new SolidColorBrush((Color)ColorConverter.ConvertFromString("#64748B"));
			}
			return Issue.Type switch
			{
				SpellCheckIssueType.Spelling => new SolidColorBrush((Color)ColorConverter.ConvertFromString((Issue.Severity == SpellCheckSeverity.Warning) ? "#B45309" : "#DC2626")), 
				SpellCheckIssueType.Capitalization => new SolidColorBrush((Color)ColorConverter.ConvertFromString("#D97706")), 
				SpellCheckIssueType.Abbreviation => new SolidColorBrush((Color)ColorConverter.ConvertFromString("#4F46E5")), 
				SpellCheckIssueType.Variant => new SolidColorBrush((Color)ColorConverter.ConvertFromString("#16A34A")), 
				SpellCheckIssueType.Repetition => new SolidColorBrush((Color)ColorConverter.ConvertFromString("#0891B2")), 
				_ => new SolidColorBrush((Color)ColorConverter.ConvertFromString("#475569")), 
			};
		}
	}
}
