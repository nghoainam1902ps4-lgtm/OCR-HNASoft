using System;
using HnaVB.Core.Enums;

namespace HnaVB.WordEngine
{
	public class FormattingResult
	{
		public bool Success { get; set; }

		public string Message { get; set; }

		public RulePackType RulePack { get; set; }

		public int ParagraphsProcessed { get; set; }

		public int TablesProcessed { get; set; }

		public int ComponentsFormatted { get; set; }

		public long ElapsedMilliseconds { get; set; }

		public Exception Error { get; set; }

		public bool SafeModeApplied { get; set; }

		public string HeaderStatus { get; set; }

		public string SignatureStatus { get; set; }

		public bool CanInsertTemplate { get; set; }

		public static FormattingResult NotApplied(RulePackType rulePack, string message, bool canInsertTemplate)
		{
			return new FormattingResult
			{
				Success = false,
				RulePack = rulePack,
				Message = message,
				CanInsertTemplate = canInsertTemplate
			};
		}

		public static FormattingResult Succeeded(RulePackType rulePack, int paragraphs, int tables, long elapsedMs)
		{
			return new FormattingResult
			{
				Success = true,
				RulePack = rulePack,
				ParagraphsProcessed = paragraphs,
				TablesProcessed = tables,
				ElapsedMilliseconds = elapsedMs,
				Message = $"Chuẩn hóa thành công {paragraphs} đoạn văn, {tables} bảng ({elapsedMs} ms)"
			};
		}

		public static FormattingResult Failed(Exception ex)
		{
			return new FormattingResult
			{
				Success = false,
				Error = ex,
				Message = ((ex != null) ? ex.Message : "Đã có lỗi xảy ra trong quá trình chuẩn hóa.")
			};
		}
	}
}
