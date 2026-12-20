using System;
using System.Collections.Generic;
using HnaVB.Core.Calculation;
using HnaVB.Core.Common;
using HnaVB.Core.Serialization;
using HnaVB.UI.Calculation;
using HnaVB.WordEngine;
using HnaVB.WordEngine.Interop;
using Microsoft.Office.Interop.Word;

namespace HnaVB.Addin
{
	internal enum CalcAction { Auto, Expression, SumColumn, SumRow, Product, Check, Quick, Table, Cell, SumAbove, SumLeft }

	/// <summary>Nút «Tính Toán»: chọn việc theo chỗ đang đứng, mở cửa sổ, ghi kết quả vào Word trong một bước hoàn tác.</summary>
	internal static class RibbonCalc
	{
		/// <summary>Trả về lời nhắn cho người dùng, null = đã xong hoặc người dùng đóng cửa sổ.</summary>
		public static string Run(Application word, Document doc, CalcAction action, IntPtr owner)
		{
			Selection selection = word.Selection;
			SelectedExpression selected = action == CalcAction.Quick ? null : WordCalc.ReadSelection(selection);
			bool inTable = selection.Tables.Count > 0, direct = action == CalcAction.Auto;      // bấm thẳng nút lớn: được chèn ngay theo lựa chọn đã nhớ
			if (action == CalcAction.Auto)
			{
				// Trong bảng mà chỉ chọn trọn một số hay chữ của ô (không phải phép tính): người dùng muốn tính cả bảng
				action = selected != null && (!inTable || IsExpression(selected.Text)) ? CalcAction.Expression : inTable ? CalcAction.Table : CalcAction.Quick;
			}
			if (action == CalcAction.Expression || action == CalcAction.Quick)
			{
				if (action == CalcAction.Expression && selected == null)
				{
					return "Hãy bôi đen phép tính cần tính, ví dụ 17.350.000 x 8,5%, rồi bấm lại.";
				}
				return Calculate(word, doc, selection, selected, direct, owner);
			}
			Table table = WordCalc.CurrentTable(selection);
			if (table == null)
			{
				return "Hãy đặt con trỏ vào bảng cần tính rồi bấm lại.";
			}
			TableCalc calc = WordCalc.ReadTable(table);
			KeyValuePair<int, int> at = WordCalc.CurrentCell(selection, calc);
			TableTask task = action == CalcAction.SumColumn ? TableTask.SumColumn : action == CalcAction.SumRow ? TableTask.SumRow : action == CalcAction.Product ? TableTask.Product : action == CalcAction.Check ? TableTask.Check
				: action == CalcAction.SumAbove ? TableTask.SumAbove : action == CalcAction.SumLeft ? TableTask.SumLeft : action == CalcAction.Cell ? TableTask.Cell : TableTask.Auto;
			var dialog = new TableCalcDialog(calc, at.Key, at.Value, task, CalcSettings.Load(), Options());
			if (dialog.ShowFor(owner))
			{
				using (new SafeUndoScope(word, "HNA Văn bản Tính trong bảng"))
				{
					WordCalc.Apply(table, calc, dialog.Writes, dialog.Words);
				}
			}
			return null;
		}

		private static string Calculate(Application word, Document doc, Selection selection, SelectedExpression selected, bool direct, IntPtr owner)
		{
			CalcSettings settings = CalcSettings.Load();
			VndReadingOptions options = Options();
			if (selected != null && direct && CalcDialog.TryQuick(selected.Text, settings, options, out ExpressionResult quick, out string text))
			{
				using (new SafeUndoScope(word, "HNA Văn bản Tính toán"))
				{
					WordCalc.InsertResult(doc, selected, quick, text, settings.Mode == InsertMode.Replace, null);
				}
				return null;
			}
			var dialog = new CalcDialog(selected?.Text, settings, options);
			if (!dialog.ShowFor(owner) || dialog.Mode == InsertMode.Copy)
			{
				return null;
			}
			using (new SafeUndoScope(word, "HNA Văn bản Tính toán"))
			{
				if (selected != null)
				{
					WordCalc.InsertResult(doc, selected, dialog.Result, dialog.Output, dialog.Mode == InsertMode.Replace, dialog.IsEdited ? dialog.ExpressionText : null);
				}
				else
				{
					WordCalc.InsertAtCursor(doc, selection, dialog.Mode == InsertMode.Append ? dialog.ExpressionText.Split('=')[0].Trim() + " = " + dialog.Output : dialog.Output);
				}
			}
			return null;
		}

		private static bool IsExpression(string text)
		{
			ExpressionResult r = Expression.Evaluate(text);
			return r.Error == null && r.Reading.IndexOfAny(new[] { '+', '×', '÷', ' ' }) >= 0;
		}

		private static VndReadingOptions Options()
		{
			try
			{
				return new JsonProfileRepository().LoadPersonalization()?.GetVndReadingOptions() ?? new VndReadingOptions();
			}
			catch (Exception)
			{
				return new VndReadingOptions();
			}
		}
	}
}
