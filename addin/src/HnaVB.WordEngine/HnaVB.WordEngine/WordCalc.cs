using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using HnaVB.Core.Calculation;
using HnaVB.WordEngine.Interop;
using Microsoft.Office.Interop.Word;

namespace HnaVB.WordEngine
{
	/// <summary>Phép tính người dùng đang bôi đen trong văn bản.</summary>
	public sealed class SelectedExpression
	{
		public string Text;

		/// <summary>Vị trí chữ đầu và sau chữ cuối trong tài liệu (đã bỏ khoảng trắng hai đầu).</summary>
		public int Start, End;

		/// <summary>Chữ trong vùng chọn khớp từng vị trí trong tài liệu (không có trường, chữ ẩn), nên chèn được vào giữa.</summary>
		public bool Exact;
	}

	/// <summary>Nối nút «Tính Toán» với Word: đọc bảng, ghi ô, chèn kết quả vào câu.</summary>
	public static class WordCalc
	{
		private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

		private const string Blank = " \t\r\n\a\v\f\u00a0";

		// ------------------------------------------------------------------ phép tính trong câu

		/// <summary>null: không bôi đen gì, hoặc bôi đen nhiều ô của bảng.</summary>
		public static SelectedExpression ReadSelection(Selection selection)
		{
			if (selection == null || selection.Type != WdSelectionType.wdSelectionNormal || selection.Start == selection.End)
			{
				return null;
			}
			Range range = selection.Range;
			string text = range.Text ?? "";
			int a = 0, b = text.Length;
			while (a < b && Blank.IndexOf(text[a]) >= 0) a++;
			while (b > a && Blank.IndexOf(text[b - 1]) >= 0) b--;
			string inner = text.Substring(a, b - a);
			if (inner.Length == 0 || inner.IndexOf('\a') >= 0)
			{
				return null;
			}
			bool exact = text.Length == range.End - range.Start || (text.EndsWith("\r\a", StringComparison.Ordinal) && text.Length - 1 == range.End - range.Start);      // cuối ô: hai ký tự, một vị trí
			return new SelectedExpression { Text = inner, Start = exact ? range.Start + a : range.Start, End = exact ? range.Start + b : range.End, Exact = exact };
		}

		/// <summary>Chèn kết quả vào chỗ phép tính đang bôi đen. edited: phép tính đã sửa trong cửa sổ (null = như trong văn bản).</summary>
		public static void InsertResult(Document doc, SelectedExpression at, ExpressionResult result, string output, bool replace, string edited)
		{
			int from = at.Start, to = at.End;
			string text = output;
			if (!replace)
			{
				if (edited != null)
				{
					text = edited.Trim().TrimEnd('=').TrimEnd() + " = " + output;
				}
				else if (at.Exact)
				{
					from = at.Start + Math.Min(result.Length, at.Text.Length);             // ngay sau phép tính, trước dấu chấm cuối câu
					to = result.HasEquals ? at.End : from;
					text = (result.HasEquals ? " " : " = ") + output;
				}
				else
				{
					from = to;
					text = (result.HasEquals ? " " : " = ") + output;
				}
			}
			Write(doc, from, to, text);
		}

		public static void InsertAtCursor(Document doc, Selection selection, string text)
		{
			Write(doc, selection.Start, selection.Start, text);
		}

		private static void Write(Document doc, int from, int to, string text)
		{
			object a = from, b = to;
			Range range = doc.Range(ref a, ref b);
			if (from == to)
			{
				range.InsertAfter(text);
			}
			else
			{
				range.Text = text;
			}
			object direction = WdCollapseDirection.wdCollapseEnd;
			range.Collapse(ref direction);
			range.Select();
		}

		// ------------------------------------------------------------------ đọc bảng

		/// <summary>Bảng trong cùng chứa con trỏ (bảng con nằm trong ô thì lấy bảng con); null = con trỏ không ở trong bảng.</summary>
		public static Table CurrentTable(Selection selection)
		{
			if (selection == null || selection.Tables.Count == 0)
			{
				return null;
			}
			Table table = selection.Tables[1];
			for (bool deeper = true; deeper;)
			{
				deeper = false;
				foreach (Table inner in table.Tables)
				{
					if (inner.Range.Start <= selection.Start && selection.End <= inner.Range.End)
					{
						table = inner;
						deeper = true;
						break;
					}
				}
			}
			return table;
		}

		/// <summary>Hàng và cột (trên lưới cột chung, từ 0) của ô đang đứng; (0, -1) nếu không xác định được.</summary>
		public static KeyValuePair<int, int> CurrentCell(Selection selection, TableCalc calc)
		{
			try
			{
				Cell cell = selection.Cells[1];
				CalcCell found = calc.Cells.FirstOrDefault(c => c.Row == cell.RowIndex && c.WordColumn == cell.ColumnIndex);
				if (found != null)
				{
					return new KeyValuePair<int, int>(found.Row, found.Column);
				}
			}
			catch (Exception)
			{
			}
			return new KeyValuePair<int, int>(0, -1);
		}

		public static TableCalc ReadTable(Table table)
		{
			int rows = table.Rows.Count;
			string first = Flat(table.Range.Cells[1].Range.Text);
			XDocument xml = XDocument.Parse(table.Range.WordOpenXML, LoadOptions.PreserveWhitespace);
			foreach (XElement tbl in xml.Descendants(W + "tbl"))
			{
				List<XElement> lines = Inside(tbl, "tr").ToList();
				if (lines.Count != rows)
				{
					continue;
				}
				List<CalcCell> cells = ReadCells(lines);
				if (cells.Count > 0 && (Flat(cells[0].Text) == first || xml.Descendants(W + "tbl").Count() == 1))
				{
					return new TableCalc(cells);
				}
			}
			throw new InvalidOperationException("Không đọc được cấu trúc của bảng này.");
		}

		private static string Flat(string text) => new string((text ?? "").Where(char.IsLetterOrDigit).ToArray());

		/// <summary>Các phần tử name ngay trong parent, kể cả khi nằm trong khung nội dung (sdt) hay dấu sửa.</summary>
		private static IEnumerable<XElement> Inside(XElement parent, string name)
		{
			foreach (XElement e in parent.Elements())
			{
				if (e.Name == W + name)
				{
					yield return e;
				}
				else if (e.Name == W + "sdt" || e.Name == W + "sdtContent" || e.Name == W + "customXml" || e.Name == W + "ins" || e.Name == W + "smartTag")
				{
					foreach (XElement inner in Inside(e, name))
					{
						yield return inner;
					}
				}
			}
		}

		private static List<CalcCell> ReadCells(List<XElement> lines)
		{
			var cells = new List<CalcCell>();
			var above = new Dictionary<int, CalcCell>();                         // ô gộp xuống nhiều hàng đang mở, theo cột lưới
			for (int r = 0; r < lines.Count; r++)
			{
				int column = Number(lines[r].Element(W + "trPr")?.Element(W + "gridBefore"), 0), order = 0;
				foreach (XElement tc in Inside(lines[r], "tc"))
				{
					order++;
					XElement pr = tc.Element(W + "tcPr");
					int span = Math.Max(Number(pr?.Element(W + "gridSpan"), 1), 1);
					XElement merge = pr?.Element(W + "vMerge");
					if (merge != null && (string)merge.Attribute(W + "val") != "restart" && above.TryGetValue(column, out CalcCell origin))
					{
						origin.RowSpan = r + 2 - origin.Row;
					}
					else
					{
						var cell = new CalcCell { Row = r + 1, WordColumn = order, Column = column, Span = span, Text = TextOf(tc) };
						cells.Add(cell);
						above.Remove(column);
						if (merge != null)
						{
							above[column] = cell;
						}
					}
					column += span;
				}
			}
			return cells;
		}

		private static int Number(XElement e, int none) => int.TryParse((string)e?.Attribute(W + "val"), out int v) ? v : none;

		private static string TextOf(XElement tc)
		{
			var sb = new StringBuilder();
			Collect(tc, sb);
			return sb.ToString().Trim();
		}

		private static void Collect(XElement parent, StringBuilder sb)
		{
			foreach (XElement e in parent.Elements())
			{
				if (e.Name.Namespace != W)
				{
					continue;
				}
				switch (e.Name.LocalName)
				{
				case "tbl":                                                         // bảng con: không phải chữ của ô này
				case "del":
				case "moveFrom":
				case "pPr":
				case "rPr":
				case "tcPr":
				case "instrText":
					break;
				case "t":
					sb.Append(e.Value);
					break;
				case "tab":
				case "br":
				case "cr":
					sb.Append(' ');
					break;
				case "noBreakHyphen":
					sb.Append('-');
					break;
				default:
					if (e.Name.LocalName == "p" && sb.Length > 0)
					{
						sb.Append(' ');
					}
					Collect(e, sb);
					break;
				}
			}
		}

		// ------------------------------------------------------------------ ghi bảng

		/// <summary>Ghi các ô đã chọn; words: dòng «Bằng chữ» dưới bảng (null = không ghi).</summary>
		public static void Apply(Table table, TableCalc calc, IEnumerable<CalcWrite> writes, string words)
		{
			CalcCell sample = SampleNumber(calc);
			WdParagraphAlignment? align = null;
			if (sample != null)
			{
				try
				{
					align = table.Cell(sample.Row, sample.WordColumn).Range.ParagraphFormat.Alignment;
				}
				catch (Exception)
				{
				}
			}
			var list = writes.ToList();
			foreach (CalcWrite w in list.Where(x => !x.NewRow))
			{
				WriteCell(table.Cell(w.Cell.Row, w.Cell.WordColumn), w.Result, calc.Read(w.Cell, out _) == CellKind.Empty ? align : null, false);
			}
			var fresh = list.Where(x => x.NewRow).ToList();
			if (fresh.Count > 0)
			{
				AddTotalRow(table, calc, fresh, align);                       // tổng của mọi cột chung một dòng mới
			}
			if (words != null)
			{
				WriteWords(table, words);
			}
		}

		private static CalcCell SampleNumber(TableCalc calc)
		{
			List<int> columns = calc.NumberColumns();
			return calc.DataRows().Select(r => calc.At(r, columns.DefaultIfEmpty(-1).Last())).FirstOrDefault(c => c != null && calc.Read(c, out _) == CellKind.Number);
		}

		private static void WriteCell(Cell cell, string text, WdParagraphAlignment? align, bool bold)
		{
			Range range = cell.Range;
			object unit = WdUnits.wdCharacter, count = -1;
			range.MoveEnd(ref unit, ref count);                                  // bỏ dấu cuối ô
			range.Text = text;
			if (align != null)
			{
				cell.Range.ParagraphFormat.Alignment = align.Value;
			}
			if (bold)
			{
				cell.Range.Font.Bold = 1;
			}
		}

		private static void AddTotalRow(Table table, TableCalc calc, List<CalcWrite> totals, WdParagraphAlignment? align)
		{
			int last = calc.RowCount;
			var targets = totals.Select(t => calc.At(last, t.Cell.Column)).ToList();
			object before = Type.Missing;
			table.Rows.Add(ref before);
			int row = table.Rows.Count;
			if (targets.Any(t => t == null) || row <= last)
			{
				throw new InvalidOperationException("Không thêm được dòng Tổng cộng vào bảng này.");
			}
			for (int i = 0; i < totals.Count; i++)
			{
				WriteCell(table.Cell(row, targets[i].WordColumn), totals[i].Result, align, true);
			}
			var numbers = calc.NumberColumns();
			int first = totals.Min(t => t.Cell.Column);
			CalcCell label = Enumerable.Range(0, calc.ColumnCount).Select(k => calc.At(last, k)).FirstOrDefault(c => c != null && !targets.Contains(c) && !numbers.Contains(c.Column) && calc.Read(c, out _) == CellKind.Text)
				?? Enumerable.Range(0, first).Select(k => calc.At(last, k)).LastOrDefault(c => c != null && !targets.Contains(c) && !numbers.Contains(c.Column));
			if (label != null)
			{
				WriteCell(table.Cell(row, label.WordColumn), "Tổng cộng", null, true);
			}
		}

		private static void WriteWords(Table table, string words)
		{
			Document doc = table.Range.Document;
			object a = table.Range.End, b = table.Range.End;
			Range after = doc.Range(ref a, ref b);
			Paragraph next = after.Paragraphs[1];
			string old = next.Range.Text ?? "";
			if (old.TrimStart().StartsWith("(Bằng chữ:", StringComparison.OrdinalIgnoreCase) && next.Range.Tables.Count == 0)
			{
				Range line = next.Range;
				object unit = WdUnits.wdCharacter, count = -1;
				line.MoveEnd(ref unit, ref count);
				line.Text = words;
				return;
			}
			after.InsertBefore(words + "\r");
		}
	}
}
