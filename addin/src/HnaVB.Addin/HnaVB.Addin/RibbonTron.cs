using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;
using HnaVB.Core.Merge;
using HnaVB.UI.Merge;
using HnaVB.WordEngine;
using HnaVB.WordEngine.Interop;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace HnaVB.Addin
{
	/// <summary>Nút «Trộn Văn Bản»: mở cửa sổ trộn (HnaVB.UI.Merge/TronWindow.cs) với văn bản đang mở làm mẫu, và giúp soạn mẫu: chèn trường,
	/// thêm hàng mẫu vào bảng, bọc đoạn lặp. Tên cột lấy từ danh sách Excel dùng lần trước (tron.json).</summary>
	internal static class RibbonTron
	{
		public static string Open(Application word, IntPtr owner)
		{
			TronWindow.Mo(owner, new Host(word, owner));
			return null;
		}

		private sealed class Host : IWordTron
		{
			private readonly Application word;

			private Document doc;

			private readonly IntPtr owner;

			public Host(Application word, IntPtr owner)
			{
				this.word = word;
				this.owner = owner;
			}

			public bool ChonDangMo()
			{
				if (word.Documents.Count == 0)
				{
					return false;
				}
				doc = word.ActiveDocument;
				return true;
			}

			public string Ten => doc.Name;

			public string ThuMuc => doc.Path;

			public string NoiDung()
			{
				return doc.WordOpenXML;
			}

			public IntPtr CuaSo => new IntPtr(WordWindow.Hwnd(doc.Windows[1]));

			public void Mo(string tep)
			{
				word.Documents.Open(tep).Activate();
			}

			public string Chen(string tag)
			{
				return InTemplate(() => Insert(word, doc, tag));
			}

			public string ThemHangMau()
			{
				return InTemplate(() => AddRow(word, owner));
			}

			public string ThemHangMau(int bang, IntPtr cuaSo)
			{
				return InTemplate(() => SelectSample(doc, bang) ?? AddRow(word, cuaSo), false);
			}

			private string InTemplate(Func<string> work, bool toWord = true)
			{
				string name;
				try
				{
					name = doc.FullName;
				}
				catch (COMException)
				{
					return "Văn bản mẫu đã đóng. Hãy mở lại mẫu, bấm «Xong, quay lại trộn» rồi «Dùng văn bản đang mở».";
				}
				if (word.ActiveDocument.FullName != name)
				{
					doc.Activate();
				}
				string message = work();
				if (toWord)
				{
					word.Activate();          // gõ tiếp được ngay trong văn bản
				}
				return message;
			}
		}

		// ---- menu «Chèn trường» -----------------------------------------------------------------------------------------------
		/// <summary>Nội dung menu, dựng lại mỗi lần mở vì cột thay đổi theo danh sách Excel. tag của nút: «truong|…» hay «lap|…».</summary>
		public static string Menu()
		{
			List<string> columns = TronWindow.CotNho();
			int id = 0;
			string Esc(string s) => SecurityElement.Escape(s.Length > 60 ? s.Substring(0, 60) + "…" : s).Replace("&amp;", "&amp;&amp;");
			string Button(string label, string tag) => "<button id=\"btnTronDyn" + id++ + "\" label=\"" + Esc(label) + "\" tag=\"" + SecurityElement.Escape(tag) + "\" onAction=\"Ribbon_TronInsert\"/>";
			string Sub(string label, Func<string, string> text, Func<string, string> tag) =>
				"<menu id=\"mnuTronDyn" + id++ + "\" label=\"" + Esc(label) + "\">" + string.Concat(columns.Select(c => Button(text(c), tag(c)))) + "</menu>";
			var xml = new StringBuilder("<menu xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">");
			xml.Append("<button id=\"btnTronDynOpen\" label=\"" + (columns.Count == 0 ? "Chọn danh sách Excel để có tên cột…" : "Chọn danh sách Excel khác…") + "\" onAction=\"Ribbon_TronOpen\"/><menuSeparator id=\"sepTronDyn0\"/>");
			foreach (string c in columns)
			{
				xml.Append(Button(c, "truong|" + TronWindow.Truong(c)));
			}
			xml.Append("<menuSeparator id=\"sepTronDyn1\"/>");
			xml.Append(Button("Số thứ tự trong bảng", "truong|[STT]"));
			xml.Append(Button("Số dòng của bộ hồ sơ", "truong|[SỐ DÒNG]"));
			xml.Append(Button("Ngày hôm nay", "truong|[HÔM NAY]"));
			xml.Append(Button("Ngày … tháng … năm … (hôm nay)", "truong|ngày [HÔM NAY:ngày] tháng [HÔM NAY:tháng] năm [HÔM NAY:năm]"));
			if (columns.Count > 0)
			{
				xml.Append("<menuSeparator id=\"sepTronDyn2\"/>");
				xml.Append(Sub("Tổng của cột", c => c, c => "truong|" + TronWindow.Truong(c, "TỔNG: ")));
				xml.Append(Sub("Tổng của cột, bằng chữ", c => c, c => "truong|" + TronWindow.Truong(c, "TỔNG: ", ":chữ")));
				xml.Append(Sub("Lặp phần đang bôi đen theo cột", c => c, c => "lap|" + TronWindow.Truong(c, "LẶP: ")));
			}
			return xml.Append("</menu>").ToString();
		}

		/// <summary>Trả về lời nhắn cho người dùng, null = đã xong.</summary>
		public static string Insert(Application word, Document doc, string tag)
		{
			int cut = tag.IndexOf('|');
			string text = tag.Substring(cut + 1);
			Selection selection = word.Selection;
			using (new SafeUndoScope(word, "HNA Văn bản Chèn trường trộn"))
			{
				if (tag.Substring(0, cut) == "lap")
				{
					return Wrap(doc, selection, text);
				}
				Range range = selection.Range;
				bool oneCell = selection.Type == WdSelectionType.wdSelectionColumn && selection.Cells.Count == 1;      // bôi đen trọn một ô: thay chữ trong ô
				if (oneCell)
				{
					range = selection.Cells[1].Range;
					range.MoveEnd(WdUnits.wdCharacter, -1);
				}
				else if (selection.Type != WdSelectionType.wdSelectionNormal)
				{
					range.Collapse(WdCollapseDirection.wdCollapseStart);
				}
				else if ((range.Text ?? "").EndsWith("\r", StringComparison.Ordinal))
				{
					range.MoveEnd(WdUnits.wdCharacter, -1);          // giữ dấu hết đoạn
				}
				range.Text = text;
				range.Collapse(WdCollapseDirection.wdCollapseEnd);
				range.Select();
				return null;
			}
		}

		/// <summary>Bọc phần đang chọn (trọn đoạn, trọn bảng) trong [LẶP: cột] … [HẾT LẶP].</summary>
		private static string Wrap(Document doc, Selection selection, string open)
		{
			if (selection.StoryType != WdStoryType.wdMainTextStory)
			{
				return "Phần lặp chỉ đặt được trong thân văn bản.";
			}
			int start = selection.Paragraphs[1].Range.Start, end = selection.Paragraphs[selection.Paragraphs.Count].Range.End;
			foreach (Table t in selection.Tables)
			{
				start = Math.Min(start, t.Range.Start);
				end = Math.Max(end, t.Range.End);
			}
			return Mark(doc, start, end, open, "[HẾT LẶP]");
		}

		/// <summary>Đặt hai dấu thành đoạn riêng trước start và sau end.</summary>
		private static string Mark(Document doc, int start, int end, string open, string close)
		{
			bool tableFirst = doc.Range(start, start).Tables.Count > 0;
			if (tableFirst && start == 0)
			{
				return "Bảng nằm ngay đầu văn bản: hãy thêm một dòng trống phía trên bảng rồi bấm lại.";
			}
			if (end >= doc.Content.End)
			{
				doc.Content.InsertAfter("\r" + close);
			}
			else if (doc.Range(end, end).Tables.Count > 0)
			{
				doc.Range(end - 1, end - 1).InsertAfter("\r" + close);          // ngay sau là bảng: chèn ở end thì chữ rơi vào ô đầu của bảng
			}
			else
			{
				doc.Range(end, end).InsertBefore(close + "\r");
			}
			if (tableFirst)
			{
				doc.Range(start - 1, start - 1).InsertAfter("\r" + open);
			}
			else
			{
				doc.Range(start, start).InsertBefore(open + "\r");
			}
			return null;
		}

		// ---- điều kiện của bảng ----------------------------------------------------------------------------------------------
		/// <summary>Đi từ bảng ra ngoài theo một chiều tới dấu khối gần nhất đang bao bảng; null nếu không có (hoặc quá xa).</summary>
		private static Paragraph Enclosing(Table table, bool back, out string kind, out string text)
		{
			Paragraphs all = table.Range.Paragraphs;
			Paragraph p = back ? all.First.Previous() : all.Last.Next();
			for (int n = 0, depth = 0; p != null && n < 500; n++, p = back ? p.Previous() : p.Next())
			{
				string s = p.Range.Text ?? "";
				kind = s.Length > 1100 ? null : TronVanBan.LoaiKhoi(s.TrimEnd('\r', '\a', '\f'), out text);
				if (kind == null || Convert.ToBoolean((object)p.Range.Information[WdInformation.wdWithInTable]))
				{
					continue;
				}
				if ((kind == "het") != back)          // ra khỏi một khối
				{
					if (depth-- == 0)
					{
						TronVanBan.LoaiKhoi(s.TrimEnd('\r', '\f'), out text);
						return p;
					}
				}
				else
				{
					depth++;
				}
			}
			kind = text = null;
			return null;
		}

		/// <summary>Điều kiện đang bao bảng ("" = chưa có) và số bảng nằm trong đó.</summary>
		private static Paragraph CurrentFilter(Document doc, Table table, out string filter, out int shared)
		{
			shared = 0;
			Paragraph open = Enclosing(table, true, out string kind, out filter);
			if (kind != "loc")
			{
				filter = "";
				return null;
			}
			Paragraph close = Enclosing(table, false, out _, out _);
			shared = close == null ? 1 : doc.Range(open.Range.End, close.Range.Start).Tables.Count;
			return open;
		}

		/// <summary>Đổi điều kiện của bảng: đặt mới, sửa hoặc bỏ cặp [LỌC: …] … [HẾT LỌC]. open: dấu đang có, null = chưa có.</summary>
		private static string SetFilter(Document doc, Table table, Paragraph open, string filter)
		{
			string mark = TronWindow.Truong(filter, "LỌC: ");
			if (open == null)
			{
				if (table.Range.Start == 0)
				{
					table.Range.Cells[1].Select();     // bảng ngay đầu văn bản: tách ở hàng đầu thì Word thêm một đoạn trống phía trên, dấu đặt vào đó
					doc.Application.Selection.Collapse(WdCollapseDirection.wdCollapseStart);
					doc.Application.Selection.SplitTable();
					int end = doc.Tables[1].Range.End;
					doc.Range(end, end).InsertBefore("[HẾT LỌC]\r");
					doc.Range(0, 0).InsertBefore(mark);
					return null;
				}
				return Mark(doc, table.Range.Start, table.Range.End, mark, "[HẾT LỌC]");
			}
			if (filter != "")
			{
				Range r = open.Range;
				r.MoveEnd(WdUnits.wdCharacter, -1);
				r.Text = mark;
				return null;
			}
			Paragraph close = Enclosing(table, false, out _, out _);
			if (close == null)
			{
				return "Không thấy [HẾT LỌC] của bảng này. Hãy xóa tay dấu [LỌC: …] ở trên bảng.";
			}
			close.Range.Delete();
			// Word không xóa dấu hết đoạn đứng ngay trước bảng, nên xóa dấu của đoạn phía trên; phía trên là bảng thì để lại đoạn trống ngăn hai bảng
			Paragraph previous = open.Previous();
			int gap = previous != null && !Convert.ToBoolean((object)previous.Range.Information[WdInformation.wdWithInTable]) ? 1 : 0;
			doc.Range(open.Range.Start - gap, open.Range.End - 1).Delete();
			return null;
		}

		// ---- thêm hàng mẫu ----------------------------------------------------------------------------------------------------
		private static string CellText(Cell cell)
		{
			return cell.Range.Text.TrimEnd('\r', '\a').Trim();
		}

		private static List<Cell> RowCells(Table table, int row)
		{
			// Rows[i].Cells báo lỗi khi bảng có ô gộp dọc
			return table.Range.Cells.Cast<Cell>().Where(c => c.RowIndex == row && c.NestingLevel == table.NestingLevel).OrderBy(c => c.ColumnIndex).ToList();
		}

		/// <summary>Hàng mẫu: có [STT], hoặc ít nhất nửa số ô có chữ là trường lấy theo từng dòng (không tính [TỔNG: …], [HÔM NAY], [SỐ DÒNG]).</summary>
		private static bool IsSample(List<string> cells)
		{
			int filled = cells.Count(c => c != ""), fields = 0;
			foreach (string c in cells)
			{
				List<string> names = Regex.Matches(c, @"\[([^\[\]«»]{1,100})\]|«([^«»]{1,100})»").Cast<Match>().Select(m => m.Groups[1].Value + m.Groups[2].Value).ToList();
				if (names.Any(n => TronVanBan.Chuan(n) == "stt"))
				{
					return true;
				}
				if (names.Any(n => !Regex.IsMatch(TronVanBan.Chuan(n.Split(':')[0]), "^(homnay|sodong)$") && !(n.Contains(":") && TronVanBan.Chuan(n.Split(':')[0]) == "tong")))
				{
					fields++;
				}
			}
			return fields > 0 && fields * 2 >= filled;
		}

		/// <summary>Đặt con trỏ vào hàng mẫu của bảng thứ index trong Document.Tables; chưa có hàng mẫu thì vào hàng tiêu đề (hàng có chữ cuối cùng trước hàng trống đầu tiên).</summary>
		private static string SelectSample(Document doc, int index)
		{
			if (index < 1 || index > doc.Tables.Count)
			{
				return "Không tìm thấy bảng này trong mẫu.";
			}
			Table table = doc.Tables[index];
			List<List<Cell>> rows = table.Range.Cells.Cast<Cell>().Where(c => c.NestingLevel == table.NestingLevel).GroupBy(c => c.RowIndex).OrderBy(g => g.Key).Select(g => g.ToList()).ToList();
			List<List<string>> texts = rows.Select(r => r.Select(CellText).ToList()).ToList();
			int row = texts.FindIndex(IsSample);
			if (row < 0)
			{
				row = Math.Max(0, texts.FindIndex(r => r.All(c => c == "")) - 1);
			}
			rows[row][0].Select();
			doc.Application.Selection.Collapse(WdCollapseDirection.wdCollapseStart);
			return null;
		}

		/// <summary>Con trỏ ở hàng tiêu đề (hoặc hàng trống, hàng mẫu ngay dưới): hỏi cột Excel cho từng ô rồi ghi vào hàng mẫu. Đã có hàng mẫu thì sửa
		/// hàng đó, hàng dưới đang trống thì điền vào đó, không thì thêm hàng mới. Bảng chưa có tiêu đề: ghi luôn tên cột làm tiêu đề.
		/// Trả về "" khi người dùng thôi.</summary>
		public static string AddRow(Application word, IntPtr owner)
		{
			Selection selection = word.Selection;
			Table table = WordCalc.CurrentTable(selection);
			if (table == null)
			{
				return "Hãy đặt con trỏ vào hàng tiêu đề của bảng rồi bấm lại.";
			}
			// tìm hàng theo vị trí: con trỏ ở dấu cuối hàng thì selection.Cells[1] báo lỗi, còn Information[số hàng] cộng cả hàng của bảng nằm sát trên
			int at = selection.Start;
			int row = table.Range.Cells.Cast<Cell>().Where(c => c.NestingLevel == table.NestingLevel).TakeWhile(c => c.Range.Start <= at).Last().RowIndex;
			List<string> Texts(int r) => r < 1 ? new List<string>() : RowCells(table, r).Select(CellText).ToList();
			bool Blank(List<string> r) => r.All(c => c == "");
			List<string> heads = Texts(row), above = Texts(row - 1);
			if (IsSample(heads) || Blank(heads) && !Blank(above) && !IsSample(above))
			{
				row--;                                  // con trỏ đang ở chính hàng mẫu
				heads = above;
			}
			List<string> below = Texts(row + 1);
			bool insert = below.Count == 0 || !Blank(below) && !IsSample(below);
			Document doc = table.Range.Document;
			Paragraph open = null;
			string filter = null;                       // null: bảng lồng, bảng ở đầu trang, hộp chữ… không đặt được dấu khối
			int shared = 0;
			if (table.NestingLevel == 1 && table.Range.StoryType == WdStoryType.wdMainTextStory)
			{
				open = CurrentFilter(doc, table, out filter, out shared);
			}
			List<string> chosen = HangMauWindow.Hoi(owner, heads, insert ? null : below, ref filter, shared, out bool otherList);
			if (otherList)
			{
				Open(word, owner);
				return "";
			}
			if (chosen == null)
			{
				return "";
			}
			using (new SafeUndoScope(word, "HNA Văn bản Hàng mẫu"))
			{
				List<Cell> head = RowCells(table, row);
				if (insert)
				{
					head[0].Select();
					word.Selection.InsertRowsBelow(1);
				}
				List<Cell> cells = RowCells(table, row + 1);
				if (insert)
				{
					foreach (Cell c in cells)
					{
						c.Range.Font.Bold = 0;
						c.Shading.BackgroundPatternColor = WdColor.wdColorAutomatic;
					}
					try
					{
						word.Selection.Rows.HeadingFormat = 0;
					}
					catch (COMException)
					{
						// bảng có ô gộp dọc: Word không cho đọc từng hàng, hàng mới cũng không nhận «lặp tiêu đề»
					}
				}
				for (int i = 0; i < Math.Min(cells.Count, chosen.Count); i++)
				{
					if (chosen[i] == null)
					{
						continue;
					}
					cells[i].Range.Text = chosen[i];
					if (row > 0 && Blank(heads) && i < head.Count && chosen[i] != "")
					{
						head[i].Range.Text = chosen[i].Substring(1, chosen[i].Length - 2);
					}
				}
				if (filter != null)
				{
					return SetFilter(doc, table, open, filter);
				}
			}
			return null;
		}
	}
}
