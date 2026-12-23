using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace HnaVB.Core.Calculation
{
	/// <summary>Một ô của bảng Word. Row, WordColumn: số thứ tự để gọi Table.Cell; Column, Span: vị trí trên lưới cột chung của bảng (từ 0).</summary>
	public sealed class CalcCell
	{
		public int Row, WordColumn, Column, Span = 1, RowSpan = 1;

		public string Text = "";
	}

	public enum CellKind { Empty, Number, Text, Unreadable }

	/// <summary>Một ô sẽ được ghi kết quả.</summary>
	public sealed class CalcWrite
	{
		public CalcCell Cell;

		/// <summary>Cách tính, để hiện cho người dùng: «Dòng 1: 2 × 3.500.000».</summary>
		public string How;

		public decimal Exact;

		/// <summary>Số chữ số lẻ đã làm tròn tới (xem VnNumber.Round).</summary>
		public int? Places;

		/// <summary>Kết quả đã làm tròn, viết kiểu Việt Nam.</summary>
		public string Result;

		public decimal Value;

		/// <summary>Ô đang có số khác (hoặc chữ): không tự ghi đè.</summary>
		public bool Conflict;

		public bool AlreadyRight;

		/// <summary>Kết quả viết thành phần trăm («95,5%»).</summary>
		public bool Percent;

		/// <summary>Kết quả là phần trăm, dù ô có ghi dấu «%» («95,5%») hay chỉ ghi số («95,5»).</summary>
		public bool Ratio;

		/// <summary>Dòng tổng cộng phải thêm mới vào cuối bảng.</summary>
		public bool NewRow;

		/// <summary>Ô của cột phần trăm khi tính theo cột: hiện ra nhưng không tích sẵn.</summary>
		public bool Optional;
	}

	/// <summary>Kết quả tính của cả bảng: các ô sẽ ghi, lỗi làm dừng tính, lời nhắc.</summary>
	public sealed class CalcPlan
	{
		public readonly List<CalcWrite> Writes = new List<CalcWrite>();

		public readonly List<string> Errors = new List<string>(), Notes = new List<string>();

		/// <summary>Tổng cuối cùng, để ghi «Bằng chữ».</summary>
		public CalcWrite Total;
	}

	/// <summary>Tính một ô, tính theo hàng, tính theo cột trên bảng đã đọc ra. Không đụng tới Word nên kiểm thử riêng được.</summary>
	public sealed class TableCalc
	{
		// «Tổng» chỉ nhận theo danh sách cho phép («Tổng», «Tổng số», «Tổng I», «Tổng (1+2)», «Tổng nhóm 1», «Tổng cộng…», «Tổng thanh toán», «Tổng chung»), không loại trừ từng tên: nhận nhầm «Tổng dư nợ» thì âm thầm bỏ một dòng số liệu khỏi tổng và ghi đè nó, còn sót một nhãn lạ thì người dùng thấy ngay vì bảng báo «chưa có dòng tổng»
		private static readonly Regex TotalText = new Regex(@"^(tổng\s+cộng\b|tổng(\s+số)?(\s+tiền|\s+giá\s+trị)?\s+thanh\s+toán\b|tổng\s+(chung|toàn\s+bộ)\b|tổng(\s+số)?(\s+tiền)?(\s+(nhóm|phần|mục|chương))?\s*((?-i:[IVX]+|[A-Z])\s*)?($|[^\p{L}\s])|cộng\s*(:|$|\(|\d|[IVX]+\b|tổng\b|dồn\b|trang\b|nhóm\b|phần\b|mục\b|chương\b|cả\b|chung\b))", RegexOptions.IgnoreCase);

		private static readonly Regex IndexCell = new Regex(@"^\(?\s*(\d{1,2}|[A-Za-z]{1,2})\s*\)?$|^\(?\s*\d{1,2}\s*\)?\s*=.*$");

		private static readonly Regex Roman = new Regex(@"^(?=.)[IVX]+\.?$");

		private static readonly Regex RatioName = new Regex(@"^(tỷ|tỉ) (lệ|trọng)\b|^cơ cấu\b", RegexOptions.IgnoreCase);

		private static readonly Regex ShareName = new Regex(@"tỷ trọng|tỉ trọng|cơ cấu", RegexOptions.IgnoreCase);

		/// <summary>Dấu «%» trên tiêu đề là đơn vị của cột («Tỷ lệ (%)», «Lãi suất (%/năm)», «% hoàn thành»), không phải mức ghi kèm tên cột («Thuế GTGT (10%)», «Chiết khấu 5%»).</summary>
		private static readonly Regex PercentUnit = new Regex(@"(?<!\d\s*)%");

		private static readonly Regex PriceName = new Regex(@"đơn giá|^giá\b|định mức|mức (chi|thu|phí)|lãi suất|hệ số", RegexOptions.IgnoreCase);

		private static readonly Regex NameRef = new Regex(@"\[([^\[\]]*)\]");

		private static readonly Regex Currency = new Regex(@"\s*(vnđ|vnd|đồng|đ|₫)\.?$", RegexOptions.IgnoreCase);

		private readonly Dictionary<long, CalcCell> at = new Dictionary<long, CalcCell>();

		public readonly List<CalcCell> Cells;

		public readonly int RowCount, ColumnCount;

		/// <summary>Số dòng tiêu đề ở đầu bảng (kể cả dòng đánh số cột (1) (2) (3)).</summary>
		public readonly int HeaderRows;

		public readonly string[] Headers;

		/// <summary>Cách hiểu số viết mập mờ «1,234» trong bảng này: true = hàng nghìn.</summary>
		public bool CommaIsThousand { get; set; }

		/// <summary>Ô đầu tiên viết mập mờ mà cả bảng không có số nào cho biết kiểu viết; null = không có.</summary>
		public CalcCell Unclear { get; private set; }

		/// <summary>Cột nào người dùng đã chọn: true = ghi «95%», false = chỉ ghi «95».</summary>
		public readonly Dictionary<int, bool> PercentSign = new Dictionary<int, bool>();

		/// <summary>Cột không cho biết có cần dấu «%» hay không thì bỏ dấu.</summary>
		public bool NoSign { get; set; }

		public TableCalc(IEnumerable<CalcCell> cells)
		{
			Cells = cells.ToList();
			RowCount = Cells.Count == 0 ? 0 : Cells.Max(c => c.Row + c.RowSpan - 1);
			ColumnCount = Cells.Count == 0 ? 0 : Cells.Max(c => c.Column + c.Span);
			foreach (CalcCell c in Cells)
			{
				for (int row = c.Row; row < c.Row + c.RowSpan; row++)
				{
					for (int k = c.Column; k < c.Column + c.Span; k++)
					{
						at[Key(row, k)] = c;                          // ô gộp nhiều hàng: hàng nào cũng thấy ô đó
					}
				}
			}
			LearnStyle();
			HeaderRows = CountHeaderRows();
			Headers = Enumerable.Range(0, ColumnCount).Select(HeaderOf).ToArray();
		}

		private static long Key(int row, int column) => ((long)row << 20) + column;

		public CalcCell At(int row, int column) => at.TryGetValue(Key(row, column), out CalcCell c) ? c : null;

		// ------------------------------------------------------------------ đọc ô

		private static string Clean(string text) => Regex.Replace((text ?? "").Normalize(NormalizationForm.FormC).Replace('\u00a0', ' ').Replace('\u202f', ' '), @"\s+", " ").Trim();

		public CellKind Read(CalcCell cell, out ReadNumber number)
		{
			number = default;
			string s = Clean(cell?.Text);
			if (s.Length == 0 || Regex.IsMatch(s, @"^[-–—.…/]+$"))
			{
				return CellKind.Empty;
			}
			string bare = Currency.Replace(s, "").Trim();
			bool negative = false;
			Match inside = Regex.Match(bare, @"^\(\s*([\d.,  ]+)\s*\)$");
			if (inside.Success)
			{
				bare = inside.Groups[1].Value;                          // (1.200.000): số âm như cách ghi kế toán
				negative = true;
			}
			else if (Regex.IsMatch(bare, @"^[-−–]\s*\d"))
			{
				bare = bare.Substring(1).Trim();
				negative = true;
			}
			decimal scale = 1m;
			if (bare.EndsWith("%", StringComparison.Ordinal))
			{
				bare = bare.Substring(0, bare.Length - 1).Trim();
				scale = 100m;
			}
			if (!VnNumber.TryRead(bare, out number))
			{
				return s.Any(char.IsDigit) ? CellKind.Unreadable : CellKind.Text;
			}
			if (number.Other != null && CommaIsThousand)
			{
				number.Value = number.Other.Value;
				number.Places = 0;
			}
			number.Value = (negative ? -number.Value : number.Value) / scale;
			number.Places += scale == 100m ? 2 : 0;
			return CellKind.Number;
		}

		private bool IsNumber(CalcCell cell) => Read(cell, out _) == CellKind.Number;

		private void LearnStyle()
		{
			int style = 0;
			CalcCell unclear = null;
			foreach (CalcCell c in Cells)
			{
				if (Read(c, out ReadNumber n) != CellKind.Number)
				{
					continue;
				}
				if (n.Other != null)
				{
					unclear = unclear ?? c;
				}
				else if (style == 0)
				{
					style = n.Style;
				}
			}
			CommaIsThousand = style < 0;
			Unclear = style == 0 ? unclear : null;
		}

		// ------------------------------------------------------------------ cấu trúc bảng

		private IEnumerable<CalcCell> Row(int row) => Cells.Where(c => c.Row == row).OrderBy(c => c.Column);

		/// <summary>Dòng đánh số cột dưới tiêu đề: «(1) (2) (3)», «A B 1 2 3=1x2».</summary>
		private static bool IsIndexRow(List<CalcCell> filled)
		{
			var texts = filled.Select(c => Clean(c.Text)).ToList();
			if (texts.Count < 2 || !texts.All(t => IndexCell.IsMatch(t)))
			{
				return false;
			}
			var numbers = texts.Select(t => Regex.Match(t, @"\d+").Value).Where(t => t.Length > 0).ToList();
			bool inOrder = numbers.SequenceEqual(Enumerable.Range(1, numbers.Count).Select(i => i.ToString()));
			return texts.Any(t => t[0] == '(' || t.Contains("=")) || (inOrder && texts.Count > 2);
		}

		/// <summary>Dòng tiêu đề theo năm: «Chỉ tiêu | 2025 | 2026».</summary>
		private bool IsYearRow(List<CalcCell> filled)
		{
			var numbers = filled.Where(IsNumber).ToList();
			return numbers.Count < filled.Count && numbers.All(c => Regex.IsMatch(Clean(c.Text), "^(19|20)\\d\\d$"));
		}

		/// <summary>Dòng 2 ghi năm chỉ là tiêu đề khi không mở đầu bằng tên dòng («| 2024 | 2025 | +/-»), hoặc các năm nằm dưới ô tiêu đề gộp; «Lương | 2000» dưới «Nội dung | Số tiền» là số liệu.</summary>
		private bool IsSecondYearRow(List<CalcCell> filled) => IsYearRow(filled) && (IsNumber(filled[0]) || filled.Where(IsNumber).All(c => !(At(1, c.Column) is CalcCell up) || up.Span > 1));

		/// <summary>Dòng 1 lấy số làm tên cột: «Kỳ hạn (tháng) | 6 | 12», «Nhóm nợ | 1 | 2 | 3». Chỉ nhận từ hai số nguyên ngắn trở lên: «Dư nợ gốc | 500.000.000» ở bảng không có tiêu đề là số liệu.</summary>
		private bool IsNumberedHeader(List<CalcCell> filled)
		{
			var numbers = filled.Where(IsNumber).ToList();
			return RowCount > 1 && !IsNumber(filled[0]) && numbers.Count > 1 && numbers.All(c => Regex.IsMatch(Clean(c.Text), @"^\d{1,4}$"));
		}

		private int CountHeaderRows()
		{
			int row = 1;
			for (; row <= RowCount; row++)
			{
				List<CalcCell> filled = Row(row).Where(c => Clean(c.Text).Length > 0).ToList();
				if (filled.Any(IsNumber) && !IsIndexRow(filled) && !(row == 1 ? IsYearRow(filled) || IsNumberedHeader(filled) : row == 2 && IsSecondYearRow(filled)))
				{
					break;
				}
			}
			return row > RowCount ? Math.Min(1, RowCount) : row - 1;
		}

		private string HeaderOf(int column)
		{
			string label = "";
			for (int row = 1; row <= HeaderRows; row++)
			{
				CalcCell c = At(row, column);
				string text = Clean(c?.Text);
				if (text.Length > 0 && !IsIndexRow(Row(row).Where(x => Clean(x.Text).Length > 0).ToList()))
				{
					label = text;
				}
			}
			return label.Length > 0 ? label : "Cột " + (column + 1);
		}

		/// <summary>Dòng «Tổng cộng», «Cộng»…: ô chữ đầu tiên của dòng bắt đầu bằng các chữ đó.</summary>
		public bool IsTotalRow(int row)
		{
			CalcCell first = Row(row).FirstOrDefault(c => Read(c, out _) is CellKind.Text or CellKind.Unreadable);       // «Cộng nhóm 1» có chữ số
			return row > HeaderRows && first != null && TotalText.IsMatch(Clean(first.Text).TrimStart('*', '-', '+', ' '));
		}

		public IEnumerable<int> DataRows() => Enumerable.Range(HeaderRows + 1, Math.Max(RowCount - HeaderRows, 0)).Where(r => !IsTotalRow(r) && Row(r).Any(c => Clean(c.Text).Length > 0));

		public int? LastTotalRow()
		{
			for (int row = RowCount; row > HeaderRows; row--)
			{
				if (IsTotalRow(row))
				{
					return row;
				}
			}
			return null;
		}

		/// <summary>Các cột có thể tính: phần lớn ô có chữ ở các dòng số liệu là số; bỏ cột số thứ tự.</summary>
		public List<int> NumberColumns()
		{
			var rows = DataRows().ToList();
			return Enumerable.Range(0, ColumnCount).Where(k =>
			{
				var cells = rows.Select(r => At(r, k)).Where(c => c != null && c.Span == 1).ToList();
				var kinds = cells.Select(c => Read(c, out _)).Where(x => x != CellKind.Empty).ToList();
				return kinds.Count > 0 && kinds.Count(x => x == CellKind.Number) * 2 > kinds.Count && !IsOrderColumn(k, cells);
			}).ToList();
		}

		private bool IsOrderColumn(int column, List<CalcCell> cells)
		{
			if (Regex.IsMatch(Headers[column], @"^(stt|tt|số tt|số thứ tự)\b", RegexOptions.IgnoreCase))
			{
				return true;
			}
			var numbers = new List<decimal>();
			foreach (CalcCell c in cells)
			{
				if (Read(c, out ReadNumber n) == CellKind.Number)
				{
					numbers.Add(n.Value);
				}
			}
			return column == 0 && numbers.Count > 2 && numbers.Select((v, i) => v == numbers[0] + i).All(x => x);
		}

		/// <summary>Các cột có thể nhận kết quả: cột số, hoặc cột còn trống ở các dòng số liệu.</summary>
		public List<int> TargetColumns()
		{
			var numbers = NumberColumns();
			var rows = DataRows().ToList();
			return Enumerable.Range(0, ColumnCount).Where(k => numbers.Contains(k)
				|| (rows.Select(r => At(r, k)).Where(c => c != null).All(c => c.Span == 1 && Read(c, out _) == CellKind.Empty) && rows.Any(r => At(r, k) != null))).ToList();
		}

		/// <summary>Đoán phép nhân cột theo tên cột, không có thì theo số đang ghi: (cột kết quả, cột nhân, cột nhân), null nếu không đoán được.</summary>
		public int[] GuessProduct()
		{
			var numbers = NumberColumns();
			var targets = TargetColumns();
			Func<string, IEnumerable<int>, int> find = (pattern, columns) => columns.Where(k => Regex.IsMatch(Headers[k], pattern, RegexOptions.IgnoreCase)).DefaultIfEmpty(-1).First();
			int price = find(@"đơn giá|^giá\b|định mức|mức (chi|thu|phí)", numbers), count = find(@"số lượng|^sl\b|khối lượng|số (giờ|ngày|người|tháng|buổi|công)", numbers);
			int amount = find(@"thành tiền|số tiền|giá trị", targets.Where(k => k != price && k != count));
			if (price >= 0 && count >= 0 && amount >= 0)
			{
				return new[] { amount, count, price };
			}
			var rows = DataRows().ToList();
			foreach (int c in numbers)
			{
				foreach (int a in numbers.Where(k => k != c))
				{
					foreach (int b in numbers.Where(k => k > a && k != c))
					{
						int right = 0, all = 0;
						foreach (int r in rows)
						{
							if (Read(At(r, a), out ReadNumber x) == CellKind.Number && Read(At(r, b), out ReadNumber y) == CellKind.Number && Read(At(r, c), out ReadNumber z) == CellKind.Number)
							{
								all++;
								right += Same(z, x.Value * y.Value) ? 1 : 0;
							}
						}
						if (all > 1 && right * 2 > all)
						{
							return new[] { c, a, b };
						}
					}
				}
			}
			return null;
		}

		// ------------------------------------------------------------------ tính

		/// <summary>Số đang ghi đúng bằng kết quả, tính tới chữ số lẻ cuối đã viết.</summary>
		private static bool Same(ReadNumber written, decimal exact) => written.Value == exact || VnNumber.Round(exact, written.Places) == written.Value;

		private CalcWrite Put(CalcPlan plan, CalcCell cell, string how, decimal exact, int? places, bool automatic, bool product = false, bool percent = false)
		{
			var write = new CalcWrite { Cell = cell, How = how, Exact = exact, Places = automatic ? (percent ? 2 : VnNumber.DefaultPlaces(exact, product)) : places, Percent = percent, Ratio = percent };
			if (percent && cell != null && !WritesSign(cell.Column))
			{
				write.Percent = percent = false;                        // chỉ ghi 95,5
				write.Exact = exact *= 100m;
				write.Value = CalcText.RoundPercent(exact, write.Places);
			}
			else
			{
				write.Value = percent ? CalcText.RoundPercent(exact * 100m, write.Places) / 100m : VnNumber.Round(exact, write.Places);
			}
			write.Result = percent ? VnNumber.Format(write.Value * 100m) + "%" : VnNumber.Format(write.Value);
			CellKind kind = Read(cell, out ReadNumber old);
			write.AlreadyRight = kind == CellKind.Number && (Same(old, exact) || old.Value == write.Value);
			write.Conflict = kind != CellKind.Empty && !write.AlreadyRight;
			plan.Writes.Add(write);
			return write;
		}

		private static bool HasSign(CalcCell cell) => Clean(cell?.Text).EndsWith("%", StringComparison.Ordinal);

		/// <summary>Cột này có cần dấu «%» sau số không: ô khác trong cột đã ghi dấu thì cần, tiêu đề (kể cả tiêu đề gộp phía trên) đã có dấu thì không; null = không cho biết.</summary>
		public bool? SignOf(int column)
		{
			if (Enumerable.Range(HeaderRows + 1, Math.Max(RowCount - HeaderRows, 0)).Any(r => HasSign(At(r, column))))
			{
				return true;
			}
			return Enumerable.Range(1, HeaderRows).Any(r => PercentUnit.IsMatch(Clean(At(r, column)?.Text))) ? false : (bool?)null;
		}

		private bool WritesSign(int column) => PercentSign.TryGetValue(column, out bool chosen) ? chosen : SignOf(column) ?? !NoSign;

		/// <summary>Ô này ghi phần trăm: có dấu «%» trong ô hoặc tiêu đề cột ghi đơn vị «%».</summary>
		public bool IsPercent(int row, int column) => HasSign(At(row, column)) || PercentUnit.IsMatch(Headers[column]);

		/// <summary>Cột phần trăm: tiêu đề ghi đơn vị «%» hoặc là «Tỷ lệ», «Tỷ trọng», «Cơ cấu», hoặc có ô ghi dấu «%».</summary>
		public bool IsRatioColumn(int column) => PercentUnit.IsMatch(Headers[column]) || RatioName.IsMatch(Headers[column]) || DataRows().Any(r => HasSign(At(r, column)));

		/// <summary>Tên hàng để chọn khi tính theo cột: chữ đầu tiên của hàng («Thu nhập»), bỏ số thứ tự.</summary>
		public string RowLabel(int row)
		{
			CalcCell c = Row(row).FirstOrDefault(x => Read(x, out _) == CellKind.Text && !Roman.IsMatch(Clean(x.Text)) && !IndexCell.IsMatch(Clean(x.Text)));
			return c == null ? "Hàng " + row : Short(Clean(c.Text));
		}

		public string RowName(int row)
		{
			int order = DataRows().ToList().IndexOf(row);
			return order >= 0 ? "Dòng " + (order + 1) : IsTotalRow(row) ? "Dòng tổng" : "Hàng " + row;
		}

		/// <summary>only: chỉ tính hàng này (kể cả dòng tổng); null = mọi dòng số liệu.</summary>
		private IEnumerable<int> Rows(int? only) => only is int row ? new[] { row } : DataRows();

		private bool TryGet(CalcPlan plan, int row, int column, bool required, out decimal value)
		{
			value = 0m;
			CalcCell c = At(row, column);
			switch (Read(c, out ReadNumber n))
			{
			case CellKind.Number:
				value = n.Value;
				return true;
			case CellKind.Unreadable:
				plan.Errors.Add(RowName(row) + ", cột «" + Headers[column] + "» không đọc được: «" + Clean(c.Text) + "».");
				return false;
			case CellKind.Text when required:
				plan.Notes.Add(RowName(row) + ", cột «" + Headers[column] + "» là chữ «" + Short(Clean(c.Text)) + "», không tính.");
				return false;
			default:
				return false;
			}
		}

		private static string Short(string s) => s.Length <= 30 ? s : s.Substring(0, 28) + "…";

		/// <summary>Các ô sẽ thật sự được ghi, để dòng tổng khớp với số nằm trong bảng sau khi ghi. chosen = null: mọi ô trừ ô đang có số khác.</summary>
		private Dictionary<CalcCell, decimal> Chosen(CalcPlan plan, Func<CalcWrite, bool> chosen)
		{
			return plan.Writes.Where(w => !w.AlreadyRight && (chosen?.Invoke(w) ?? !w.Conflict || (w.Conflict && !IsNumber(w.Cell)))).ToDictionary(w => w.Cell, w => w.Value);
		}

		/// <summary>Cột kết quả = cột a × cột b cho mọi dòng số liệu; withTotal: cộng luôn vào dòng tổng cuối bảng.</summary>
		public CalcPlan Multiply(int target, int a, int b, bool withTotal, int? places, bool automatic, Func<CalcWrite, bool> chosen = null)
		{
			var plan = new CalcPlan();
			foreach (int row in DataRows())
			{
				bool okA = TryGet(plan, row, a, true, out decimal x), okB = TryGet(plan, row, b, true, out decimal y);
				CalcCell cell = At(row, target);
				if (okA && okB && cell != null && cell.Row == row)
				{
					Put(plan, cell, RowName(row) + ": " + Show(row, a, true) + " × " + Show(row, b, true), Rate(row, a, x) * Rate(row, b, y), places, automatic, true);
				}
			}
			if (plan.Errors.Count == 0 && plan.Writes.Count == 0)
			{
				plan.Errors.Add("Không có dòng nào đủ hai số để nhân.");
			}
			if (withTotal && plan.Errors.Count == 0)
			{
				AddTotal(plan, target, LastTotalRow(), places, automatic, Chosen(plan, chosen));
			}
			return plan;
		}

		/// <summary>Số ở cột «Lãi suất (%)» ghi 7,5 không kèm dấu «%»: khi nhân, chia phải hiểu là 7,5%.</summary>
		private decimal Rate(int row, int column, decimal value) => PercentUnit.IsMatch(Headers[column]) && !HasSign(At(row, column)) ? value / 100m : value;

		private string Show(int row, int column, bool rate = false)
		{
			Read(At(row, column), out ReadNumber n);
			if (rate && Rate(row, column, 1m) != 1m)
			{
				return VnNumber.Format(n.Value) + "%";
			}
			return Clean(At(row, column).Text).EndsWith("%", StringComparison.Ordinal) ? VnNumber.Format(n.Value * 100m) + "%" : VnNumber.Format(n.Value);
		}

		/// <summary>Cột kết quả = tổng các cột sources trên từng dòng.</summary>
		public CalcPlan SumRows(int target, IList<int> sources, bool withTotal, int? places, bool automatic, Func<CalcWrite, bool> chosen = null, int? only = null)
		{
			var plan = new CalcPlan();
			foreach (int row in Rows(only))
			{
				CalcCell cell = At(row, target);
				var parts = new List<string>();
				decimal sum = 0m;
				bool percent = true;
				foreach (int k in sources.Where(k => k != target))
				{
					if (TryGet(plan, row, k, false, out decimal v))
					{
						sum += v;
						parts.Add(Show(row, k));
						percent &= HasSign(At(row, k));
					}
				}
				if (cell != null && cell.Row == row && parts.Count > 0)
				{
					Put(plan, cell, RowName(row) + ": " + string.Join(" + ", parts), sum, places, automatic, false, percent);
				}
			}
			if (plan.Errors.Count == 0 && plan.Writes.Count == 0)
			{
				plan.Errors.Add("Không có dòng nào có số để cộng.");
			}
			if (withTotal && plan.Errors.Count == 0)
			{
				AddTotal(plan, target, LastTotalRow(), places, automatic, Chosen(plan, chosen));
			}
			return plan;
		}

		// ------------------------------------------------------------------ theo hàng, theo cột

		private static bool Divides(char op) => op == '/' || op == '%' || op == 't';

		private static decimal Apply(char op, decimal x, decimal y) => op == '+' ? x + y : op == '-' ? x - y : op == '*' ? x * y : op == 't' ? (x - y) / y : x / y;

		private static string Sign(char op) => op == '+' ? " + " : op == '-' ? " − " : op == '*' ? " × " : " ÷ ";

		/// <summary>Theo hàng: cột target = cột a (op) cột b ở mọi dòng số liệu. withTotal: cả dòng tổng; cộng, trừ, nhân thì cộng cột kết quả, chia và phần trăm thì tính lại từ số của dòng tổng.</summary>
		public CalcPlan EachRow(int target, int a, char op, int b, bool withTotal, int? places, bool automatic, Func<CalcWrite, bool> chosen = null)
		{
			if (op == '*')
			{
				return Multiply(target, a, b, withTotal, places, automatic, chosen);
			}
			CalcPlan plan = TwoColumns(target, a, op, b, places, automatic);
			if (!withTotal || plan.Errors.Count > 0)
			{
				return plan;
			}
			if (!Divides(op))
			{
				AddTotal(plan, target, LastTotalRow(), places, automatic, Chosen(plan, chosen));
				return plan;
			}
			int? total = LastTotalRow();
			CalcCell cell = total == null ? null : At(total.Value, target);
			if (cell == null || cell.Row != total || !TotalOf(a, total.Value, out decimal x) || !TotalOf(b, total.Value, out decimal y))
			{
				return plan;
			}
			if (y == 0m)
			{
				plan.Notes.Add("Dòng tổng: cột «" + Headers[b] + "» bằng 0, không chia được.");
				return plan;
			}
			int row = total.Value;
			string how = op == 't' ? "(" + VnNumber.Format(x) + " − " + VnNumber.Format(y) + ") ÷ " + VnNumber.Format(y) : VnNumber.Format(x) + " ÷ " + VnNumber.Format(y);
			Put(plan, cell, RowName(row) + ": " + how, Apply(op, Rate(row, a, x), Rate(row, b, y)), places, automatic, true, op != '/');
			return plan;
		}

		/// <summary>Số của cột ở dòng tổng: số đang ghi, chưa ghi thì cộng cả cột.</summary>
		private bool TotalOf(int column, int totalRow, out decimal value)
		{
			value = 0m;
			if (Read(At(totalRow, column), out ReadNumber n) == CellKind.Number)
			{
				value = n.Value;
				return true;
			}
			CalcPlan sum = SumColumn(column, totalRow, null, true);
			if (sum.Errors.Count > 0 || sum.Total == null)
			{
				return false;
			}
			value = sum.Total.Exact;
			return true;
		}

		/// <summary>Theo cột: hàng target = hàng a (op) hàng b ở từng cột columns. Cột phần trăm hiện ra nhưng không tích sẵn.</summary>
		public CalcPlan EachColumn(int target, int a, char op, int b, IList<int> columns, int? places, bool automatic)
		{
			var plan = new CalcPlan();
			if (target == a || target == b)
			{
				plan.Errors.Add("Hàng kết quả phải khác hai hàng đem tính.");
				return plan;
			}
			foreach (int k in columns)
			{
				CalcCell cell = At(target, k);
				if (cell == null || cell.Row != target || cell.Span > 1 || At(a, k)?.Span > 1 || At(b, k)?.Span > 1)
				{
					continue;
				}
				bool okA = TryGet(plan, a, k, true, out decimal x), okB = TryGet(plan, b, k, true, out decimal y);
				if (!okA || !okB)
				{
					continue;
				}
				if (Divides(op) && y == 0m)
				{
					plan.Notes.Add("Cột «" + Headers[k] + "»: hàng «" + RowLabel(b) + "» bằng 0, không chia được.");
					continue;
				}
				bool sum = op == '+' || op == '-';
				string how = op == 't' ? "(" + Show(a, k) + " − " + Show(b, k) + ") ÷ " + Show(b, k) : Show(a, k, !sum) + Sign(op) + Show(b, k, !sum);
				CalcWrite w = Put(plan, cell, "Cột «" + Headers[k] + "»: " + how, Apply(op, sum ? x : Rate(a, k, x), sum ? y : Rate(b, k, y)), places, automatic, !sum,
					op == '%' || op == 't' || (sum && HasSign(At(a, k)) && HasSign(At(b, k))));
				w.Optional = IsRatioColumn(k);
			}
			if (plan.Errors.Count == 0 && plan.Writes.Count == 0)
			{
				plan.Errors.Add("Không có cột nào có đủ hai số để tính.");
			}
			return plan;
		}

		/// <summary>Theo cột, cộng các hàng phía trên cho từng cột columns, ghi vào totalRow (null: thêm một dòng «Tổng cộng»). main: cột lấy tổng để ghi «Bằng chữ»; -1: cột cuối cùng trong các cột được tích sẵn. Cột phần trăm, đơn giá, lãi suất hiện ra nhưng không tích sẵn.</summary>
		public CalcPlan SumColumns(IList<int> columns, int? totalRow, int main, int? places, bool automatic)
		{
			var plan = new CalcPlan();
			foreach (int k in columns)
			{
				CalcPlan one = SumColumn(k, totalRow, places, automatic);
				if (one.Errors.Count > 0)
				{
					// cột không có số hoặc dòng tổng gộp ô ở cột đó thì bỏ qua; ô không đọc được thì dừng để khỏi ra tổng thiếu
					plan.Errors.AddRange(columns.Count == 1 ? one.Errors : one.Errors.Where(e => e.Contains("không đọc được")));
					continue;
				}
				plan.Writes.AddRange(one.Writes);
				plan.Notes.AddRange(one.Notes.Where(x => !plan.Notes.Contains(x)));
				one.Total.Optional = columns.Count > 1 && ((IsRatioColumn(k) && !ShareName.IsMatch(Headers[k])) || PriceName.IsMatch(Headers[k]));       // cộng đơn giá, lãi suất thì vô nghĩa
				if (k == main || plan.Total == null || (plan.Total.Cell.Column != main && (!one.Total.Optional || plan.Total.Optional)))
				{
					plan.Total = one.Total;
				}
			}
			if (plan.Errors.Count == 0 && plan.Writes.Count == 0)
			{
				plan.Errors.Add("Bảng này không có cột số nào để cộng.");
			}
			return plan;
		}

		private static string Key(string name) => Clean(name).ToLowerInvariant();

		/// <summary>Các tên viết trong ngoặc vuông của công thức, đổi ra số cột (hoặc số hàng) theo names.</summary>
		private static List<int> Refs(CalcPlan plan, string formula, IDictionary<string, int> names, string what)
		{
			var map = names.GroupBy(x => Key(x.Key)).ToDictionary(g => g.Key, g => g.First().Value);
			var refs = new List<int>();
			foreach (Match m in NameRef.Matches(formula ?? ""))
			{
				if (!map.TryGetValue(Key(m.Groups[1].Value), out int k))
				{
					plan.Errors.Add("Không có " + what + " «" + Clean(m.Groups[1].Value) + "». Bấm tên " + what + " bên dưới để đưa vào công thức.");
					return null;
				}
				refs.Add(k);
			}
			if (refs.Count == 0)
			{
				plan.Errors.Add((formula ?? "").Trim().Length == 0 ? "Gõ công thức, ví dụ [" + names.Keys.FirstOrDefault() + "] x 2." : "Công thức chưa có tên " + what + " nào. Bấm tên " + what + " bên dưới để đưa vào.");
				return null;
			}
			return refs;
		}

		/// <summary>Số của một ô để thay vào công thức: 7,5 kèm dấu % với ô «7,5%» hoặc cột «Lãi suất (%)».</summary>
		private NamedNumber Named(int row, int column, decimal value)
		{
			bool sign = HasSign(At(row, column)), rate = !sign && PercentUnit.IsMatch(Headers[column]);
			return new NamedNumber { Value = sign ? value * 100m : value, Percent = sign || rate };
		}

		/// <summary>Công thức có phép chia hoặc phần trăm: dòng tổng phải tính lại từ số của dòng tổng, không cộng cột kết quả.</summary>
		private static bool HasRatio(string formula) => Regex.IsMatch(NameRef.Replace(formula ?? "", "1"), "[/:÷%‰]");

		private ExpressionResult Evaluate(string formula, IDictionary<string, int> names, Func<int, NamedNumber> value)
		{
			var map = names.GroupBy(x => Key(x.Key)).ToDictionary(g => g.Key, g => g.First().Value);
			return Expression.Evaluate(formula, CommaIsThousand, name => value(map[Key(name)]));
		}

		/// <summary>Theo hàng, tự gõ: cột target = công thức với tên cột trong ngoặc vuông, «[Năm nay] − [Năm trước]».</summary>
		public CalcPlan EachRowTyped(int target, string formula, IDictionary<string, int> names, bool withTotal, int? places, bool automatic, Func<CalcWrite, bool> chosen = null)
		{
			var plan = new CalcPlan();
			List<int> refs = Refs(plan, formula, names, "cột");
			if (refs == null)
			{
				return plan;
			}
			bool ratio = IsRatioColumn(target);
			foreach (int row in DataRows())
			{
				CalcCell cell = At(row, target);
				var values = new Dictionary<int, decimal>();
				if (cell == null || cell.Row != row || !GetAll(refs, k => TryGet(plan, row, k, true, out decimal v) ? v : (decimal?)null, values))
				{
					continue;
				}
				ExpressionResult result = Evaluate(formula, names, k => Named(row, k, values[k]));
				if (!Typed(plan, cell, RowName(row), result, ratio, places, automatic))
				{
					return plan;
				}
			}
			if (plan.Errors.Count == 0 && plan.Writes.Count == 0)
			{
				plan.Errors.Add("Không có dòng nào đủ số để tính theo công thức.");
			}
			if (!withTotal || plan.Errors.Count > 0)
			{
				return plan;
			}
			if (!HasRatio(formula))
			{
				AddTotal(plan, target, LastTotalRow(), places, automatic, Chosen(plan, chosen));
				return plan;
			}
			int? total = LastTotalRow();
			CalcCell at = total == null ? null : At(total.Value, target);
			var totals = new Dictionary<int, decimal>();
			if (at != null && at.Row == total && GetAll(refs, k => TotalOf(k, total.Value, out decimal v) ? v : (decimal?)null, totals))
			{
				Typed(plan, at, RowName(total.Value), Evaluate(formula, names, k => Named(total.Value, k, totals[k])), ratio, places, automatic);
			}
			return plan;
		}

		/// <summary>Theo cột, tự gõ: hàng target = công thức với tên hàng trong ngoặc vuông, «[Thu nhập] − [Chi phí]», cho từng cột columns.</summary>
		public CalcPlan EachColumnTyped(int target, string formula, IDictionary<string, int> names, IList<int> columns, int? places, bool automatic)
		{
			var plan = new CalcPlan();
			List<int> refs = Refs(plan, formula, names, "hàng");
			if (refs == null)
			{
				return plan;
			}
			if (refs.Contains(target))
			{
				plan.Errors.Add("Công thức đang dùng chính hàng kết quả «" + RowLabel(target) + "».");
				return plan;
			}
			string label = RowLabel(target);
			bool ratio = PercentUnit.IsMatch(label) || RatioName.IsMatch(label);
			foreach (int k in columns)
			{
				CalcCell cell = At(target, k);
				var values = new Dictionary<int, decimal>();
				if (cell == null || cell.Row != target || cell.Span > 1 || refs.Any(r => At(r, k)?.Span > 1) || !GetAll(refs, r => TryGet(plan, r, k, true, out decimal v) ? v : (decimal?)null, values))
				{
					continue;
				}
				ExpressionResult result = Evaluate(formula, names, r => Named(r, k, values[r]));
				int before = plan.Writes.Count;
				if (!Typed(plan, cell, "Cột «" + Headers[k] + "»", result, ratio || (IsRatioColumn(k) && result.IsPercent), places, automatic))
				{
					return plan;
				}
				if (plan.Writes.Count > before)
				{
					plan.Writes[before].Optional = IsRatioColumn(k);
				}
			}
			if (plan.Errors.Count == 0 && plan.Writes.Count == 0)
			{
				plan.Errors.Add("Không có cột nào đủ số để tính theo công thức.");
			}
			return plan;
		}

		/// <summary>Lấy số cho mọi tên của công thức; thiếu một số thì false.</summary>
		private static bool GetAll(IEnumerable<int> keys, Func<int, decimal?> get, Dictionary<int, decimal> values)
		{
			foreach (int key in keys.Distinct())
			{
				decimal? v = get(key);
				if (v == null)
				{
					return false;
				}
				values[key] = v.Value;
			}
			return true;
		}

		/// <summary>Ghi kết quả công thức vào ô; công thức sai thì báo và dừng (false), chia cho 0 thì bỏ qua ô đó.</summary>
		private bool Typed(CalcPlan plan, CalcCell cell, string where, ExpressionResult result, bool ratio, int? places, bool automatic)
		{
			if (result.Error != null)
			{
				if (result.Error.Contains("chia được cho 0"))
				{
					plan.Notes.Add(where + ": " + result.Error.TrimEnd('.').ToLowerInvariant() + ", bỏ qua.");
					return true;
				}
				plan.Errors.Add(result.Error);
				return false;
			}
			bool percent = result.IsPercent || (ratio && result.LooksLikeRatio);
			Put(plan, cell, where + ": " + result.Reading, percent ? result.PercentValue / 100m : result.Value, automatic ? (percent ? 2 : result.AutoPlaces) : places, false, false, percent);
			return true;
		}

		// ------------------------------------------------------------------ tính cho một ô

		/// <summary>Ô này nhận kết quả được: nằm dưới tiêu đề, đang trống hoặc đang ghi số.</summary>
		public bool CanFill(int row, int column)
		{
			CalcCell c = At(row, column);
			return c != null && row > HeaderRows && Read(c, out _) != CellKind.Text;
		}

		/// <summary>Các cột có số trên hàng này, trừ cột đang tính và cột số thứ tự.</summary>
		public List<int> NumbersInRow(int row, int except)
		{
			var rows = DataRows().ToList();
			return Enumerable.Range(0, ColumnCount).Where(k => k != except && At(row, k) is CalcCell c && c.Column == k && IsNumber(c)
				&& !IsOrderColumn(k, rows.Select(r => At(r, k)).Where(x => x != null).ToList())).ToList();
		}

		/// <summary>Các số phía trên ô này trong cột, không kể dòng cộng.</summary>
		public List<CalcCell> NumbersAbove(int row, int column) => DataRows().Where(r => r < row).Select(r => At(r, column)).Where(c => c != null && c != At(row, column) && IsNumber(c)).Distinct().ToList();

		/// <summary>Cột target = cột a (phép op) cột b. op: + − × ÷ bằng «+», «-», «*», «/»; «%»: a chia b viết thành phần trăm; «t»: a tăng giảm bao nhiêu phần trăm so với b.</summary>
		public CalcPlan TwoColumns(int target, int a, char op, int b, int? places, bool automatic, int? only = null)
		{
			var plan = new CalcPlan();
			foreach (int row in Rows(only))
			{
				bool okA = TryGet(plan, row, a, true, out decimal x), okB = TryGet(plan, row, b, true, out decimal y);
				CalcCell cell = At(row, target);
				if (!okA || !okB || cell == null || cell.Row != row)
				{
					continue;
				}
				if ((op == '/' || op == '%' || op == 't') && y == 0m)
				{
					(only != null ? plan.Errors : plan.Notes).Add(RowName(row) + ": cột «" + Headers[b] + "» bằng 0, không chia được.");
					continue;
				}
				bool sum = op == '+' || op == '-';
				if (!sum)
				{
					x = Rate(row, a, x);
					y = Rate(row, b, y);
				}
				decimal value = op == '+' ? x + y : op == '-' ? x - y : op == '*' ? x * y : op == 't' ? (x - y) / y : x / y;
				string sign = op == '+' ? " + " : op == '-' ? " − " : op == '*' ? " × " : " ÷ ";
				string how = op == 't' ? "(" + Show(row, a) + " − " + Show(row, b) + ") ÷ " + Show(row, b) : Show(row, a, !sum) + sign + Show(row, b, !sum);
				Put(plan, cell, RowName(row) + ": " + how, value, places, automatic, !sum, op == '%' || op == 't' || (sum && HasSign(At(row, a)) && HasSign(At(row, b))));
			}
			if (plan.Errors.Count == 0 && plan.Writes.Count == 0)
			{
				plan.Errors.Add("Không có đủ hai số để tính.");
			}
			return plan;
		}

		/// <summary>Cột source chiếm bao nhiêu phần trăm so với dòng tổng. Dòng tổng chưa có số (hoặc chưa có dòng tổng) thì lấy tổng của cột. only = null: mọi dòng số liệu và cả dòng tổng.</summary>
		public CalcPlan Share(int target, int source, int? places, bool automatic, int? only = null)
		{
			var plan = new CalcPlan();
			int? totalRow = LastTotalRow();
			decimal whole;
			if (totalRow != null && Read(At(totalRow.Value, source), out ReadNumber written) == CellKind.Number)
			{
				whole = written.Value;
				CalcPlan again = SumColumn(source, totalRow, null, true);
				if (again.Errors.Count == 0 && again.Notes.Count == 0 && again.Total.Conflict)
				{
					plan.Notes.Add("Dòng tổng đang ghi " + VnNumber.Format(whole) + " nhưng cộng cột «" + Headers[source] + "» ra " + again.Total.Result + ". Tỷ lệ đang tính theo số ghi ở dòng tổng.");
				}
			}
			else
			{
				CalcPlan sum = SumColumn(source, null, null, true);
				plan.Errors.AddRange(sum.Errors);
				plan.Notes.AddRange(sum.Notes);
				if (sum.Errors.Count > 0)
				{
					return plan;
				}
				whole = sum.Total.Exact;
			}
			if (whole == 0m)
			{
				plan.Errors.Add("Tổng cột «" + Headers[source] + "» bằng 0, không chia được.");
				return plan;
			}
			IEnumerable<int> rows = only == null && totalRow != null && CanFill(totalRow.Value, target) ? DataRows().Concat(new[] { totalRow.Value }) : Rows(only);
			foreach (int row in rows)
			{
				CalcCell cell = At(row, target);
				if (cell == null || cell.Row != row)
				{
					continue;
				}
				if (row == totalRow && Read(At(row, source), out _) == CellKind.Empty)
				{
					Put(plan, cell, RowName(row) + ": " + VnNumber.Format(whole) + " ÷ " + VnNumber.Format(whole), 1m, places, automatic, true, true);
				}
				else if (TryGet(plan, row, source, true, out decimal v))
				{
					Put(plan, cell, RowName(row) + ": " + Show(row, source) + " ÷ " + VnNumber.Format(whole), v / whole, places, automatic, true, true);
				}
			}
			if (plan.Errors.Count == 0 && plan.Writes.Count == 0)
			{
				plan.Errors.Add("Không có số nào để so với dòng tổng.");
			}
			return plan;
		}

		/// <summary>Trung bình, lớn nhất, nhỏ nhất, đếm các số phía trên. kind: «tb», «max», «min», «dem».</summary>
		public CalcPlan StatAbove(int row, int column, string kind, int? places, bool automatic)
		{
			var plan = new CalcPlan();
			var values = new List<decimal>();
			bool percent = kind != "dem";
			foreach (int r in DataRows().Where(r => r < row && At(r, column) != At(row, column)))
			{
				if (TryGet(plan, r, column, true, out decimal v))
				{
					values.Add(v);
					percent &= HasSign(At(r, column));
				}
			}
			if (plan.Errors.Count == 0 && values.Count == 0)
			{
				plan.Errors.Add("Phía trên ô này không có số nào.");
			}
			if (plan.Errors.Count == 0)
			{
				string name = kind == "tb" ? "Trung bình" : kind == "max" ? "Lớn nhất" : kind == "min" ? "Nhỏ nhất" : "Đếm";
				decimal value = kind == "tb" ? values.Sum() / values.Count : kind == "max" ? values.Max() : kind == "min" ? values.Min() : values.Count;
				Put(plan, At(row, column), name + " " + values.Count + " số phía trên", value, places, automatic, kind == "tb", percent);
			}
			return plan;
		}

		/// <summary>Phép tính người dùng tự gõ cho ô này.</summary>
		public CalcPlan Typed(int row, int column, ExpressionResult result, int? places, bool automatic, bool percent = false)
		{
			var plan = new CalcPlan();
			if (result.Error != null)
			{
				plan.Errors.Add(result.Error);
				return plan;
			}
			Put(plan, At(row, column), result.Reading, percent ? result.PercentValue / 100m : result.Value, automatic ? (percent ? 2 : result.AutoPlaces) : places, false, false, percent);
			return plan;
		}

		/// <summary>Tổng một cột, ghi vào totalRow; null: thêm dòng «Tổng cộng» mới ở cuối bảng.</summary>
		public CalcPlan SumColumn(int column, int? totalRow, int? places, bool automatic)
		{
			var plan = new CalcPlan();
			AddTotal(plan, column, totalRow, places, automatic, new Dictionary<CalcCell, decimal>());
			return plan;
		}

		private void AddTotal(CalcPlan plan, int column, int? totalRow, int? places, bool automatic, Dictionary<CalcCell, decimal> now)
		{
			// Có dòng cộng con: dòng tổng cuối cộng mọi dòng số liệu, dòng cộng con chỉ cộng từ sau dòng cộng trước nó
			int end = totalRow ?? RowCount + 1, start = HeaderRows + 1;
			bool last = totalRow == null || totalRow == LastTotalRow() || !IsTotalRow(totalRow.Value);
			if (!last)
			{
				start = Enumerable.Range(HeaderRows + 1, Math.Max(end - HeaderRows - 1, 0)).Where(IsTotalRow).DefaultIfEmpty(HeaderRows).Last() + 1;
			}
			decimal sum = 0m;
			int count = 0;
			var groups = new List<string>();
			bool hasRoman = false, hasPlain = false, percent = true;
			bool points = plan.Writes.Any(w => w.Ratio && !w.Percent);        // cột vừa tính ghi 20 thay cho 20%: cộng theo số đó
			var seen = new HashSet<CalcCell>();
			foreach (int row in DataRows().Where(r => r >= start && r < end))
			{
				CalcCell c = At(row, column);
				decimal v;
				if (c == null || !seen.Add(c))
				{
					continue;
				}
				bool written = now.TryGetValue(c, out v);
				if (!written && !TryGet(plan, row, column, true, out v))
				{
					continue;
				}
				bool sign = written ? plan.Writes.First(w => w.Cell == c).Percent : HasSign(c);
				sum += points && sign ? v * 100m : v;
				count++;
				percent &= sign;
				string order = Clean(At(row, 0)?.Text);
				if (Roman.IsMatch(order))
				{
					hasRoman = true;
					groups.Add("«" + order + "»");
				}
				else if (Regex.IsMatch(order, @"^\d+\.?$"))
				{
					hasPlain = true;
				}
			}
			if (plan.Errors.Count > 0)
			{
				return;
			}
			if (count == 0)
			{
				plan.Errors.Add("Cột «" + Headers[column] + "» không có số nào để cộng.");
				return;
			}
			if (hasRoman && hasPlain)
			{
				plan.Notes.Add("Dòng " + string.Join(", ", groups.Take(4)) + " có thể là dòng nhóm đã gồm các dòng con: kiểm tra xem có bị cộng hai lần không.");
			}
			int subtotals = Enumerable.Range(start, Math.Max(end - start, 0)).Count(IsTotalRow);
			if (subtotals > 0)
			{
				plan.Notes.Add("Không cộng lại " + subtotals + " dòng cộng con ở giữa bảng.");
			}
			CalcCell cell = totalRow == null ? new CalcCell { Row = RowCount + 1, Column = column } : At(totalRow.Value, column);
			if (cell == null)
			{
				plan.Errors.Add("Dòng tổng không có ô ở cột «" + Headers[column] + "».");
				return;
			}
			if (cell.Span > 1 && Read(cell, out _) == CellKind.Text)
			{
				plan.Errors.Add("Ô của dòng tổng ở cột «" + Headers[column] + "» đang gộp với ô chữ «" + Short(Clean(cell.Text)) + "».");
				return;
			}
			plan.Total = Put(plan, cell, "Tổng «" + Headers[column] + "» (" + count + " số)", points ? sum / 100m : sum, places, automatic, false, percent || points);
			plan.Total.NewRow = totalRow == null;
		}
	}
}
