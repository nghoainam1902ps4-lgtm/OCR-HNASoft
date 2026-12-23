using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using HnaVB.Core.Calculation;
using HnaVB.Core.Common;

namespace HnaVB.UI.Calculation;

public enum TableTask { Auto, Cell, SumAbove, SumLeft, SumColumn, SumRow, Product, Check }

/// <summary>Tính một ô, tính theo hàng (ghi vào một cột), tính theo cột (ghi vào một hàng) trong bảng đang đặt con trỏ. Ô đang có số khác kết quả không tự ghi đè.</summary>
public partial class TableCalcDialog : Window
{
	public sealed class Choice
	{
		public string Text { get; set; }

		public int Value { get; set; }

		public bool IsChecked { get; set; }

		public override string ToString() => Text;
	}

	public sealed class Line
	{
		private static readonly Brush Good = new SolidColorBrush(Color.FromRgb(0x04, 0x78, 0x57)), Warn = new SolidColorBrush(Color.FromRgb(0xB4, 0x53, 0x09)), Plain = new SolidColorBrush(Color.FromRgb(0x64, 0x74, 0x8B));

		public CalcWrite Write { get; }

		public Line(CalcWrite write, string old, bool on, bool rightAfterFix)
		{
			Write = write;
			IsChecked = !write.AlreadyRight && on;
			Status = write.AlreadyRight ? "✓ đã đúng" : rightAfterFix ? "“" + old + "” đúng khi sửa dòng trên" : write.Conflict ? "đang ghi “" + old + "”" : write.NewRow ? "thêm dòng" : "ô trống";
			StatusBrush = write.AlreadyRight ? Good : write.Conflict ? Warn : Plain;
		}

		public string How => Write.How;

		public string Result => Write.Result;

		public string Status { get; }

		public Brush StatusBrush { get; }

		public bool CanCheck => !Write.AlreadyRight;

		public bool IsChecked { get; set; }
	}

	/// <summary>Số trong bảng bấm để đưa vào phép tính tự gõ.</summary>
	public sealed class Chip
	{
		public string Text { get; set; }

		public string Insert { get; set; }

		public string Tip { get; set; }
	}

	private const int NewRow = -1;

	private static readonly string[] OpNames = { "+ cộng", "− trừ", "× nhân", "÷ chia", "% tỷ lệ", "% tăng giảm" };

	private const string Ops = "+-*/%t";

	/// <summary>Phép tính theo hàng; «p»: phần trăm so với dòng tổng, «f»: tự gõ công thức.</summary>
	private static readonly string[] RowOpNames = { "Cộng các cột", "Trừ (−)", "Nhân (×)", "Chia (÷)", "% so với", "% tăng giảm so với", "% so với dòng tổng", "Tự gõ công thức" };

	private const string RowOps = "s-*/%tpf";

	private static readonly string[] ColOpNames = { "Cộng các hàng phía trên", "Cộng (+)", "Trừ (−)", "Chia (÷)", "% so với", "% tăng giảm so với", "Tự gõ công thức" };

	private const string ColOps = "s+-/%tf";

	private static readonly Regex RatioHeader = new("tỷ lệ|tỉ lệ|tỷ trọng|tỉ trọng|cơ cấu|%", RegexOptions.IgnoreCase), ShareHeader = new("tỷ trọng|tỉ trọng|cơ cấu", RegexOptions.IgnoreCase),
		GrowthHeader = new("tăng|giảm|chênh lệch", RegexOptions.IgnoreCase), ChangeHeader = new("chênh lệch|tăng|giảm|so với", RegexOptions.IgnoreCase),
		RestHeader = new("còn lại|còn|thiếu|thừa|lợi nhuận|thuần", RegexOptions.IgnoreCase);

	private static readonly string[] StatNames = { "Trung bình", "Lớn nhất", "Nhỏ nhất", "Đếm" };

	private static readonly string[] Stats = { "tb", "max", "min", "dem" };

	/// <summary>Ô đang đặt con trỏ (hàng từ 1, cột lưới từ 0).</summary>
	private readonly int cellRow, cellColumn;

	private readonly bool hasCell;

	/// <summary>Cột đang tính là cột phần trăm (theo tên cột hoặc các ô đã có).</summary>
	private bool ratioColumn;

	private readonly TableCalc calc;

	private readonly CalcSettings settings;

	private readonly VndReadingOptions options;

	private bool ready, roundChosen, percentChosen, signChosen, rowOpChosen, colOpChosen;

	private readonly int[] product;

	/// <summary>Phép tính đang chọn trước khi đổi, để điền sẵn công thức tự gõ.</summary>
	private char rowOpBefore = 's', colOpBefore = 's';

	/// <summary>Các hàng nhận kết quả khi cộng (dòng tổng, ô đang đứng, dòng thêm mới) và mọi hàng của bảng.</summary>
	private List<Choice> sumRows, bodyRows;

	/// <summary>Hàng đang đặt con trỏ khi mở hộp.</summary>
	private int cursorRow;

	private CalcPlan plan;

	private List<Line> lines = new();

	/// <summary>Ô người dùng tự tích hoặc bỏ tích; dòng tổng giữ riêng vì số của nó đổi theo.</summary>
	private readonly Dictionary<CalcCell, bool> ticked = new();

	private bool? totalTicked;

	public List<CalcWrite> Writes { get; private set; } = new();

	/// <summary>Dòng «Bằng chữ» ghi dưới bảng; null = không ghi.</summary>
	public string Words { get; private set; }

	public TableCalcDialog(TableCalc calc, int row, int column, TableTask task, CalcSettings settings, VndReadingOptions options)
	{
		InitializeComponent();
		this.calc = calc;
		this.settings = settings;
		this.options = options;
		cellRow = row;
		cellColumn = column;
		hasCell = column >= 0 && calc.CanFill(row, column);
		var numbers = calc.NumberColumns();
		var targets = calc.TargetColumns();
		int? total = calc.LastTotalRow();
		txtTitle.Text = task == TableTask.Check ? "SOÁT LẠI SỐ TRONG BẢNG" : "TÍNH TRONG BẢNG";
		txtSubtitle.Text = "Bảng " + calc.ColumnCount + " cột, " + calc.DataRows().Count() + " dòng số liệu" + (total != null ? ", có dòng tổng" : ", chưa có dòng tổng");
		cboRound.ItemsSource = RoundChoices.Names;

		// theo cột: các hàng nhận kết quả
		cursorRow = row;
		sumRows = new List<Choice>();
		for (int r = calc.HeaderRows + 1; r <= calc.RowCount; r++)
		{
			if (calc.IsTotalRow(r))
			{
				sumRows.Add(new Choice { Text = r == total ? "Dòng tổng cuối bảng" : "Dòng cộng ở hàng " + r, Value = r });
			}
		}
		bool below = row > calc.HeaderRows && !calc.IsTotalRow(row) && calc.NumbersInRow(row, -1).Count == 0 && !calc.DataRows().Any(r => r > row);
		if (below)
		{
			sumRows.Add(new Choice { Text = "Hàng đang đặt con trỏ (hàng " + row + ")", Value = row });
		}
		sumRows.Add(new Choice { Text = "Thêm dòng “Tổng cộng” ở cuối bảng", Value = NewRow });
		var body = Enumerable.Range(calc.HeaderRows + 1, Math.Max(calc.RowCount - calc.HeaderRows, 0)).ToList();
		bodyRows = body.Select(r => new Choice { Value = r, Text = calc.RowLabel(r) + (body.Count(x => calc.RowLabel(x) == calc.RowLabel(r)) > 1 ? " (hàng " + r + ")" : "") }).ToList();
		cboColOp.ItemsSource = ColOpNames;
		cboRowA.ItemsSource = bodyRows;
		cboRowB.ItemsSource = bodyRows;
		lstColNames.ItemsSource = bodyRows.Select(x => new Chip { Text = x.Text, Insert = "[" + x.Text + "]", Tip = "Đưa hàng «" + x.Text + "» vào công thức" }).ToList();

		// theo hàng
		product = calc.GuessProduct();
		cboRowOp.ItemsSource = RowOpNames;
		cboRowTarget.ItemsSource = Columns(targets);
		cboA.ItemsSource = Columns(numbers);
		cboB.ItemsSource = Columns(numbers);
		lstRowNames.ItemsSource = Columns(numbers).Select(x => new Chip { Text = x.Text, Insert = "[" + x.Text + "]", Tip = "Đưa cột «" + x.Text + "» vào công thức" }).ToList();

		chkTotal.IsChecked = settings.TableTotal;
		chkWords.IsChecked = settings.TableWords;
		calc.NoSign = settings.TableNoSign;
		if (calc.Unclear != null)
		{
			txtUnclear.Text = "“" + calc.Unclear.Text + "” trong bảng có thể hiểu hai cách. Bạn muốn:";
			calc.Read(calc.Unclear, out ReadNumber n);
			rdoDecimal.Content = VnNumber.Format(n.Value) + " (dấu phẩy ngăn phần lẻ)";
			rdoThousand.Content = VnNumber.Format(n.Other ?? n.Value) + " (dấu phẩy ngăn hàng nghìn)";
			pnlUnclear.Visibility = Visibility.Visible;
		}
		FillCell(product, task);
		TableTask asked = task;
		if (hasCell && (task == TableTask.Auto || task == TableTask.Cell || task == TableTask.SumAbove || task == TableTask.SumLeft))
		{
			task = TableTask.Cell;
		}
		else if (task == TableTask.Cell || task == TableTask.SumAbove || task == TableTask.SumLeft)
		{
			task = TableTask.Auto;
		}
		if (task == TableTask.Auto || task == TableTask.Check)
		{
			bool onTotal = row > 0 && calc.IsTotalRow(row);
			bool acrossColumn = !onTotal && column >= 0 && Regex.IsMatch(calc.Headers[column], "^(tổng|cộng)", RegexOptions.IgnoreCase) && numbers.Count(k => k != column) > 1;      // đứng ở cột «Tổng»
			task = product != null && (!onTotal || NeedsProduct(product)) ? TableTask.Product : acrossColumn ? TableTask.SumRow : TableTask.SumColumn;
		}
		Select(cboRowTarget, task == TableTask.Product && product != null ? product[0] : targets.Contains(column) ? column : targets.DefaultIfEmpty(-1).Last());
		FillSources();
		GuessRow(task == TableTask.Product ? '*' : task == TableTask.SumRow ? 's' : null);
		GuessColumn(row, asked == TableTask.SumColumn ? 's' : null);
		(task == TableTask.Cell ? tabCell : task == TableTask.Product || task == TableTask.SumRow ? tabRow : tabColumn).IsChecked = true;
		ready = true;
		Recalculate();
	}

	private char RowOp => RowOps[Math.Max(cboRowOp.SelectedIndex, 0)];

	private char ColOp => ColOps[Math.Max(cboColOp.SelectedIndex, 0)];

	/// <summary>Chọn sẵn phép tính theo hàng theo tên cột kết quả: «Tỷ lệ» chia, «Chênh lệch» trừ, «Thành tiền» nhân…</summary>
	private void GuessRow(char? forced)
	{
		int target = Value(cboRowTarget);
		if (target < 0)
		{
			return;
		}
		bool before = ready;
		ready = false;
		string header = calc.Headers[target];
		var numbers = calc.NumberColumns().Where(k => k != target).ToList();
		var plain = numbers.Where(k => !calc.IsRatioColumn(k)).ToList();
		var left = plain.Where(k => k < target).ToList();
		bool isProduct = product != null && product[0] == target;
		bool ratio = RatioHeader.IsMatch(header), share = ShareHeader.IsMatch(header), growth = ratio && GrowthHeader.IsMatch(header);
		bool change = ChangeHeader.IsMatch(header), rest = RestHeader.IsMatch(header);
		// cột «Chênh lệch», «Còn lại» là kết quả của cột khác: tỷ lệ so hai cột số liệu gốc, không lấy cột chênh lệch làm số chia
		var source = left.Where(k => !ChangeHeader.IsMatch(calc.Headers[k]) && !RestHeader.IsMatch(calc.Headers[k])).ToList();
		bool afterChange = ratio && !share && source.Count > 1 && source.Count < left.Count;
		char op = forced ?? (isProduct ? '*' : share || (ratio && plain.Count < 2) ? 'p' : growth || afterChange ? 't' : ratio ? '%' : change || rest ? '-' : 's');
		var pair = ratio && source.Count > 1 ? source : left.Count > 1 ? left : plain.Count > 1 ? plain : numbers;
		if (isProduct && op == '*')
		{
			Select(cboA, product[1]);
			Select(cboB, product[2]);
		}
		else if (pair.Count > 1)
		{
			// tỷ lệ, chênh lệch: lấy cột sau so với cột trước (Thực hiện với Kế hoạch); còn lại: cột trước trừ cột sau
			bool laterFirst = ratio || change;
			Select(cboA, pair[pair.Count - (laterFirst ? 1 : 2)]);
			Select(cboB, pair[pair.Count - (laterFirst ? 2 : 1)]);
		}
		if (op == 'p')
		{
			Select(cboA, plain.Where(k => k < target).DefaultIfEmpty(plain.DefaultIfEmpty(-1).First()).Last());
		}
		cboRowOp.SelectedIndex = RowOps.IndexOf(op);
		rowOpBefore = op;
		ready = before;
	}

	/// <summary>Chọn sẵn phép tính theo cột theo hàng đang đứng: «Lợi nhuận», «Còn lại» trừ hai hàng phía trên, «Tỷ lệ» chia; còn lại cộng.</summary>
	private void GuessColumn(int row, char? forced)
	{
		bool before = ready;
		ready = false;
		bool inBody = row > calc.HeaderRows && row <= calc.RowCount;
		string label = inBody ? calc.RowLabel(row) : "";
		var above = calc.DataRows().Where(r => r < row).ToList();
		bool ratio = Regex.IsMatch(label, "tỷ lệ|tỉ lệ|%", RegexOptions.IgnoreCase), growth = ratio && GrowthHeader.IsMatch(label);
		bool change = ChangeHeader.IsMatch(label), rest = RestHeader.IsMatch(label);
		// tỷ lệ đứng sau hàng «Chênh lệch»: % tăng giảm của hai hàng số liệu gốc
		var source = above.Where(r => !ChangeHeader.IsMatch(calc.RowLabel(r))).ToList();
		if (ratio && source.Count > 1 && source.Count < above.Count)
		{
			above = source;
			growth = true;
		}
		char op = forced ?? (!inBody || calc.IsTotalRow(row) || above.Count < 2 ? 's' : growth ? 't' : ratio ? '%' : change || rest ? '-' : 's');
		cboColOp.SelectedIndex = ColOps.IndexOf(op);
		colOpBefore = op;
		FillColumnRows(op);
		if (op == 's')
		{
			int? total = calc.LastTotalRow();
			Select(cboColRow, sumRows.Any(x => x.Value == row) ? row : total ?? NewRow);
		}
		else
		{
			Select(cboColRow, row);
		}
		if (above.Count > 1)
		{
			bool laterFirst = ratio || change;
			Select(cboRowA, above[above.Count - (laterFirst ? 1 : 2)]);
			Select(cboRowB, above[above.Count - (laterFirst ? 2 : 1)]);
		}
		else if (bodyRows.Count > 1)
		{
			Select(cboRowA, bodyRows[0].Value);
			Select(cboRowB, bodyRows[1].Value);
		}
		ready = before;
	}

	/// <summary>Cộng thì ghi vào dòng tổng hoặc dòng thêm mới; phép khác ghi vào hàng nào cũng được.</summary>
	private void FillColumnRows(char op)
	{
		List<Choice> rows = op == 's' ? sumRows : bodyRows;
		if (cboColRow.ItemsSource == rows)
		{
			return;
		}
		// trừ, chia, tự gõ: ghi vào hàng đang đặt con trỏ nếu đó không phải dòng tổng
		int old = op != 's' && bodyRows.Any(x => x.Value == cursorRow) && !calc.IsTotalRow(cursorRow) ? cursorRow : Value(cboColRow);
		cboColRow.ItemsSource = rows;
		Select(cboColRow, rows.Any(x => x.Value == old) ? old : op == 's' ? calc.LastTotalRow() ?? NewRow : bodyRows.Select(x => x.Value).DefaultIfEmpty(-1).Last());
	}

	private static string SignText(char op) => op == '+' ? "+" : op == '-' ? "−" : op == '*' ? "×" : op == '/' ? "÷" : op == '%' ? "so với" : op == 't' ? "tăng giảm so với" : op == 'p' ? "so với dòng tổng" : "";

	/// <summary>Công thức tự gõ điền sẵn theo phép tính vừa chọn, để thấy cách viết.</summary>
	private static string Prefill(char op, string a, string b, IEnumerable<string> all)
	{
		string x = "[" + a + "]", y = "[" + b + "]";
		return a == null ? "" : op == 's' ? string.Join(" + ", all.Select(n => "[" + n + "]")) : b == null || op == 'p' ? x
			: op == '+' ? x + " + " + y : op == '-' ? x + " − " + y : op == '*' ? x + " x " + y : op == '/' ? x + " : " + y : op == '%' ? x + " : " + y + " x 100%" : "(" + x + " − " + y + ") : " + y + " x 100%";
	}

	/// <summary>Công thức có phép chia hoặc phần trăm: dòng tổng tính lại từ số của dòng tổng.</summary>
	private static bool HasRatio(string formula) => Regex.IsMatch(Regex.Replace(formula ?? "", @"\[[^\[\]]*\]", "1"), "[/:÷%‰]");

	private static Dictionary<string, int> Names(ComboBox box) => box.Items.Cast<Choice>().GroupBy(x => x.Text).ToDictionary(g => g.Key, g => g.First().Value);

	/// <summary>Chuẩn bị thẻ «Ô này»: các cột có số cùng hàng, số bấm chọn, phép tính chọn sẵn theo chỗ đang đứng.</summary>
	private void FillCell(int[] product, TableTask task)
	{
		if (!hasCell)
		{
			tabCell.Visibility = Visibility.Collapsed;
			pnlTabs.Columns = 2;
			return;
		}
		CalcCell cell = calc.At(cellRow, cellColumn);
		CellKind kind = calc.Read(cell, out _);
		txtCell.Text = calc.RowName(cellRow) + ", cột “" + calc.Headers[cellColumn] + "”" + (kind == CellKind.Empty ? " đang trống. Bạn muốn ghi gì vào ô này?" : " đang ghi “" + cell.Text + "”. Tính lại bằng cách nào?");
		List<int> across = calc.NumbersInRow(cellRow, cellColumn);
		int above = calc.NumbersAbove(cellRow, cellColumn).Count;
		var left = across.Where(k => k < cellColumn).ToList();
		bool isProduct = product != null && product[0] == cellColumn && across.Contains(product[1]) && across.Contains(product[2]);
		bool ratio = Regex.IsMatch(calc.Headers[cellColumn], "tỷ lệ|tỉ lệ|tỷ trọng|tỉ trọng|cơ cấu|%", RegexOptions.IgnoreCase), share = Regex.IsMatch(calc.Headers[cellColumn], "tỷ trọng|tỉ trọng|cơ cấu", RegexOptions.IgnoreCase);
		bool growth = ratio && Regex.IsMatch(calc.Headers[cellColumn], "tăng|giảm|chênh lệch", RegexOptions.IgnoreCase);
		var plain = left.Where(k => !IsPercent(k)).ToList();
		var pair = plain.Count > 1 && !isProduct ? plain : left.Count > 1 ? left : across;
		bool change = Regex.IsMatch(calc.Headers[cellColumn], "chênh lệch|tăng|giảm|so với", RegexOptions.IgnoreCase), rest = Regex.IsMatch(calc.Headers[cellColumn], "còn lại|còn|thiếu|thừa", RegexOptions.IgnoreCase);
		// tỷ lệ đứng sau cột «Chênh lệch»: % tăng giảm của hai cột số liệu gốc
		var source = plain.Where(k => !ChangeHeader.IsMatch(calc.Headers[k]) && !RestHeader.IsMatch(calc.Headers[k])).ToList();
		if (ratio && !share && !isProduct && source.Count > 1 && source.Count < plain.Count)
		{
			pair = source;
			growth = true;
		}
		ratioColumn = ratio || calc.DataRows().Any(r => calc.At(r, cellColumn) != null && calc.IsPercent(r, cellColumn));
		cboCellA.ItemsSource = Columns(across);
		cboCellB.ItemsSource = Columns(across);
		cboCellOp.ItemsSource = OpNames;
		cboStat.ItemsSource = StatNames;
		cboStat.SelectedIndex = 0;
		if (pair.Count > 1)
		{
			// tỷ lệ, chênh lệch: lấy cột sau so với cột trước (Thực hiện với Kế hoạch); còn lại: cột trước trừ cột sau
			bool laterFirst = ratio || change;
			Select(cboCellA, isProduct ? product[1] : pair[pair.Count - (laterFirst ? 1 : 2)]);
			Select(cboCellB, isProduct ? product[2] : pair[pair.Count - (laterFirst ? 2 : 1)]);
		}
		cboCellOp.SelectedIndex = growth ? 5 : ratio ? 4 : isProduct ? 2 : change || rest ? 1 : 2;
		rdoTwo.IsEnabled = pair.Count > 1;
		// tỷ trọng: cột số tiền gần nhất bên trái
		var shares = across.Where(k => !IsPercent(k)).ToList();
		cboShare.ItemsSource = Columns(shares);
		Select(cboShare, shares.Where(k => k < cellColumn).DefaultIfEmpty(shares.DefaultIfEmpty(-1).First()).Last());
		rdoShare.IsEnabled = shares.Count > 0 && !isProduct && (calc.LastTotalRow() != null || calc.DataRows().Count() > 1);
		txtShare.Text = calc.LastTotalRow() != null ? "% so với dòng tổng" : "% so với tổng của cột";
		rdoLeft.IsEnabled = AcrossColumns().Count > 1;
		rdoLeft.Content = plain.Count > 1 ? "Cộng các số bên trái" : "Cộng các số cùng hàng";
		rdoAbove.IsEnabled = rdoStat.IsEnabled = above > 0;
		foreach (var x in new[] { new { Option = rdoAbove, Result = resAbove }, new { Option = rdoLeft, Result = resLeft }, new { Option = rdoTwo, Result = resTwo }, new { Option = rdoShare, Result = resShare }, new { Option = rdoStat, Result = resStat } })
		{
			((FrameworkElement)x.Result.Parent).Visibility = x.Option.IsEnabled ? Visibility.Visible : Visibility.Collapsed;      // không làm được thì không hiện
		}
		int? last = calc.LastTotalRow();
		var totals = last == null || last == cellRow ? new List<int>() : across.Where(k => calc.Read(calc.At(last.Value, k), out _) == CellKind.Number).ToList();      // để so với dòng tổng
		lstChips.ItemsSource = across.Select(k => MakeChip(calc.At(cellRow, k), calc.Headers[k] + ": ")).Concat(totals.Select(k => MakeChip(calc.At(last.Value, k), "Tổng " + calc.Headers[k] + ": "))).Concat(calc.NumbersAbove(cellRow, cellColumn).Skip(Math.Max(above - 6, 0)).Select(c => MakeChip(c, ""))).ToList();
		bool acrossColumn = Regex.IsMatch(calc.Headers[cellColumn], "^(tổng|cộng)", RegexOptions.IgnoreCase) && plain.Count > 1;
		RadioButton first = task == TableTask.SumAbove && above > 0 ? rdoAbove : task == TableTask.SumLeft && rdoLeft.IsEnabled ? rdoLeft
			: share && rdoShare.IsEnabled ? rdoShare : ratio && rdoTwo.IsEnabled && (shares.Count > 1 || !rdoShare.IsEnabled) ? rdoTwo : ratio && rdoShare.IsEnabled ? rdoShare : calc.IsTotalRow(cellRow) && above > 0 ? rdoAbove : isProduct ? rdoTwo : acrossColumn ? rdoLeft
			: cboCellOp.SelectedIndex == 1 && rdoTwo.IsEnabled ? rdoTwo : above > 1 && !calc.DataRows().Any(r => r > cellRow) && kind == CellKind.Empty ? rdoAbove : rdoTwo.IsEnabled ? rdoTwo : above > 0 ? rdoAbove : rdoTyped;
		first.IsChecked = true;
	}

	private Chip MakeChip(CalcCell cell, string label)
	{
		calc.Read(cell, out ReadNumber n);
		bool percent = cell.Text.TrimEnd().EndsWith("%", StringComparison.Ordinal);
		string number = percent ? VnNumber.Format(n.Value * 100m) + "%" : VnNumber.Format(n.Value);
		string name = label.Length > 24 ? label.Substring(0, 20) + "…: " : label;
		return new Chip { Text = name + number, Insert = n.Value < 0m ? "(" + number + ")" : number, Tip = label + number };
	}

	/// <summary>Các cột đem cộng: bên trái ô nếu có từ hai số trở lên, không thì mọi số cùng hàng.</summary>
	private List<int> AcrossColumns()
	{
		var across = calc.NumbersInRow(cellRow, cellColumn).Where(k => !IsPercent(k)).ToList();      // không cộng tỷ lệ % vào số tiền
		var left = across.Where(k => k < cellColumn).ToList();
		return left.Count > 1 ? left : across;
	}

	/// <summary>Cột phần trăm, kể cả cột «Tỷ trọng» chỉ ghi số 30 không kèm dấu «%».</summary>
	private bool IsPercent(int column) => calc.IsPercent(cellRow, column) || Regex.IsMatch(calc.Headers[column], @"^(tỷ|tỉ) (lệ|trọng)\b|^cơ cấu$", RegexOptions.IgnoreCase);

	/// <summary>Ô «Ghi kết quả dạng %» của phép tính tự gõ: chọn sẵn khi cột đang tính là cột phần trăm, hoặc theo lần trước.</summary>
	private bool UpdatePercent(ExpressionResult typed)
	{
		chkPercent.Visibility = typed.CanPercent ? Visibility.Visible : Visibility.Collapsed;
		if (!typed.CanPercent)
		{
			percentChosen = false;
			return false;
		}
		bool before = ready;
		ready = false;
		if (!percentChosen)
		{
			chkPercent.IsChecked = settings.PercentFor(typed) || (typed.LooksLikeRatio && ratioColumn);
		}
		chkPercent.Content = "Ghi kết quả dạng % (" + CalcText.Percent(typed.PercentValue, 2) + ")";
		ready = before;
		return chkPercent.IsChecked == true;
	}

	private void Percent_Changed(object sender, RoutedEventArgs e)
	{
		if (ready)
		{
			percentChosen = true;
			Recalculate();
		}
	}

	/// <summary>Ô «Chỉ ghi số» hiện khi kết quả là phần trăm; chọn sẵn theo tiêu đề và các ô của cột, không rõ thì theo lần trước.</summary>
	private void UpdateSign()
	{
		CalcWrite ratio = plan.Errors.Count > 0 ? null : plan.Writes.Where(w => w.Ratio).OrderBy(w => w.Optional).FirstOrDefault();
		chkNoSign.Visibility = ratio != null ? Visibility.Visible : Visibility.Collapsed;
		if (ratio == null)
		{
			return;
		}
		bool before = ready;
		ready = false;
		chkNoSign.IsChecked = !ratio.Percent;
		chkNoSign.Content = "Chỉ ghi số, không ghi dấu % phía sau (" + ratio.Result.TrimEnd('%') + ")";
		ready = before;
	}

	private void Sign_Changed(object sender, RoutedEventArgs e)
	{
		if (ready && plan.Writes.Any(w => w.Ratio))
		{
			signChosen = true;
			foreach (int k in plan.Writes.Where(w => w.Ratio).Select(w => w.Cell.Column).Distinct())
			{
				calc.PercentSign[k] = chkNoSign.IsChecked != true;
			}
			Forget();
			Recalculate();
		}
	}

	private CalcPlan PlanCell(RadioButton option, int? places, bool automatic, bool all)
	{
		int? only = all ? null : cellRow;
		if (option == rdoAbove)
		{
			return calc.SumColumn(cellColumn, cellRow, places, automatic);
		}
		if (option == rdoLeft)
		{
			return calc.SumRows(cellColumn, AcrossColumns(), false, places, automatic, IsOn, only);
		}
		if (option == rdoTwo)
		{
			return Value(cboCellA) < 0 || Value(cboCellB) < 0 ? Failed("Hàng này không có đủ hai số.") : calc.TwoColumns(cellColumn, Value(cboCellA), Ops[Math.Max(cboCellOp.SelectedIndex, 0)], Value(cboCellB), places, automatic, only);
		}
		if (option == rdoStat)
		{
			return calc.StatAbove(cellRow, cellColumn, Stats[Math.Max(cboStat.SelectedIndex, 0)], places, automatic);
		}
		if (option == rdoShare)
		{
			return Value(cboShare) < 0 ? Failed("Hàng này không có số để so với dòng tổng.") : calc.Share(cellColumn, Value(cboShare), places, automatic, only);
		}
		ExpressionResult typed = Core.Calculation.Expression.Evaluate(txtTyped.Text, rdoThousand.IsChecked == true);
		return calc.Typed(cellRow, cellColumn, typed, places, automatic, UpdatePercent(typed));
	}

	/// <summary>Kết quả xem trước cạnh từng phép tính, và phép tính đang chọn.</summary>
	private CalcPlan RecalculateCell(int? places, bool automatic)
	{
		var options = new[] { new { Option = rdoAbove, Result = resAbove }, new { Option = rdoLeft, Result = resLeft }, new { Option = rdoTwo, Result = resTwo }, new { Option = rdoShare, Result = resShare }, new { Option = rdoStat, Result = resStat }, new { Option = rdoTyped, Result = resTyped } };
		RadioButton chosen = options.FirstOrDefault(x => x.Option.IsChecked == true)?.Option ?? rdoTyped;
		foreach (var x in options)
		{
			CalcPlan one = x.Option.IsEnabled && (x.Option != rdoTyped || txtTyped.Text.Trim().Length > 0) ? PlanCell(x.Option, places, automatic, false) : null;
			x.Result.Text = one == null || one.Errors.Count > 0 || one.Writes.Count == 0 ? "" : one.Writes[0].Result;
		}
		pnlTyped.Visibility = chosen == rdoTyped ? Visibility.Visible : Visibility.Collapsed;
		bool canAll = chosen == rdoLeft || chosen == rdoTwo || chosen == rdoShare;
		chkAllRows.Visibility = canAll && !calc.IsTotalRow(cellRow) ? Visibility.Visible : Visibility.Collapsed;
		return PlanCell(chosen, places, automatic, AllRows);
	}

	private bool AllRows => chkAllRows.Visibility == Visibility.Visible && chkAllRows.IsChecked == true;

	/// <summary>Đang tính riêng ô này: người dùng chỉ đích danh nên ghi thẳng, kể cả khi ô đang có số.</summary>
	private bool OnlyCell => tabCell.IsChecked == true && !AllRows;

	private void Cell_Changed(object sender, RoutedEventArgs e)
	{
		if (!ready)
		{
			return;
		}
		if (sender == cboCellA || sender == cboCellB || sender == cboCellOp)
		{
			rdoTwo.IsChecked = true;
		}
		else if (sender == cboShare)
		{
			rdoShare.IsChecked = true;
		}
		else if (sender == cboStat)
		{
			rdoStat.IsChecked = true;
		}
		Forget();
		Recalculate();
		if (sender == rdoTyped)
		{
			Dispatcher.BeginInvoke(new Action(() => txtTyped.Focus()), System.Windows.Threading.DispatcherPriority.Input);
		}
	}

	private void Typed_Changed(object sender, TextChangedEventArgs e) => Recalculate();

	private void Chip_Click(object sender, RoutedEventArgs e)
	{
		string number = (string)((Button)sender).Tag;
		int at = txtTyped.SelectionStart;
		string before = txtTyped.Text.Substring(0, at), after = txtTyped.Text.Substring(at + txtTyped.SelectionLength);
		if (before.Length > 0 && char.IsDigit(before.TrimEnd().LastOrDefault()))
		{
			before = before.TrimEnd() + " + ";                           // bấm liền hai số: hiểu là cộng, sửa được
		}
		txtTyped.Text = before + number + after;
		txtTyped.SelectionStart = (before + number).Length;
		txtTyped.Focus();
	}

	private bool NeedsProduct(int[] product) => calc.Multiply(product[0], product[1], product[2], false, null, true).Writes.Any(w => !w.AlreadyRight);

	private List<Choice> Columns(IEnumerable<int> columns)
	{
		var list = columns.ToList();
		return list.Select(k => new Choice { Value = k, Text = list.Count(x => calc.Headers[x] == calc.Headers[k]) > 1 ? calc.Headers[k] + " (cột " + (k + 1) + ")" : calc.Headers[k] }).ToList();
	}

	private static void Select(ComboBox box, int value) => box.SelectedItem = box.Items.Cast<Choice>().FirstOrDefault(x => x.Value == value);

	private static int Value(ComboBox box) => (box.SelectedItem as Choice)?.Value ?? -1;

	private void FillSources()
	{
		int target = Value(cboRowTarget);
		var sources = Columns(calc.NumberColumns().Where(k => k != target));
		sources.ForEach(x => x.IsChecked = !calc.IsRatioColumn(x.Value));                // không cộng tỷ lệ % vào số tiền
		if (sources.All(x => !x.IsChecked))
		{
			sources.ForEach(x => x.IsChecked = true);
		}
		lstSources.ItemsSource = sources;
	}

	private void Recalculate()
	{
		if (!ready)
		{
			return;
		}
		bool row = tabRow.IsChecked == true, cell = tabCell.IsChecked == true, column = !row && !cell;
		char rowOp = RowOp, colOp = ColOp;
		pnlCell.Visibility = cell ? Visibility.Visible : Visibility.Collapsed;
		pnlRow.Visibility = row ? Visibility.Visible : Visibility.Collapsed;
		pnlColumn.Visibility = column ? Visibility.Visible : Visibility.Collapsed;
		pnlRowSum.Visibility = rowOp == 's' ? Visibility.Visible : Visibility.Collapsed;
		pnlRowTwo.Visibility = "-*/%tp".IndexOf(rowOp) >= 0 ? Visibility.Visible : Visibility.Collapsed;
		cboB.Visibility = rowOp == 'p' ? Visibility.Collapsed : Visibility.Visible;
		txtRowSign.Text = SignText(rowOp);
		pnlRowTyped.Visibility = rowOp == 'f' ? Visibility.Visible : Visibility.Collapsed;
		pnlColTwo.Visibility = "+-/%t".IndexOf(colOp) >= 0 ? Visibility.Visible : Visibility.Collapsed;
		txtColSign.Text = SignText(colOp);
		pnlColTyped.Visibility = colOp == 'f' ? Visibility.Visible : Visibility.Collapsed;
		bool ratioOp = "/%t".IndexOf(rowOp) >= 0 || (rowOp == 'f' && HasRatio(txtRowFormula.Text));
		chkTotal.Visibility = row && rowOp != 'p' && (!ratioOp || calc.LastTotalRow() != null) ? Visibility.Visible : Visibility.Collapsed;
		chkTotal.Content = ratioOp ? "Tính cả dòng tổng cuối bảng" : calc.LastTotalRow() != null ? "Cộng luôn vào dòng tổng cuối bảng" : "Thêm dòng “Tổng cộng” ở cuối bảng";
		int? places = RoundChoices.Places(cboRound.SelectedIndex);
		bool total = chkTotal.IsChecked == true && chkTotal.Visibility == Visibility.Visible, automatic = !roundChosen;
		plan = cell ? RecalculateCell(places, automatic) : row ? PlanRow(places, automatic, total, IsOn) : PlanColumn(places, automatic);
		UpdateSign();
		if (automatic)
		{
			ready = false;
			cboRound.SelectedIndex = RoundChoices.IndexOf(plan.Writes.Count == 0 ? 0 : plan.Writes.Any(w => w.Places == null) ? null : plan.Writes.Max(w => w.Places));
			ready = true;
		}
		lines = plan.Errors.Count > 0 ? new List<Line>() : plan.Writes.Select(w => new Line(w, w.Cell.Text, w == plan.Total ? totalTicked ?? (column ? IsOn(w) : !w.Conflict || plan.Writes.Any(x => x != w && x.Conflict && IsOn(x))) : IsOn(w), w == plan.Total && w.Conflict && RightAfterFix())).ToList();
		lstLines.ItemsSource = lines;
		pnlLines.Visibility = lines.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
		int conflicts = lines.Count(x => x.Write.Conflict), right = lines.Count(x => x.Write.AlreadyRight), fresh = lines.Count - conflicts - right;
		txtSummary.Text = plan.Errors.Count > 0 ? "Chưa tính được:" : conflicts > 0 ? conflicts + " ô đang ghi khác kết quả. Tích vào ô nào thì ô đó mới bị ghi đè."
			: fresh == 0 ? "Mọi số đều đúng, không cần ghi gì." : fresh + " ô sẽ được ghi" + (right > 0 ? ", " + right + " ô đã đúng." : ".");
		txtSummary.Foreground = (Brush)FindResource(plan.Errors.Count > 0 || conflicts > 0 ? "AccentAmberTextBrush" : fresh == 0 ? "SuccessGreenTextBrush" : "TextPrimaryBrush");
		var notes = plan.Errors.Take(6).Concat(plan.Notes.Take(4)).ToList();
		var optional = plan.Errors.Count > 0 ? new List<string>() : plan.Writes.Where(w => w.Optional && !w.AlreadyRight && !ticked.ContainsKey(w.Cell)).Select(w => "«" + calc.Headers[w.Cell.Column] + "»").Distinct().ToList();
		if (optional.Count > 0)
		{
			notes.Add("Cột " + string.Join(", ", optional) + " không tích sẵn vì cộng, trừ cột phần trăm hay đơn giá thường không có nghĩa: tích vào nếu vẫn muốn ghi.");
		}
		if (plan.Errors.Count > 0 && plan.Errors.Any(x => x.Contains("không đọc được")))
		{
			notes.Add("Sửa các ô này rồi tính lại. Add-in không bỏ qua để tránh ra tổng thiếu.");
		}
		if (OnlyCell)
		{
			CalcWrite one = lines.Count > 0 ? lines[0].Write : null;
			lines.ForEach(x => x.IsChecked = !x.Write.AlreadyRight);
			pnlLines.Visibility = Visibility.Collapsed;
			bool waiting = rdoTyped.IsChecked == true && txtTyped.Text.Trim().Length == 0;
			if (one != null)
			{
				txtSummary.Text = one.How + " = " + one.Result + (one.AlreadyRight ? "\nÔ đang ghi đúng số này." : one.Conflict ? "\nGhi sẽ thay “" + one.Cell.Text + "” đang có trong ô." : "");
				txtSummary.Foreground = (Brush)FindResource(one.AlreadyRight ? "SuccessGreenTextBrush" : one.Conflict ? "AccentAmberTextBrush" : "TextPrimaryBrush");
			}
			else if (waiting)
			{
				txtSummary.Text = "Gõ phép tính, ví dụ 1.200.000 x 8,5%, hoặc bấm các số trong bảng.";
				txtSummary.Foreground = (Brush)FindResource("TextSecondaryBrush");
				notes.Clear();
			}
		}
		txtNote.Text = string.Join("\n", notes);
		pnlNote.Visibility = notes.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
		string words = plan.Total == null ? null : CalcText.InWords(plan.Total.Value, options);
		chkWords.IsEnabled = words != null;
		chkWords.ToolTip = words;
		chkWords.Visibility = cell && words == null ? Visibility.Collapsed : Visibility.Visible;
		btnOk.Content = OnlyCell ? "Ghi vào ô này" : "Ghi vào bảng";
		btnOk.IsEnabled = plan.Errors.Count == 0 && (fresh + conflicts > 0 || (chkWords.IsChecked == true && words != null));
	}

	/// <summary>Theo hàng: cột kết quả = phép tính giữa các cột ở mọi dòng số liệu.</summary>
	private CalcPlan PlanRow(int? places, bool automatic, bool total, Func<CalcWrite, bool> chosen)
	{
		int target = Value(cboRowTarget), a = Value(cboA), b = Value(cboB);
		char op = RowOp;
		if (target < 0)
		{
			return Failed("Bảng này chưa có cột nào để ghi kết quả.");
		}
		if (op == 's')
		{
			var sources = lstSources.Items.Cast<Choice>().Where(x => x.IsChecked).Select(x => x.Value).ToList();
			return sources.Count == 0 ? Failed("Chọn ít nhất một cột để cộng.") : calc.SumRows(target, sources, total, places, automatic, chosen);
		}
		if (op == 'f')
		{
			return calc.EachRowTyped(target, txtRowFormula.Text, Names(cboA), total, places, automatic, chosen);
		}
		if (a < 0 || (op != 'p' && b < 0))
		{
			return Failed("Bảng này chưa có đủ cột số để tính.");
		}
		if (target == a || (op != 'p' && target == b))
		{
			return Failed("Cột kết quả phải khác cột đem tính.");
		}
		return op == 'p' ? calc.Share(target, a, places, automatic) : calc.EachRow(target, a, op, b, total, places, automatic, chosen);
	}

	/// <summary>Theo cột: hàng kết quả = phép tính giữa các hàng ở mọi cột số.</summary>
	private CalcPlan PlanColumn(int? places, bool automatic)
	{
		var columns = calc.NumberColumns();
		int target = Value(cboColRow);
		char op = ColOp;
		if (columns.Count == 0)
		{
			return Failed("Bảng này không có cột số nào để tính.");
		}
		if (op == 's')
		{
			return calc.SumColumns(columns, target == NewRow ? null : target, columns.Contains(cellColumn) ? cellColumn : -1, places, automatic);        // -1: «Bằng chữ» theo cột số tiền cuối, không theo cột tỷ lệ, đơn giá
		}
		if (target < 0)
		{
			return Failed("Chọn hàng ghi kết quả.");
		}
		return op == 'f' ? calc.EachColumnTyped(target, txtColFormula.Text, Names(cboRowA), columns, places, automatic)
			: Value(cboRowA) < 0 || Value(cboRowB) < 0 ? Failed("Bảng này chưa có đủ hai hàng để tính.") : calc.EachColumn(target, Value(cboRowA), op, Value(cboRowB), columns, places, automatic);
	}

	/// <summary>Dòng tổng đang ghi đúng nếu mọi ô sai phía trên được sửa: đừng để người dùng tưởng chính dòng tổng sai.</summary>
	private bool RightAfterFix()
	{
		CalcPlan all = tabRow.IsChecked == true ? PlanRow(RoundChoices.Places(cboRound.SelectedIndex), !roundChosen, true, w => true) : null;
		return all?.Total != null && all.Total.AlreadyRight;
	}

	private bool IsOn(CalcWrite write) => ticked.TryGetValue(write.Cell, out bool on) ? on : !write.Conflict && !write.Optional;

	private void Line_Click(object sender, RoutedEventArgs e)
	{
		var line = (Line)((CheckBox)sender).DataContext;
		if (line.Write == plan.Total)
		{
			totalTicked = line.IsChecked;
			return;
		}
		ticked[line.Write.Cell] = line.IsChecked;                    // dòng tổng tính lại theo các ô sẽ ghi
		Recalculate();
	}

	private void Forget()
	{
		ticked.Clear();
		totalTicked = null;
	}

	private static CalcPlan Failed(string error)
	{
		var plan = new CalcPlan();
		plan.Errors.Add(error);
		return plan;
	}

	private void Tab_Changed(object sender, RoutedEventArgs e)
	{
		Forget();
		Recalculate();
	}

	private void Choice_Changed(object sender, RoutedEventArgs e)
	{
		if (ready && sender == cboRound)
		{
			roundChosen = true;
		}
		if (ready && sender != chkWords)
		{
			Forget();
		}
		Recalculate();
	}

	private void RowTarget_Changed(object sender, SelectionChangedEventArgs e)
	{
		if (ready)
		{
			Forget();
			FillSources();
			if (!rowOpChosen)
			{
				GuessRow(null);
			}
			Recalculate();
		}
	}

	private void RowOp_Changed(object sender, SelectionChangedEventArgs e)
	{
		if (!ready)
		{
			return;
		}
		rowOpChosen = true;
		if (RowOp == 'f' && txtRowFormula.Text.Trim().Length == 0)
		{
			txtRowFormula.Text = Prefill(rowOpBefore, (cboA.SelectedItem as Choice)?.Text, (cboB.SelectedItem as Choice)?.Text, lstSources.Items.Cast<Choice>().Where(x => x.IsChecked).Select(x => x.Text));
		}
		rowOpBefore = RowOp;
		Forget();
		Recalculate();
	}

	private void ColOp_Changed(object sender, SelectionChangedEventArgs e)
	{
		if (!ready)
		{
			return;
		}
		colOpChosen = true;
		ready = false;
		FillColumnRows(ColOp);
		ready = true;
		if (ColOp == 'f' && txtColFormula.Text.Trim().Length == 0)
		{
			// cộng các hàng phía trên: điền sẵn tên các hàng số liệu phía trên hàng kết quả
			int target = Value(cboColRow);
			var above = calc.DataRows().Where(r => target == NewRow || r < target).ToList();
			txtColFormula.Text = Prefill(colOpBefore, (cboRowA.SelectedItem as Choice)?.Text, (cboRowB.SelectedItem as Choice)?.Text, bodyRows.Where(x => above.Contains(x.Value)).Select(x => x.Text));
		}
		colOpBefore = ColOp;
		Forget();
		Recalculate();
	}

	private void ColRow_Changed(object sender, SelectionChangedEventArgs e)
	{
		if (!ready)
		{
			return;
		}
		if (!colOpChosen && Value(cboColRow) > 0)
		{
			int row = Value(cboColRow);
			GuessColumn(row, null);
		}
		Forget();
		Recalculate();
	}

	private void Formula_Changed(object sender, TextChangedEventArgs e)
	{
		if (ready)
		{
			Forget();
			Recalculate();
		}
	}

	/// <summary>Bấm tên cột (hàng): đưa «[Tên]» vào công thức ở chỗ con trỏ.</summary>
	private void Name_Click(object sender, RoutedEventArgs e)
	{
		TextBox box = tabRow.IsChecked == true ? txtRowFormula : txtColFormula;
		string name = (string)((Button)sender).Tag;
		int at = box.SelectionStart;
		string before = box.Text.Substring(0, at), after = box.Text.Substring(at + box.SelectionLength);
		char last = before.TrimEnd().LastOrDefault();
		if (char.IsDigit(last) || last == ']' || last == ')')
		{
			before = before.TrimEnd() + " + ";                           // bấm liền hai tên: hiểu là cộng, sửa được
		}
		box.Text = before + name + after;
		box.SelectionStart = (before + name).Length;
		box.Focus();
	}

	private void Unclear_Changed(object sender, RoutedEventArgs e)
	{
		if (ready)
		{
			calc.CommaIsThousand = rdoThousand.IsChecked == true;
			Recalculate();
		}
	}

	private void Ok_Click(object sender, RoutedEventArgs e)
	{
		Writes = lines.Where(x => x.IsChecked && x.CanCheck).Select(x => x.Write).ToList();
		string words = chkWords.IsChecked == true && plan.Total != null ? CalcText.InWords(plan.Total.Value, options) : null;
		Words = words == null ? null : VndAmountReader.FormatParenthetical(words);
		if (Writes.Count == 0 && Words == null)
		{
			txtNote.Text = "Chưa tích ô nào để ghi.";
			pnlNote.Visibility = Visibility.Visible;
			return;
		}
		ExpressionResult typed = Core.Calculation.Expression.Evaluate(txtTyped.Text, rdoThousand.IsChecked == true);
		if (OnlyCell && rdoTyped.IsChecked == true && percentChosen && typed.LooksLikeRatio && !typed.IsPercent)
		{
			settings.Percent = chkPercent.IsChecked == true;
		}
		if (signChosen && plan.Writes.FirstOrDefault(w => w.Ratio) is CalcWrite ratio && calc.SignOf(ratio.Cell.Column) == null)
		{
			settings.TableNoSign = !ratio.Percent;
		}
		settings.TableTotal = chkTotal.IsChecked == true;
		settings.TableWords = chkWords.IsChecked == true;
		settings.Save();
		DialogResult = true;
	}

	private void Close_Click(object sender, RoutedEventArgs e) => Close();

	private void Window_PreviewKeyDown(object sender, KeyEventArgs e)
	{
		if (e.Key == Key.Escape)
		{
			Close();
		}
	}

	private void Header_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
	{
		if (e.LeftButton == MouseButtonState.Pressed)
		{
			DragMove();
		}
	}

	public bool ShowFor(IntPtr owner)
	{
		if (owner != IntPtr.Zero)
		{
			new WindowInteropHelper(this).Owner = owner;
		}
		return ShowDialog() == true;
	}
}
