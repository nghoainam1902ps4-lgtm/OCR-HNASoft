using System;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace HnaVB.Core.Calculation
{
	/// <summary>Một con số đọc được trong văn bản.</summary>
	public struct ReadNumber
	{
		public decimal Value;

		/// <summary>Cách hiểu thứ hai của số viết mập mờ («1,234»: một phẩy hai ba bốn, hay một nghìn hai trăm ba mươi tư); null = chỉ một cách.</summary>
		public decimal? Other;

		/// <summary>Cách viết cho biết chắc kiểu số: +1 kiểu Việt Nam (chấm hàng nghìn), -1 kiểu Mỹ (phẩy hàng nghìn), 0 không rõ.</summary>
		public int Style;

		/// <summary>Số chữ số lẻ đã viết.</summary>
		public int Places;
	}

	/// <summary>Đọc và viết số kiểu Việt Nam: chấm ngăn hàng nghìn, phẩy ngăn phần lẻ. Không theo cài đặt vùng của Windows.</summary>
	public static class VnNumber
	{
		private static readonly Regex Vietnamese = new Regex(@"^([1-9]\d{0,2}(?:\.\d{3})+)(?:,(\d+))?$");

		private static readonly Regex American = new Regex(@"^([1-9]\d{0,2}(?:,\d{3}){2,})(?:\.(\d+))?$|^([1-9]\d{0,2}(?:,\d{3})+)\.(\d+)$");

		private static readonly Regex Unclear = new Regex(@"^[1-9]\d{0,2},\d{3}$");

		private static readonly Regex Plain = new Regex(@"^(\d+)(?:[.,](\d+))?$");

		private static readonly Regex Spaced = new Regex(@"^[1-9]\d{0,2}(?: \d{3})+(?:,\d+)?$");

		/// <summary>text: chỉ chữ số, chấm, phẩy, khoảng trắng ngăn hàng nghìn.</summary>
		public static bool TryRead(string text, out ReadNumber number)
		{
			number = default;
			text = (text ?? "").Trim();
			if (Spaced.IsMatch(text))
			{
				text = text.Replace(" ", "");
			}
			Match m = Vietnamese.Match(text);
			if (m.Success)
			{
				return Make(m.Groups[1].Value.Replace(".", ""), m.Groups[2].Value, 1, out number);
			}
			m = American.Match(text);
			if (m.Success)
			{
				bool first = m.Groups[1].Success;
				return Make(m.Groups[first ? 1 : 3].Value.Replace(",", ""), m.Groups[first ? 2 : 4].Value, -1, out number);
			}
			bool unclear = Unclear.IsMatch(text);
			m = Plain.Match(text);
			if (!m.Success || !Make(m.Groups[1].Value, m.Groups[2].Value, 0, out number))
			{
				return false;
			}
			if (unclear)
			{
				number.Other = decimal.Parse(text.Replace(",", ""), NumberStyles.None, CultureInfo.InvariantCulture);
			}
			return true;
		}

		private static bool Make(string whole, string fraction, int style, out ReadNumber number)
		{
			number = new ReadNumber { Style = style, Places = fraction.Length };
			return whole.Length + fraction.Length <= 27 && decimal.TryParse(whole + (fraction.Length > 0 ? "." + fraction : ""), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out number.Value);
		}

		/// <summary>1234567.5 → «1.234.567,5»; bỏ các số 0 thừa ở phần lẻ.</summary>
		public static string Format(decimal value)
		{
			string text = Math.Abs(value).ToString("0.############################", CultureInfo.InvariantCulture);
			int dot = text.IndexOf('.');
			string whole = dot < 0 ? text : text.Substring(0, dot);
			var sb = new StringBuilder();
			for (int i = 0; i < whole.Length; i++)
			{
				if (i > 0 && (whole.Length - i) % 3 == 0)
				{
					sb.Append('.');
				}
				sb.Append(whole[i]);
			}
			return (value < 0m ? "-" : "") + sb + (dot < 0 ? "" : "," + text.Substring(dot + 1));
		}

		/// <summary>places: số chữ số lẻ giữ lại; âm: làm tròn tới hàng nghìn (-3)…; null: để nguyên (tối đa 10 chữ số lẻ). Nửa đơn vị làm tròn lên.</summary>
		public static decimal Round(decimal value, int? places)
		{
			if (!(places is int p))
			{
				return Math.Round(value, 10, MidpointRounding.AwayFromZero);
			}
			if (p >= 0)
			{
				return Math.Round(value, p, MidpointRounding.AwayFromZero);
			}
			decimal unit = Enumerable.Repeat(10m, -p).Aggregate(1m, (a, b) => a * b);
			return Math.Round(value / unit, 0, MidpointRounding.AwayFromZero) * unit;
		}

		/// <summary>Làm tròn khi người dùng chưa chọn. Nhân, chia: số từ 1.000 trở lên (thường là tiền) tới hàng đơn vị, số nhỏ giữ hai số lẻ. Cộng, trừ: giữ đúng phần
		/// lẻ đã viết.</summary>
		public static int? DefaultPlaces(decimal value, bool product)
		{
			if (product)
			{
				return Math.Abs(value) >= 1000m ? 0 : 2;
			}
			return value == decimal.Truncate(value) ? 0 : value == Math.Round(value, 2) ? 2 : value == Math.Round(value, 4) ? 4 : (int?)null;
		}
	}
}
