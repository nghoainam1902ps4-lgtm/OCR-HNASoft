using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace HnaVB.Core.Calculation
{
	/// <summary>Kết quả một phép tính gõ bằng chữ.</summary>
	public sealed class ExpressionResult
	{
		/// <summary>Lời báo khi không tính được; null = tính được.</summary>
		public string Error;

		public decimal Value;

		/// <summary>Phép tính viết lại theo cách add-in hiểu.</summary>
		public string Reading;

		/// <summary>Số viết mập mờ đầu tiên và hai cách hiểu, khi trong phép tính không có số nào cho biết kiểu viết.</summary>
		public string UnclearText;

		public decimal UnclearFirst, UnclearSecond;

		public bool IsUnclear => UnclearText != null;

		/// <summary>Mức làm tròn khi người dùng chưa chọn.</summary>
		public int? AutoPlaces => VnNumber.DefaultPlaces(Value, (Reading ?? "").IndexOfAny(new[] { '×', '÷', '%', '‰' }) >= 0);

		/// <summary>Phép tính tự nó ra phần trăm: «a : b x 100%», «5% + 3%», hoặc sau dấu «=» đang ghi phần trăm.</summary>
		public bool IsPercent;

		private bool HasDivision => (Reading ?? "").IndexOf('÷') >= 0;

		/// <summary>Viết được thành phần trăm: có phép chia, hoặc tự nó là phần trăm.</summary>
		public bool CanPercent => Error == null && (IsPercent || HasDivision);

		/// <summary>Số đứng trước dấu «%» (95 với 0,95). «a : b x 100» đã nhân sẵn thì giữ nguyên.</summary>
		public decimal PercentValue => HasDivision && Reading.EndsWith("× 100", StringComparison.Ordinal) ? Value : Value * 100m;

		/// <summary>Phép chia ra số nhỏ, có thể là tỷ lệ: cần hỏi hoặc theo lựa chọn đã nhớ. Chia tiền («5.000.000 : 4») thì không.</summary>
		public bool LooksLikeRatio => CanPercent && Math.Abs(PercentValue) < 1000m;

		/// <summary>Phép tính kết thúc bằng dấu «=»; phần đã ghi sau dấu đó (có thể rỗng).</summary>
		public bool HasEquals;

		public string Written = "";

		/// <summary>Độ dài phần phép tính trong chữ gốc (kể cả dấu «=» nếu có), để biết chèn vào đâu.</summary>
		public int Length;
	}

	/// <summary>Số mang tên trong công thức «[Năm nay] − [Năm trước]»: Value là số viết ra (7,5 với 7,5%), Percent: số đó là phần trăm.</summary>
	public struct NamedNumber
	{
		public decimal Value;

		public bool Percent;
	}

	/// <summary>Tính biểu thức viết kiểu văn bản tiếng Việt: «17.350.000 x 8,5%», «(1,2 triệu + 350.000) : 2», «2.000.000 + 10%».</summary>
	public static class Expression
	{
		private enum Kind { Number, Operator, Open, Close }

		private sealed class Token
		{
			public Kind Kind;

			public char Symbol;

			public decimal Value;

			public bool Percent;

			public string Reading;
		}

		private struct Operand
		{
			public decimal Value;

			public bool Percent;
		}

		private static readonly Regex Date = new Regex(@"^\s*\d{1,2}\s*/\s*\d{1,2}\s*/\s*\d{4}\s*$");

		private static readonly Regex NumberText = new Regex(@"\G\d+(?:[.,]\d+)*(?: \d{3}(?![\d.]))*(?:,\d+)?");

		private static readonly Regex Word = new Regex(@"\G[\p{L}₫%‰][\p{L}\p{M}₫]*");

		private static readonly Dictionary<string, decimal> Scales = new Dictionary<string, decimal>
		{
			{ "nghìn", 1000m }, { "ngàn", 1000m }, { "triệu", 1000000m }, { "tỷ", 1000000000m }, { "tỉ", 1000000000m }
		};

		private static readonly HashSet<string> Money = new HashSet<string> { "đồng", "đ", "vnđ", "vnd", "₫" };

		/// <summary>secondReading: số mập mờ («1,234») hiểu theo cách thứ hai (hàng nghìn).</summary>
		public static ExpressionResult Evaluate(string text, bool secondReading = false) => Evaluate(text, secondReading, null);

		/// <summary>names: số của tên viết trong ngoặc vuông «[Năm nay]»; không có tên đó thì báo FormatException. null: ngoặc vuông là ngoặc thường.</summary>
		public static ExpressionResult Evaluate(string text, bool secondReading, Func<string, NamedNumber> names)
		{
			var result = new ExpressionResult();
			try
			{
				string source = (text ?? "").Normalize(NormalizationForm.FormC).Replace('\u00a0', ' ').Replace('\u202f', ' ').Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ').Replace('\v', ' ');
				int equals = source.IndexOf('=');
				string body = equals < 0 ? source : source.Substring(0, equals);
				if (equals >= 0)
				{
					result.HasEquals = true;
					result.Written = source.Substring(equals + 1).Trim();
				}
				result.Length = equals >= 0 ? equals + 1 : body.TrimEnd().Length;
				if (body.Trim().Length == 0)
				{
					return Fail(result, "Chưa có phép tính.");
				}
				if (Date.IsMatch(body))
				{
					return Fail(result, "«" + body.Trim() + "» là ngày tháng, không phải phép chia.");
				}
				var tokens = Read(body, secondReading, result, names);
				int at = 0;
				var reading = new StringBuilder();
				Operand value = Sum(tokens, ref at, reading);
				if (at < tokens.Count)
				{
					return Fail(result, tokens[at].Kind == Kind.Close ? "Thừa dấu đóng ngoặc." : "Thiếu dấu phép tính trước «" + tokens[at].Reading + "».");
				}
				result.Value = value.Value;
				result.Reading = reading.ToString();
				result.IsPercent = value.Percent || (result.Reading.IndexOf('÷') >= 0 && (result.Reading.EndsWith("× 100%", StringComparison.Ordinal) || result.Written.EndsWith("%", StringComparison.Ordinal)));
			}
			catch (FormatException ex)
			{
				return Fail(result, ex.Message);
			}
			catch (DivideByZeroException)
			{
				return Fail(result, "Không chia được cho 0.");
			}
			catch (OverflowException)
			{
				return Fail(result, "Số quá lớn, không tính chính xác được.");
			}
			return result;
		}

		private static ExpressionResult Fail(ExpressionResult result, string error)
		{
			result.Error = error;
			result.UnclearText = null;
			return result;
		}

		private static List<Token> Read(string text, bool secondReading, ExpressionResult result, Func<string, NamedNumber> names)
		{
			var tokens = new List<Token>();
			var unclear = new List<KeyValuePair<Token, ReadNumber>>();
			string unclearText = null;
			int style = 0;
			for (int i = 0; i < text.Length;)
			{
				char c = text[i];
				if (c == ' ')
				{
					i++;
					continue;
				}
				if (c == '[' && names != null)
				{
					int end = text.IndexOf(']', i);
					if (end < 0)
					{
						throw new FormatException("Thiếu dấu «]» sau «" + text.Substring(i) + "».");
					}
					NamedNumber named = names(text.Substring(i + 1, end - i - 1));
					tokens.Add(new Token { Kind = Kind.Number, Value = named.Value, Percent = named.Percent, Symbol = '%' });
					i = end + 1;
					continue;
				}
				if (char.IsDigit(c))
				{
					Match m = NumberText.Match(text, i);
					if (!VnNumber.TryRead(m.Value, out ReadNumber number))
					{
						throw new FormatException("Không đọc được số «" + m.Value + "».");
					}
					var token = new Token { Kind = Kind.Number, Value = number.Value };
					if (number.Other != null)
					{
						unclear.Add(new KeyValuePair<Token, ReadNumber>(token, number));
						unclearText = unclearText ?? m.Value;
					}
					else if (number.Style != 0)
					{
						style = style == 0 || style == number.Style ? number.Style : throw new FormatException("Trong phép tính có số viết kiểu «1.234.567» lẫn số viết kiểu «1,234,567». Viết lại cho cùng một kiểu.");
					}
					tokens.Add(token);
					i += m.Length;
					continue;
				}
				if ((c == 'x' || c == 'X') && tokens.Count > 0 && tokens[tokens.Count - 1].Kind != Kind.Operator && (i + 1 == text.Length || !char.IsLetter(text[i + 1])))
				{
					c = '*';
				}
				if (char.IsLetter(c) || c == '₫' || c == '%' || c == '‰')
				{
					Match m = Word.Match(text, i);
					string word = c == '%' || c == '‰' ? c.ToString() : m.Value;
					Token last = tokens.Count > 0 ? tokens[tokens.Count - 1] : null;
					bool afterNumber = last != null && last.Kind == Kind.Number;
					string lower = word.ToLowerInvariant();
					if (afterNumber && !last.Percent && (word == "%" || word == "‰"))
					{
						last.Percent = true;
						last.Symbol = word[0];
					}
					else if (afterNumber && !last.Percent && Scales.TryGetValue(lower, out decimal scale))
					{
						last.Value *= scale;
						last.Symbol = 's';
						for (int k = 0; k < unclear.Count; k++)
						{
							if (unclear[k].Key == last)
							{
								ReadNumber n = unclear[k].Value;
								n.Other *= scale;
								n.Value *= scale;
								unclear[k] = new KeyValuePair<Token, ReadNumber>(last, n);
							}
						}
					}
					else if (!(last != null && (afterNumber || last.Kind == Kind.Close) && Money.Contains(lower)))
					{
						if (i > 0 && char.IsDigit(text[i - 1]))                      // «4.5OO.000»: chữ O lẫn trong số
						{
							int from = text.LastIndexOf(' ', i) + 1, to = text.IndexOf(' ', i);
							throw new FormatException("Không đọc được số «" + (to < 0 ? text.Substring(from) : text.Substring(from, to - from)) + "»: có chữ lẫn trong số.");
						}
						throw new FormatException("Không hiểu chữ «" + word + "» trong phép tính. Xóa chữ này rồi tính lại.");
					}
					i += word.Length;
					continue;
				}
				switch (c)
				{
				case '+':
					break;
				case '-':
				case '−':
				case '–':
				case '—':
					c = '-';
					break;
				case '*':
				case '×':
				case '✕':
				case '∙':
				case '·':
					c = '*';
					break;
				case '/':
				case ':':
				case '÷':
				case '∶':
					c = '/';
					break;
				case '(':
				case '[':
				case '{':
					tokens.Add(new Token { Kind = Kind.Open, Reading = "(" });
					i++;
					continue;
				case ')':
				case ']':
				case '}':
					tokens.Add(new Token { Kind = Kind.Close, Reading = ")" });
					i++;
					continue;
				case '.':
				case ',':
				case ';':
					if (text.Substring(i).Trim().Length == 1)
					{
						result.Length = i;
						i = text.Length;
						continue;
					}
					throw new FormatException("Có dấu «" + c + "» nằm lẻ trong phép tính.");
				default:
					throw new FormatException("Không hiểu ký tự «" + c + "» trong phép tính.");
				}
				tokens.Add(new Token { Kind = Kind.Operator, Symbol = c, Reading = c == '*' ? "×" : c == '/' ? "÷" : c == '-' ? "−" : "+" });
				i++;
			}
			if (unclear.Count > 0)
			{
				if (style < 0 || (style == 0 && secondReading))
				{
					foreach (var pair in unclear)
					{
						pair.Key.Value = pair.Value.Other.Value;
					}
				}
				if (style == 0)
				{
					result.UnclearText = unclearText;
					result.UnclearFirst = unclear[0].Value.Value;
					result.UnclearSecond = unclear[0].Value.Other.Value;
				}
			}
			foreach (Token token in tokens.Where(t => t.Kind == Kind.Number))
			{
				token.Reading = VnNumber.Format(token.Value) + (token.Percent ? token.Symbol.ToString() : "");
				if (token.Percent)
				{
					token.Value /= token.Symbol == '%' ? 100m : 1000m;
				}
			}
			return tokens;
		}

		private static Operand Sum(List<Token> tokens, ref int at, StringBuilder reading)
		{
			Operand left = Product(tokens, ref at, reading);
			while (at < tokens.Count && tokens[at].Kind == Kind.Operator && (tokens[at].Symbol == '+' || tokens[at].Symbol == '-'))
			{
				Token op = tokens[at++];
				reading.Append(' ').Append(op.Reading).Append(' ');
				Operand right = Product(tokens, ref at, reading);
				if (right.Percent && !left.Percent)
				{
					reading.Append(" của ").Append(VnNumber.Format(VnNumber.Round(left.Value, null)));       // «2.000.000 + 10%»: cộng thêm 10% của 2.000.000
					right.Value *= left.Value;
				}
				left = new Operand { Value = op.Symbol == '+' ? left.Value + right.Value : left.Value - right.Value, Percent = left.Percent && right.Percent };
			}
			return left;
		}

		private static Operand Product(List<Token> tokens, ref int at, StringBuilder reading)
		{
			Operand left = Factor(tokens, ref at, reading);
			while (at < tokens.Count && tokens[at].Kind == Kind.Operator && (tokens[at].Symbol == '*' || tokens[at].Symbol == '/'))
			{
				Token op = tokens[at++];
				reading.Append(' ').Append(op.Reading).Append(' ');
				Operand right = Factor(tokens, ref at, reading);
				left = new Operand { Value = op.Symbol == '*' ? left.Value * right.Value : left.Value / right.Value };
			}
			return left;
		}

		private static Operand Factor(List<Token> tokens, ref int at, StringBuilder reading)
		{
			if (at >= tokens.Count)
			{
				throw new FormatException("Phép tính còn thiếu số ở cuối.");
			}
			Token token = tokens[at++];
			switch (token.Kind)
			{
			case Kind.Number:
				reading.Append(token.Reading);
				return new Operand { Value = token.Value, Percent = token.Percent };
			case Kind.Open:
			{
				reading.Append('(');
				Operand inside = Sum(tokens, ref at, reading);
				if (at >= tokens.Count || tokens[at].Kind != Kind.Close)
				{
					throw new FormatException("Thiếu dấu đóng ngoặc.");
				}
				at++;
				reading.Append(')');
				return inside;
			}
			case Kind.Operator when token.Symbol == '-' || token.Symbol == '+':
			{
				reading.Append(token.Symbol == '-' ? "−" : "");
				Operand value = Factor(tokens, ref at, reading);
				return token.Symbol == '-' ? new Operand { Value = -value.Value, Percent = value.Percent } : value;
			}
			case Kind.Operator:
				throw new FormatException("Thiếu số trước dấu «" + token.Reading + "».");
			default:
				throw new FormatException("Trong ngoặc chưa có số.");
			}
		}
	}
}
