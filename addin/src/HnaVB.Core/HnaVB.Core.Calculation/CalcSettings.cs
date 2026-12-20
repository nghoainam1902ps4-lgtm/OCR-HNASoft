using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace HnaVB.Core.Calculation
{
	public enum InsertMode { Append, Replace, Copy }

	/// <summary>Lựa chọn lần trước của cửa sổ Tính Toán: %APPDATA%\HnaVB\tinh_toan.txt, mỗi dòng «tên=giá trị».</summary>
	public sealed class CalcSettings
	{
		public InsertMode Mode = InsertMode.Append;

		public bool Dong = true, Words = true;

		/// <summary>Lần sau chèn ngay, không hiện cửa sổ.</summary>
		public bool Quick;

		public bool TableTotal = true, TableWords;

		/// <summary>Phép chia ra tỷ lệ thì ghi dạng phần trăm; null = chưa chọn lần nào.</summary>
		public bool? Percent;

		/// <summary>Ghi phần trăm chỉ bằng số, không kèm dấu «%»: trong câu; trong cột mà tiêu đề và các ô không cho biết.</summary>
		public bool NoSign, TableNoSign;

		/// <summary>Chọn sẵn dạng phần trăm cho phép tính này hay không.</summary>
		public bool PercentFor(ExpressionResult r) => r.IsPercent || (r.LooksLikeRatio && Percent == true);

		private static string FilePath => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "HnaVB", "tinh_toan.txt");

		public static CalcSettings Load()
		{
			var s = new CalcSettings();
			try
			{
				if (!File.Exists(FilePath))
				{
					return s;
				}
				var v = new Dictionary<string, string>();
				foreach (string line in File.ReadAllLines(FilePath, Encoding.UTF8))
				{
					int i = line.IndexOf('=');
					if (i > 0)
					{
						v[line.Substring(0, i).Trim()] = line.Substring(i + 1).Trim();
					}
				}
				Func<string, bool, bool> flag = (name, none) => v.TryGetValue(name, out string t) ? t == "1" : none;
				if (v.TryGetValue("cach_chen", out string mode) && Enum.TryParse(mode, out InsertMode m) && Enum.IsDefined(typeof(InsertMode), m))
				{
					s.Mode = m;
				}
				s.Dong = flag("dong", s.Dong);
				s.Words = flag("bang_chu", s.Words);
				s.Quick = flag("chen_ngay", s.Quick);
				s.TableTotal = flag("bang_tong", s.TableTotal);
				s.Percent = v.ContainsKey("phan_tram") ? flag("phan_tram", false) : (bool?)null;
				s.TableWords = flag("bang_bang_chu", s.TableWords);
				s.NoSign = flag("khong_dau_pt", s.NoSign);
				s.TableNoSign = flag("bang_khong_dau_pt", s.TableNoSign);
			}
			catch (Exception)
			{
			}
			return s;
		}

		public void Save()
		{
			try
			{
				Func<bool, string> flag = b => b ? "1" : "0";
				Directory.CreateDirectory(Path.GetDirectoryName(FilePath));
				var lines = new List<string> { "cach_chen=" + Mode, "dong=" + flag(Dong), "bang_chu=" + flag(Words), "chen_ngay=" + flag(Quick), "bang_tong=" + flag(TableTotal), "bang_bang_chu=" + flag(TableWords) };
				if (Percent != null)
				{
					lines.Add("phan_tram=" + flag(Percent.Value));
				}
				if (NoSign)
				{
					lines.Add("khong_dau_pt=1");
				}
				if (TableNoSign)
				{
					lines.Add("bang_khong_dau_pt=1");
				}
				File.WriteAllLines(FilePath, lines, new UTF8Encoding(false));
			}
			catch (Exception)
			{
			}
		}
	}

	/// <summary>Ghép chữ sẽ chèn vào văn bản.</summary>
	public static class CalcText
	{
		/// <summary>Số đồng viết bằng chữ, cách đọc như nút «Đọc Tiền Sang Chữ»; null nếu số lẻ hay quá dài.</summary>
		public static string InWords(decimal value, Common.VndReadingOptions options)
		{
			return value == decimal.Truncate(value) && Common.VndAmountReader.TryConvert(VnNumber.Format(value), options, out string words, out _) ? words : null;
		}

		/// <summary>«95,5%». percent: số đứng trước dấu %.</summary>
		public static string Percent(decimal percent, int? places, bool sign = true) => VnNumber.Format(RoundPercent(percent, places)) + (sign ? "%" : "");

		/// <summary>Phần trăm không làm tròn đến hàng nghìn.</summary>
		public static decimal RoundPercent(decimal percent, int? places) => VnNumber.Round(percent, places < 0 ? 0 : places);

		public static string Compose(decimal value, bool dong, bool words, Common.VndReadingOptions options)
		{
			string text = VnNumber.Format(value) + (dong ? " đồng" : "");
			string spoken = words ? InWords(value, options) : null;
			return spoken == null ? text : text + " " + Common.VndAmountReader.FormatParenthetical(spoken);
		}
	}
}
