using System;

namespace HnaVB.WordEngine.Interop
{
	/// <summary>Dấu nhận biết add-in ghi vào tài liệu: tên đường kẻ, tiêu đề bảng khối (HNA_…), đầu nhận xét rà soát
	/// ([HNA] ) – để chuẩn hóa lại không chèn trùng và xóa đúng nhận xét của mình.</summary>
	public static class DocMark
	{
		public const string Prefix = "HNA_";

		public const string CommentPrefix = "[HNA] ";

		public static bool Is(object value, string mark)
		{
			return string.Equals(value as string, mark, StringComparison.OrdinalIgnoreCase);
		}

		public static bool IsOwn(string name)
		{
			return name != null && name.StartsWith(Prefix, StringComparison.Ordinal);
		}

		public static bool IsOwnComment(string text)
		{
			return text != null && text.StartsWith(CommentPrefix, StringComparison.OrdinalIgnoreCase);
		}
	}
}
