using System.Collections.Generic;

namespace HnaVB.Core.Models
{
	public class HeaderData
	{
		public string SuperiorAgency { get; set; }

		public string IssuingAgency { get; set; }

		public string DocNumber { get; set; }

		public string Location { get; set; }

		public string DateText { get; set; }

		public bool HasAsterisk { get; set; }

		public string SecurityIndicator { get; set; }

		public string UrgencyIndicator { get; set; }

		public string DispatchSubject { get; set; }

		public bool HasExtractedAgency { get; set; }

		/// <summary>Dòng «Kính gửi» (và các dòng kế tiếp cùng ô) nằm trong bảng tiêu đề có sẵn: bảng dựng lại không có chỗ cho chúng,
		/// phải đặt lại ngay dưới bảng chứ không được bỏ.</summary>
		public List<string> RecipientLines { get; } = new List<string>();

		public HeaderData()
		{
			SuperiorAgency = string.Empty;
			IssuingAgency = string.Empty;
			DocNumber = string.Empty;
			Location = string.Empty;
			DateText = string.Empty;
			HasAsterisk = false;
			SecurityIndicator = string.Empty;
			UrgencyIndicator = string.Empty;
			DispatchSubject = string.Empty;
			HasExtractedAgency = false;
		}

		public bool IsEmpty()
		{
			if (string.IsNullOrEmpty(SuperiorAgency) && string.IsNullOrEmpty(IssuingAgency) && string.IsNullOrEmpty(DocNumber) && string.IsNullOrEmpty(DateText))
			{
				return string.IsNullOrEmpty(DispatchSubject);
			}
			return false;
		}
	}
}
