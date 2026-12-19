using System;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;

namespace HnaVB.Core.Models
{
	public class PageNumberPreset
	{
		private float _sizePt = 14f;

		public float SizePt
		{
			get
			{
				return _sizePt;
			}
			set
			{
				_sizePt = (float)Math.Round(value);
			}
		}

		public PageNumberPosition Position { get; set; }

		public float DistanceFromTopMm { get; set; }

		public bool CenterVerticallyInTopMargin { get; set; }

		public bool HideFirstPage { get; set; }

		/// <summary>Không đánh số trang (bỏ số trang đã có).</summary>
		public bool None { get; set; }

		public string NumberingFormat { get; set; }

		public bool Bold { get; set; }

		public bool Italic { get; set; }

		public string FontName { get; set; }

		public float DistanceFromTopPt => UnitConverter.MmToPt(DistanceFromTopMm);

		public PageNumberPreset()
		{
			SizePt = 14f;
			Position = PageNumberPosition.TopCenter;
			DistanceFromTopMm = 10f;
			HideFirstPage = true;
			NumberingFormat = "Arabic";
			Bold = false;
			Italic = false;
			FontName = "Times New Roman";
		}

		public PageNumberPreset Clone()
		{
			return new PageNumberPreset
			{
				SizePt = SizePt,
				Position = Position,
				DistanceFromTopMm = DistanceFromTopMm,
				CenterVerticallyInTopMargin = CenterVerticallyInTopMargin,
				HideFirstPage = HideFirstPage,
				None = None,
				NumberingFormat = NumberingFormat,
				Bold = Bold,
				Italic = Italic,
				FontName = FontName
			};
		}
	}
}
