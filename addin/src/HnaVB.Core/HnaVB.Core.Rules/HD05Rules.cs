using System.Collections.Generic;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;

namespace HnaVB.Core.Rules
{
	public static class HD05Rules
	{
		public const string ProfileId = "PROFILE_DANG";

		public const string Name = "Văn bản của Đảng";

		public const string Source = "Hướng dẫn số 05-HD/VPTW ngày 27/5/2026 của Văn phòng Trung ương Đảng";

		public const string Description = "Chuẩn thể thức và kỹ thuật trình bày văn bản của Đảng Cộng sản Việt Nam";

		public static ProfileModel CreateProfile()
		{
			ProfileModel obj = new ProfileModel("PROFILE_DANG", RulePackType.HD05_VPTW, "Văn bản của Đảng", "Hướng dẫn số 05-HD/VPTW ngày 27/5/2026 của Văn phòng Trung ương Đảng", "Chuẩn thể thức và kỹ thuật trình bày văn bản của Đảng Cộng sản Việt Nam")
			{
				Typography = 
				{
					FontName = "Times New Roman",
					BodySizePt = 14f,
					LineSpacingRule = LineSpacingType.Exactly,
					LineSpacingValue = 20f,
					SpacingBeforePt = 0f,
					SpacingAfterPt = 6f,
					FirstLineIndentMm = 10f,
					Alignment = AlignmentType.Justify
				},
				PageSetup = 
				{
					PaperSizeName = "A4",
					Orientation = PaperOrientation.Portrait,
					MarginTopMm = 20f,
					MarginBottomMm = 20f,
					MarginLeftMm = 30f,
					MarginRightMm = 15f,
					DuplexMarginLeftMm = 15f,
					DuplexMarginRightMm = 30f,
					MirrorMargins = false
				},
				PageNumber = 
				{
					SizePt = 14f,
					Position = PageNumberPosition.TopCenter,
					DistanceFromTopMm = 10f,
					HideFirstPage = true
				},
				TablePreset = 
				{
					HeaderFontSizePt = 14f,
					HeaderBold = true,
					BodyFontSizePt = 14f,
					CellPaddingTopMm = 1.5f,
					CellPaddingBottomMm = 1.5f,
					CellPaddingLeftMm = 2f,
					CellPaddingRightMm = 2f
				}
			};
			Dictionary<SemanticRole, ComponentStyle> componentStyles = obj.ComponentStyles;
			componentStyles[SemanticRole.PartyHeader] = new ComponentStyle(SemanticRole.PartyHeader, 15f, bold: true, italic: false, AlignmentType.Center, UnderlineRuleType.SolidFullWidth)
			{
				IsUppercase = true
			};
			componentStyles[SemanticRole.SuperiorAgency] = new ComponentStyle(SemanticRole.SuperiorAgency, 14f, bold: false, italic: false, AlignmentType.Center)
			{
				IsUppercase = true
			};
			componentStyles[SemanticRole.IssuingAgency] = new ComponentStyle(SemanticRole.IssuingAgency, 14f, bold: true, italic: false, AlignmentType.Center)
			{
				IsUppercase = true
			};
			componentStyles[SemanticRole.DocumentNumber] = new ComponentStyle(SemanticRole.DocumentNumber, 14f, bold: false, italic: false, AlignmentType.Center);
			componentStyles[SemanticRole.DocumentDate] = new ComponentStyle(SemanticRole.DocumentDate, 14f, bold: false, italic: true, AlignmentType.Center);
			componentStyles[SemanticRole.DocumentType] = new ComponentStyle(SemanticRole.DocumentType, 15f, bold: true, italic: false, AlignmentType.Center)
			{
				IsUppercase = true,
				FirstLineIndentMm = 0f
			};
			componentStyles[SemanticRole.SubjectExcerpt] = new ComponentStyle(SemanticRole.SubjectExcerpt, 14f, bold: true, italic: false, AlignmentType.Center)
			{
				FirstLineIndentMm = 0f
			};
			componentStyles[SemanticRole.DispatchSubject] = new ComponentStyle(SemanticRole.DispatchSubject, 12f, bold: false, italic: true, AlignmentType.Center);
			componentStyles[SemanticRole.LegalGround] = new ComponentStyle(SemanticRole.LegalGround, 14f, bold: false, italic: false, AlignmentType.Justify)
			{
				Prefix = "- ",
				FirstLineIndentMm = 10f,
				SpacingAfterPt = 6f
			};
			componentStyles[SemanticRole.BodyText] = new ComponentStyle(SemanticRole.BodyText, 14f, bold: false, italic: false, AlignmentType.Justify)
			{
				FirstLineIndentMm = 10f,
				SpacingAfterPt = 6f,
				LineSpacingRule = LineSpacingType.Exactly,
				LineSpacingValue = 20f
			};
			componentStyles[SemanticRole.PartHeader] = new ComponentStyle(SemanticRole.PartHeader, 14f, bold: true, italic: false, AlignmentType.Center);
			componentStyles[SemanticRole.ChapterHeader] = new ComponentStyle(SemanticRole.ChapterHeader, 14f, bold: true, italic: false, AlignmentType.Center);
			componentStyles[SemanticRole.SectionHeader] = new ComponentStyle(SemanticRole.SectionHeader, 14f, bold: true, italic: false, AlignmentType.Center)
			{
				FirstLineIndentMm = 0f,
				SpacingBeforePt = 6f,
				SpacingAfterPt = 6f
			};
			componentStyles[SemanticRole.ArticleTitle] = new ComponentStyle(SemanticRole.ArticleTitle, 14f, bold: true, italic: false, AlignmentType.Justify)
			{
				FirstLineIndentMm = 10f
			};
			componentStyles[SemanticRole.ClauseText] = new ComponentStyle(SemanticRole.ClauseText, 14f, bold: false, italic: false, AlignmentType.Justify)
			{
				FirstLineIndentMm = 10f,
				SpacingAfterPt = 6f,
				LineSpacingRule = LineSpacingType.Exactly,
				LineSpacingValue = 20f
			};
			componentStyles[SemanticRole.PointText] = new ComponentStyle(SemanticRole.PointText, 14f, bold: false, italic: false, AlignmentType.Justify)
			{
				FirstLineIndentMm = 10f,
				SpacingAfterPt = 6f,
				LineSpacingRule = LineSpacingType.Exactly,
				LineSpacingValue = 20f
			};
			componentStyles[SemanticRole.SignAuthority] = new ComponentStyle(SemanticRole.SignAuthority, 14f, bold: true, italic: false, AlignmentType.Center)
			{
				IsUppercase = true
			};
			componentStyles[SemanticRole.SignTitle] = new ComponentStyle(SemanticRole.SignTitle, 14f, bold: false, italic: false, AlignmentType.Center)
			{
				IsUppercase = true
			};
			componentStyles[SemanticRole.SignerName] = new ComponentStyle(SemanticRole.SignerName, 14f, bold: true, italic: false, AlignmentType.Center)
			{
				IsTitleCase = true
			};
			componentStyles[SemanticRole.DirectRecipient] = new ComponentStyle(SemanticRole.DirectRecipient, 14f, bold: false, italic: true, AlignmentType.Center);
			componentStyles[SemanticRole.RecipientHeader] = new ComponentStyle(SemanticRole.RecipientHeader, 14f, bold: false, italic: false, AlignmentType.Left, UnderlineRuleType.SolidFullWidth);
			componentStyles[SemanticRole.RecipientItem] = new ComponentStyle(SemanticRole.RecipientItem, 12f);
			componentStyles[SemanticRole.UrgencyIndicator] = new ComponentStyle(SemanticRole.UrgencyIndicator, 14f, bold: true, italic: false, AlignmentType.Center)
			{
				IsUppercase = true
			};
			componentStyles[SemanticRole.SecurityIndicator] = new ComponentStyle(SemanticRole.SecurityIndicator, 14f, bold: true, italic: false, AlignmentType.Center)
			{
				IsUppercase = true
			};
			componentStyles[SemanticRole.CirculationScope] = new ComponentStyle(SemanticRole.CirculationScope, 12f, bold: true, italic: false, AlignmentType.Center)
			{
				IsUppercase = true
			};
			componentStyles[SemanticRole.ContactInfo] = new ComponentStyle(SemanticRole.ContactInfo, 10f);
			componentStyles[SemanticRole.DraftIndicator] = new ComponentStyle(SemanticRole.DraftIndicator, 14f, bold: false, italic: true, AlignmentType.Center);
			componentStyles[SemanticRole.CreatorSymbol] = new ComponentStyle(SemanticRole.CreatorSymbol, 11f);
			ComponentLayoutDefaults.Apply(obj);
			return obj;
		}
	}
}
