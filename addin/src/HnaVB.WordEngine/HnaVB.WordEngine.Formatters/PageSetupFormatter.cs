using System;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine.Formatters
{
	public static class PageSetupFormatter
	{
		internal static void ApplyPaperSizeIfNeeded(PageSetup pageSetup, WdPaperSize targetPaper, float targetWidthPt, float targetHeightPt)
		{
			if (pageSetup == null)
			{
				return;
			}
			try
			{
				WdPaperSize paperSize = pageSetup.PaperSize;
				if (paperSize != targetPaper && (paperSize != WdPaperSize.wdPaperCustom || targetPaper == WdPaperSize.wdPaperCustom || !(Math.Abs(pageSetup.PageWidth - targetWidthPt) <= 1f) || !(Math.Abs(pageSetup.PageHeight - targetHeightPt) <= 1f)))
				{
					pageSetup.PaperSize = targetPaper;
				}
			}
			catch
			{
			}
		}

		public static void ApplyPageSetup(Document doc, ProfileModel profile)
		{
			if (doc == null || profile == null)
			{
				return;
			}
			LayoutPreset pageSetup = profile.PageSetup;
			if (pageSetup == null)
			{
				return;
			}
			Sections comObj = null;
			try
			{
				comObj = doc.Sections;
				int count = comObj.Count;
				for (int i = 1; i <= count; i++)
				{
					OperationProgress.Step();
					Section comObj2 = null;
					PageSetup comObj3 = null;
					try
					{
						comObj2 = comObj[i];
						comObj3 = comObj2.PageSetup;
						// Phần sau (phụ lục) đang để ngang thì giữ ngang, dù trong đó là bảng, biểu đồ hay chữ; phần đầu để ngang mà không có bảng
						// mới coi là đặt nhầm và xoay dọc lại.
						bool flag = pageSetup.Orientation == PaperOrientation.Landscape || (comObj3.Orientation == WdOrientation.wdOrientLandscape && (i > 1 || comObj2.Range.Tables.Count > 0));
						string text = (pageSetup.PaperSizeName ?? "A4").Trim().ToUpperInvariant();
						WdPaperSize targetPaper;
						float num;
						float num2;
						if (text == "A5" && (profile.RulePack == RulePackType.HD05_VPTW || profile.RulePack == RulePackType.HD29_TWDTN || string.Equals(pageSetup.PaperSizeName, "A5", StringComparison.OrdinalIgnoreCase)))
						{
							targetPaper = WdPaperSize.wdPaperA5;
							num = 419.53f;
							num2 = 595.28f;
						}
						else if (text == "A3")
						{
							targetPaper = WdPaperSize.wdPaperA3;
							num = 841.89f;
							num2 = 1190.55f;
						}
						else if (text == "LETTER")
						{
							targetPaper = WdPaperSize.wdPaperLetter;
							num = 612f;
							num2 = 792f;
						}
						else
						{
							bool flag2 = false;
							if (profile.RulePack == RulePackType.HD29_TWDTN)
							{
								try
								{
									flag2 = comObj3.PaperSize == WdPaperSize.wdPaperA5;
								}
								catch
								{
								}
							}
							targetPaper = (flag2 ? WdPaperSize.wdPaperA5 : WdPaperSize.wdPaperA4);
							num = (flag2 ? 419.53f : 595.28f);
							num2 = (flag2 ? 595.28f : 841.89f);
						}
						WdOrientation wdOrientation = (flag ? WdOrientation.wdOrientLandscape : WdOrientation.wdOrientPortrait);
						if (comObj3.Orientation != wdOrientation)
						{
							comObj3.Orientation = wdOrientation;
						}
						float num3 = (flag ? num2 : num);
						float num4 = (flag ? num : num2);
						ApplyPaperSizeIfNeeded(comObj3, targetPaper, num3, num4);
						try
						{
							if (Math.Abs(comObj3.PageWidth - num3) > 0.5f)
							{
								comObj3.PageWidth = num3;
							}
							if (Math.Abs(comObj3.PageHeight - num4) > 0.5f)
							{
								comObj3.PageHeight = num4;
							}
						}
						catch
						{
						}
						if (Math.Abs(comObj3.TopMargin - pageSetup.MarginTopPt) > 0.05f)
						{
							comObj3.TopMargin = pageSetup.MarginTopPt;
						}
						if (Math.Abs(comObj3.BottomMargin - pageSetup.MarginBottomPt) > 0.05f)
						{
							comObj3.BottomMargin = pageSetup.MarginBottomPt;
						}
						if (Math.Abs(comObj3.LeftMargin - pageSetup.MarginLeftPt) > 0.05f)
						{
							comObj3.LeftMargin = pageSetup.MarginLeftPt;
						}
						if (Math.Abs(comObj3.RightMargin - pageSetup.MarginRightPt) > 0.05f)
						{
							comObj3.RightMargin = pageSetup.MarginRightPt;
						}
						if (Math.Abs(comObj3.HeaderDistance - pageSetup.HeaderDistancePt) > 0.05f)
						{
							comObj3.HeaderDistance = pageSetup.HeaderDistancePt;
						}
						if (Math.Abs(comObj3.FooterDistance - pageSetup.FooterDistancePt) > 0.05f)
						{
							comObj3.FooterDistance = pageSetup.FooterDistancePt;
						}
						try
						{
							if (Math.Abs(comObj3.Gutter - pageSetup.GutterPt) > 0.05f)
							{
								comObj3.Gutter = pageSetup.GutterPt;
							}
							WdGutterStyle wdGutterStyle = ((pageSetup.GutterPosition == 1) ? WdGutterStyle.wdGutterPosTop : WdGutterStyle.wdGutterPosLeft);
							if (comObj3.GutterPos != wdGutterStyle)
							{
								comObj3.GutterPos = wdGutterStyle;
							}
						}
						catch
						{
						}
						int num5 = (pageSetup.MirrorMargins ? (-1) : 0);
						if (comObj3.MirrorMargins != num5)
						{
							comObj3.MirrorMargins = num5;
						}
						try
						{
							if (!pageSetup.MirrorMargins && comObj3.OddAndEvenPagesHeaderFooter != 0)
							{
								comObj3.OddAndEvenPagesHeaderFooter = 0;
							}
						}
						catch
						{
						}
						int num6 = ((profile.PageNumber != null && profile.PageNumber.HideFirstPage) ? (-1) : 0);
						if (comObj3.DifferentFirstPageHeaderFooter != num6)
						{
							comObj3.DifferentFirstPageHeaderFooter = num6;
						}
						try
						{
							if (comObj3.VerticalAlignment != WdVerticalAlignment.wdAlignVerticalTop)
							{
								comObj3.VerticalAlignment = WdVerticalAlignment.wdAlignVerticalTop;
							}
						}
						catch
						{
						}
						try
						{
							if (comObj3.LayoutMode != WdLayoutMode.wdLayoutModeDefault)
							{
								comObj3.LayoutMode = WdLayoutMode.wdLayoutModeDefault;
							}
						}
						catch
						{
						}
					}
					catch
					{
					}
					finally
					{
						ComReleaser.Release(ref comObj3);
						ComReleaser.Release(ref comObj2);
					}
				}
			}
			catch
			{
			}
			finally
			{
				ComReleaser.Release(ref comObj);
			}
		}
	}
}
