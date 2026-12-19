using System;
using System.Collections.Generic;
using System.Reflection;
using Microsoft.Office.Interop.Word;
using HnaVB.Core.Common;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;
using HnaVB.Core.Rules;
using HnaVB.WordEngine.Formatters;
using HnaVB.WordEngine.Interop;

namespace HnaVB.WordEngine.Builders
{
	public static class NationalHeaderBuilder
	{
		public static Table InsertOrUpdateHeaderTable(Document doc, ProfileModel profile, AgencyProfile agency, string documentNumber = null, string documentDate = null, bool skipExistingSearch = false)
		{
			if (doc == null || profile == null)
			{
				return null;
			}
			Range comObj = null;
			Table table = null;
			try
			{
				if (profile.PageSetup != null)
				{
					try
					{
						if (Math.Abs(doc.PageSetup.LeftMargin - profile.PageSetup.MarginLeftPt) > 1f || Math.Abs(doc.PageSetup.RightMargin - profile.PageSetup.MarginRightPt) > 1f)
						{
							PageSetupFormatter.ApplyPageSetup(doc, profile);
						}
					}
					catch
					{
					}
				}
				if (!skipExistingSearch)
				{
					Table table2 = HeaderRebuilder.FindExistingHeaderTable(doc);
					if (table2 != null && SignatureRebuilder.HasAtLeastTwoColumns(table2))
					{
						table = table2;
					}
					else if (doc.Tables.Count > 0)
					{
						Table table3 = doc.Tables[1];
						if (table3.Range.Start < 200 && SignatureRebuilder.HasAtLeastTwoColumns(table3))
						{
							string text = table3.Range.Text;
							if (RegexPatterns.NationalHeader.IsMatch(text) || RegexPatterns.PartyHeader.IsMatch(text) || RegexPatterns.YouthUnionHeader.IsMatch(text))
							{
								table = table3;
							}
						}
					}
				}
				if (table != null)
				{
					try
					{
						for (int i = 1; i <= table.Rows.Count; i++)
						{
							for (int j = 1; j <= table.Rows[i].Cells.Count; j++)
							{
								Cell cell = table.Rows[i].Cells[j];
								int num = 0;
								while (cell.Tables.Count > 0 && ++num <= 10)
								{
									try
									{
										cell.Tables[1].Delete();
									}
									catch
									{
										break;
									}
								}
							}
						}
					}
					catch
					{
					}
				}
				else
				{
					object Start = 0;
					object End = 0;
					comObj = doc.Range(ref Start, ref End);
					if (doc.Tables.Count > 0 && comObj.Tables.Count > 0)
					{
						doc.Tables[1].Range.InsertParagraphBefore();
						comObj = doc.Range(ref Start, ref End);
					}
					Tables tables = doc.Tables;
					Range range = comObj;
					object DefaultTableBehavior = Missing.Value;
					object AutoFitBehavior = Missing.Value;
					table = tables.Add(range, 2, 2, ref DefaultTableBehavior, ref AutoFitBehavior);
				}
				int num2 = 0;
				while (table.Rows.Count < 2 && ++num2 <= 5)
				{
					try
					{
						Rows rows = table.Rows;
						object BeforeRow = Type.Missing;
						rows.Add(ref BeforeRow);
					}
					catch
					{
						break;
					}
				}
				float num3 = 468f;
				try
				{
					num3 = doc.PageSetup.PageWidth - doc.PageSetup.LeftMargin - doc.PageSetup.RightMargin;
				}
				catch
				{
				}
				if (num3 < UnitConverter.MmToPt(120f) || num3 > UnitConverter.MmToPt(250f))
				{
					num3 = UnitConverter.MmToPt(165f);
				}
				bool flag = RulePackTraits.UsesOrganizationHeader(profile.RulePack);
				float col2Width;
				float col1Width;
				if (flag)
				{
					float num4 = UnitConverter.MmToPt(80f);
					if (num3 < UnitConverter.MmToPt(160f))
					{
						num4 = UnitConverter.MmToPt(78f);
					}
					col2Width = num4;
					col1Width = num3 - col2Width;
					if (col1Width < UnitConverter.MmToPt(84f))
					{
						col1Width = UnitConverter.MmToPt(84f);
						col2Width = num3 - col1Width;
					}
				}
				else
				{
					float num5 = UnitConverter.MmToPt(106f);
					if (num3 >= UnitConverter.MmToPt(165f))
					{
						col2Width = num5;
						col1Width = num3 - col2Width;
					}
					else if (num3 >= UnitConverter.MmToPt(158f))
					{
						col2Width = UnitConverter.MmToPt(105f);
						col1Width = num3 - col2Width;
					}
					else
					{
						col2Width = UnitConverter.MmToPt(104f);
						col1Width = num3 - col2Width;
					}
				}
				table.Borders.Enable = 0;
				try
				{
					table.Title = "HNA_HeaderTemplate";
				}
				catch
				{
				}
				table.Rows.WrapAroundText = 0;
				table.Rows.LeftIndent = 0f;
				table.Rows.Alignment = WdRowAlignment.wdAlignRowLeft;
				table.Rows.AllowBreakAcrossPages = 0;
				table.PreferredWidthType = WdPreferredWidthType.wdPreferredWidthPoints;
				table.PreferredWidth = col1Width + col2Width;
				table.LeftPadding = 0f;
				table.RightPadding = 0f;
				table.TopPadding = 0f;
				table.BottomPadding = 0f;
				try
				{
					table.AllowAutoFit = false;
					table.AutoFitBehavior(WdAutoFitBehavior.wdAutoFitFixed);
				}
				catch
				{
				}
				Cell cell2 = table.Cell(1, 1);
				Range range2 = cell2.Range;
				RulePackConfig customConfig = profile.CustomConfig;
				int issuingStartIndex = 0;
				List<string> list = ((agency != null) ? agency.GetResolvedHeaderLines(out issuingStartIndex) : new List<string>());
				if (list.Count == 0)
				{
					list.Add(flag ? "TỈNH ỦY..." : "ỦY BAN NHÂN DÂN...");
					issuingStartIndex = 0;
				}
				int upper = HnaVB.Core.Serialization.KieuBridge.BreakAgency(ref list, customConfig);
				if (upper > 0)
				{
					issuingStartIndex = upper < list.Count ? upper : 0;
				}
				ComponentStyle componentStyle = profile.GetComponentStyle(SemanticRole.IssuingAgency);
				float num6 = ((customConfig != null && customConfig.SizeCoQuan > 0f) ? customConfig.SizeCoQuan : ((componentStyle != null && componentStyle.SizePt > 0f) ? componentStyle.SizePt : (flag ? 14f : 13f)));
				ComponentStyle componentStyle2 = profile.GetComponentStyle(SemanticRole.SuperiorAgency);
				float num7 = ((customConfig != null && customConfig.SizeCoQuanCapTren > 0f) ? customConfig.SizeCoQuanCapTren : ((componentStyle2 != null && componentStyle2.SizePt > 0f) ? componentStyle2.SizePt : num6));
				bool flag2 = customConfig?.UppercaseCoQuanCapTren ?? true;
				bool flag3 = customConfig?.UppercaseCoQuan ?? true;
				int num8 = ((customConfig != null) ? (customConfig.BoldCoQuanCapTren ? (-1) : 0) : 0);
				int num9 = ((customConfig != null) ? (customConfig.ItalicCoQuanCapTren ? (-1) : 0) : 0);
				int num10 = ((customConfig == null) ? (-1) : (customConfig.BoldCoQuan ? (-1) : 0));
				int num11 = ((customConfig != null) ? (customConfig.ItalicCoQuan ? (-1) : 0) : 0);
				string a = ((customConfig != null && !string.IsNullOrWhiteSpace(customConfig.AgencySeparatorStyle)) ? customConfig.AgencySeparatorStyle.Trim() : ((!flag) ? "SolidLine" : (RulePackTraits.IsYouthUnion(profile.RulePack) ? "ThreeAsterisks" : "Asterisk")));
				string text2 = (string.Equals(a, "ThreeAsterisks", StringComparison.OrdinalIgnoreCase) ? "***" : (string.Equals(a, "Asterisk", StringComparison.OrdinalIgnoreCase) ? "*" : ((customConfig == null && flag) ? RulePackTraits.GetAgencySeparator(profile.RulePack) : string.Empty)));
				string text3 = ((!string.IsNullOrEmpty(text2)) ? ("\r" + text2) : string.Empty);
				List<string> list2 = new List<string>(list.Count);
				for (int k = 0; k < list.Count; k++)
				{
					bool flag4 = ((k >= issuingStartIndex) ? flag3 : flag2);
					list2.Add(flag4 ? list[k].ToUpperInvariant() : list[k]);
				}
				range2.Text = string.Join("\r", list2.ToArray()) + text3;
				Cell cell3 = table.Cell(1, 2);
				Range range3 = cell3.Range;
				string text4 = ((customConfig != null && !string.IsNullOrWhiteSpace(customConfig.RightHeaderTitle)) ? customConfig.RightHeaderTitle.Trim() : (flag ? RulePackTraits.GetOrganizationHeaderText(profile.RulePack) : "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"));
				bool flag5 = ((customConfig == null) ? (!flag) : (customConfig.HasTieuNgu && !string.IsNullOrWhiteSpace(customConfig.TieuNguText)));
				if (!flag5)
				{
					range3.Text = text4;
				}
				else
				{
					string text5 = ((customConfig != null && !string.IsNullOrWhiteSpace(customConfig.TieuNguText)) ? customConfig.TieuNguText.Trim() : "Độc lập - Tự do - Hạnh phúc");
					range3.Text = text4 + "\r" + text5;
				}
				Cell cell4 = table.Cell(2, 1);
				Range range4 = cell4.Range;
				bool flag6 = RulePackTraits.IsYouthUnion(profile.RulePack);
				string text6 = ((agency != null && !string.IsNullOrEmpty(agency.CodePrefix)) ? agency.CodePrefix : (flag6 ? "ĐTN" : (flag ? "ĐU" : "UBND")));
				string text7 = ((!string.IsNullOrEmpty(documentNumber)) ? documentNumber : (flag6 ? ("Số:     -.../" + text6) : (flag ? ("Số     -" + text6) : ("Số: .../" + text6))));
				range4.Text = text7;
				Cell cell5 = table.Cell(2, 2);
				Range range5 = cell5.Range;
				string text8 = ((agency != null && !string.IsNullOrEmpty(agency.Location)) ? agency.Location : "...");
				DateTime today = DateTime.Today;
				string text9 = ((!string.IsNullOrEmpty(documentDate)) ? documentDate : $"{text8}, ngày {today.Day:D2} tháng {today.Month:D2} năm {today.Year}");
				range5.Text = text9;
				Range range6 = table.Range;
				string name = ((customConfig != null && !string.IsNullOrWhiteSpace(customConfig.FontName)) ? customConfig.FontName : "Times New Roman");
				range6.Font.Name = name;
				range6.Font.Underline = WdUnderline.wdUnderlineNone;
				ParagraphFormat paragraphFormat = range6.ParagraphFormat;
				try
				{
					paragraphFormat.SpaceBeforeAuto = 0;
				}
				catch
				{
				}
				try
				{
					paragraphFormat.SpaceAfterAuto = 0;
				}
				catch
				{
				}
				paragraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
				paragraphFormat.SpaceBefore = 0f;
				paragraphFormat.SpaceAfter = 0f;
				paragraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
				paragraphFormat.FirstLineIndent = 0f;
				paragraphFormat.LeftIndent = 0f;
				paragraphFormat.RightIndent = 0f;
				paragraphFormat.WidowControl = 0;
				paragraphFormat.KeepWithNext = 0;
				paragraphFormat.KeepTogether = 0;
				try
				{
					paragraphFormat.PageBreakBefore = 0;
				}
				catch
				{
				}
				try
				{
					table.Rows[1].HeightRule = WdRowHeightRule.wdRowHeightAuto;
					table.Rows[2].HeightRule = WdRowHeightRule.wdRowHeightAuto;
				}
				catch
				{
				}
				cell2.TopPadding = 0f;
				cell2.BottomPadding = 0f;
				cell2.LeftPadding = 0f;
				cell2.RightPadding = 0f;
				foreach (Paragraph paragraph7 in cell2.Range.Paragraphs)
				{
					try
					{
						paragraph7.Format.SpaceBeforeAuto = 0;
					}
					catch
					{
					}
					try
					{
						paragraph7.Format.SpaceAfterAuto = 0;
					}
					catch
					{
					}
					paragraph7.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					paragraph7.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph7.Format.SpaceBefore = 0f;
					paragraph7.Format.SpaceAfter = 0f;
					paragraph7.Format.FirstLineIndent = 0f;
					paragraph7.Format.LeftIndent = 0f;
					paragraph7.Format.RightIndent = 0f;
				}
				cell3.TopPadding = 0f;
				cell3.BottomPadding = 0f;
				cell3.LeftPadding = 0f;
				cell3.RightPadding = 0f;
				foreach (Paragraph paragraph8 in cell3.Range.Paragraphs)
				{
					try
					{
						paragraph8.Format.SpaceBeforeAuto = 0;
					}
					catch
					{
					}
					try
					{
						paragraph8.Format.SpaceAfterAuto = 0;
					}
					catch
					{
					}
					paragraph8.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					paragraph8.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph8.Format.SpaceBefore = 0f;
					paragraph8.Format.SpaceAfter = 0f;
					paragraph8.Format.FirstLineIndent = 0f;
					paragraph8.Format.LeftIndent = 0f;
					paragraph8.Format.RightIndent = 0f;
				}
				cell4.TopPadding = 0f;
				cell4.BottomPadding = 0f;
				cell4.LeftPadding = 0f;
				cell4.RightPadding = 0f;
				cell5.TopPadding = 0f;
				cell5.BottomPadding = 0f;
				cell5.LeftPadding = 0f;
				cell5.RightPadding = 0f;
				for (int l = 0; l < list.Count && l + 1 <= range2.Paragraphs.Count; l++)
				{
					bool flag7 = l >= issuingStartIndex;
					Font font = range2.Paragraphs[l + 1].Range.Font;
					font.Size = (flag7 ? num6 : num7);
					font.Bold = (flag7 ? num10 : num8);
					font.Italic = (flag7 ? num11 : num9);
				}
				if (!string.IsNullOrEmpty(text3))
				{
					int count = cell2.Range.Paragraphs.Count;
					Paragraph paragraph3 = cell2.Range.Paragraphs[count];
					try
					{
						paragraph3.Format.SpaceBeforeAuto = 0;
					}
					catch
					{
					}
					try
					{
						paragraph3.Format.SpaceAfterAuto = 0;
					}
					catch
					{
					}
					paragraph3.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph3.Format.SpaceBefore = 0f;
					paragraph3.Format.SpaceAfter = 0f;
					if (flag)
					{
						paragraph3.Range.Font.Size = 14f;
						paragraph3.Range.Font.Bold = 0;
					}
					else
					{
						paragraph3.Range.Font.Size = 10f;
						paragraph3.Range.Font.Bold = -1;
					}
				}
				if (!flag5)
				{
					ComponentStyle componentStyle3 = profile.GetComponentStyle(SemanticRole.PartyHeader);
					float size = ((customConfig != null && customConfig.SizeQuocHieu > 0f) ? customConfig.SizeQuocHieu : ((componentStyle3 != null && componentStyle3.SizePt > 0f) ? componentStyle3.SizePt : 15f));
					range3.Font.Size = size;
					range3.Font.Bold = ((customConfig == null) ? (-1) : (customConfig.BoldQuocHieu ? (-1) : 0));
					range3.Font.Italic = ((customConfig != null) ? (customConfig.ItalicQuocHieu ? (-1) : 0) : 0);
				}
				else
				{
					ComponentStyle componentStyle4 = profile.GetComponentStyle(SemanticRole.NationalHeader);
					float size2 = ((customConfig != null && customConfig.SizeQuocHieu > 0f) ? customConfig.SizeQuocHieu : ((componentStyle4 != null && componentStyle4.SizePt > 0f) ? componentStyle4.SizePt : 13f));
					ComponentStyle componentStyle5 = profile.GetComponentStyle(SemanticRole.Motto);
					float size3 = ((customConfig != null && customConfig.SizeTieuNgu > 0f) ? customConfig.SizeTieuNgu : ((componentStyle5 != null && componentStyle5.SizePt > 0f) ? componentStyle5.SizePt : 13f));
					range3.Paragraphs[1].Range.Font.Size = size2;
					range3.Paragraphs[1].Range.Font.Bold = ((customConfig == null) ? (-1) : (customConfig.BoldQuocHieu ? (-1) : 0));
					range3.Paragraphs[1].Range.Font.Italic = ((customConfig != null) ? (customConfig.ItalicQuocHieu ? (-1) : 0) : 0);
					try
					{
						range3.Paragraphs[1].Range.Font.Scaling = 100;
					}
					catch
					{
					}
					if (range3.Paragraphs.Count >= 2)
					{
						range3.Paragraphs[2].Range.Font.Size = size3;
						range3.Paragraphs[2].Range.Font.Bold = ((customConfig == null) ? (-1) : (customConfig.BoldTieuNgu ? (-1) : 0));
						range3.Paragraphs[2].Range.Font.Italic = ((customConfig != null) ? (customConfig.ItalicTieuNgu ? (-1) : 0) : 0);
					}
				}
				ComponentStyle componentStyle6 = profile.GetComponentStyle(SemanticRole.DocumentNumber);
				float size4 = ((componentStyle6 != null && componentStyle6.SizePt > 0f) ? componentStyle6.SizePt : 14f);
				range4.Font.Size = size4;
				range4.Font.Bold = 0;
				try
				{
					range4.ParagraphFormat.SpaceBeforeAuto = 0;
				}
				catch
				{
				}
				try
				{
					range4.ParagraphFormat.SpaceAfterAuto = 0;
				}
				catch
				{
				}
				range4.ParagraphFormat.SpaceBefore = 12f;
				range4.ParagraphFormat.SpaceAfter = 0f;
				foreach (Paragraph paragraph9 in cell4.Range.Paragraphs)
				{
					try
					{
						paragraph9.Format.SpaceBeforeAuto = 0;
					}
					catch
					{
					}
					try
					{
						paragraph9.Format.SpaceAfterAuto = 0;
					}
					catch
					{
					}
					paragraph9.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					paragraph9.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph9.Format.SpaceBefore = 12f;
					paragraph9.Format.SpaceAfter = 0f;
					paragraph9.Format.FirstLineIndent = 0f;
					paragraph9.Format.LeftIndent = 0f;
					paragraph9.Format.RightIndent = 0f;
				}
				ComponentStyle componentStyle7 = profile.GetComponentStyle(SemanticRole.DocumentDate);
				float size5 = ((componentStyle7 != null && componentStyle7.SizePt > 0f) ? componentStyle7.SizePt : ((profile.RulePack == RulePackType.TT68_2023_BQP || flag6) ? 13f : 14f));
				range5.Font.Size = size5;
				range5.Font.Italic = -1;
				range5.Font.Bold = 0;
				try
				{
					range5.ParagraphFormat.SpaceBeforeAuto = 0;
				}
				catch
				{
				}
				try
				{
					range5.ParagraphFormat.SpaceAfterAuto = 0;
				}
				catch
				{
				}
				range5.ParagraphFormat.SpaceBefore = 12f;
				range5.ParagraphFormat.SpaceAfter = 0f;
				foreach (Paragraph paragraph10 in cell5.Range.Paragraphs)
				{
					try
					{
						paragraph10.Format.SpaceBeforeAuto = 0;
					}
					catch
					{
					}
					try
					{
						paragraph10.Format.SpaceAfterAuto = 0;
					}
					catch
					{
					}
					paragraph10.Format.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
					paragraph10.Format.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
					paragraph10.Format.SpaceBefore = 12f;
					paragraph10.Format.SpaceAfter = 0f;
					paragraph10.Format.FirstLineIndent = 0f;
					paragraph10.Format.LeftIndent = 0f;
					paragraph10.Format.RightIndent = 0f;
				}
				try
				{
					if (profile.CustomConfig != null)
					{
						HeaderRebuilder.FormatExistingHeaderTable(table, profile.RulePack, profile);
					}
					else
					{
						HeaderRebuilder.FitColumnsToContent(table, num3, ref col1Width, ref col2Width);
						for (int m = 1; m <= table.Rows.Count; m++)
						{
							if (table.Rows[m].Cells.Count >= 2)
							{
								table.Rows[m].Cells[1].Width = col1Width;
								table.Rows[m].Cells[2].Width = col2Width;
							}
						}
						UnderlineFormatter.EnsureHeaderShapeLines(table, profile.RulePack, col1Width, col2Width, profile);
					}
				}
				catch
				{
				}
				try
				{
					Range range7 = table.Range;
					object Direction = WdCollapseDirection.wdCollapseEnd;
					range7.Collapse(ref Direction);
					if (doc.Paragraphs.Count == 0 || range7.End >= doc.Content.End - 2)
					{
						range7.InsertParagraphAfter();
					}
					if (range7.Paragraphs.Count >= 1 && range7.Tables.Count == 0)
					{
						Paragraph paragraph6 = range7.Paragraphs[1];
						try
						{
							paragraph6.Format.SpaceBeforeAuto = 0;
						}
						catch
						{
						}
						try
						{
							paragraph6.Format.SpaceAfterAuto = 0;
						}
						catch
						{
						}
						if (paragraph6.Format.SpaceBefore < 12f)
						{
							paragraph6.Format.SpaceBefore = 12f;
						}
					}
				}
				catch
				{
				}
				if (!skipExistingSearch)
				{
					try
					{
						WordFormatEngine.SafelyExitTableSelection(doc);
					}
					catch
					{
					}
				}
				return table;
			}
			catch
			{
				return table;
			}
			finally
			{
				ComReleaser.Release(ref comObj);
			}
		}
	}
}
