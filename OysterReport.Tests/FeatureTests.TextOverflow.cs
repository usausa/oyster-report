namespace OysterReport.Tests;

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

public sealed partial class FeatureTests
{
    private const string OverflowText = "The text of this cell is much wider than its column";

    [Fact]
    public void TextOverflowShouldContinueOnNextPage()
    {
        // Arrange: D1 is the last column of the first page
        using var stream = CreateOverflowWorkbook(static sheet =>
        {
            sheet.Cell("D1").Value = OverflowText;
            sheet.Cell("D1").Style.Fill.BackgroundColor = XLColor.Red;
            sheet.Cell("E2").Value = "Next";
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(TextOverflowShouldContinueOnNextPage), stream);

        // Assert: the next page starts one column to the right
        Assert.Equal([OverflowText, $"{OverflowText}EndNext"], GetPageTexts(pdfBytes));
        Assert.Equal(369.12d, GetTextLeft(pdfBytes, 1), 2);
        Assert.Equal(369.12d - (110.4d * 4), GetTextLeft(pdfBytes, 2), 2);
        Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d)));
        Assert.Empty(TestHelper.GetFilledRects(pdfBytes, 2, (1d, 0d, 0d)));
    }

    [Theory]
    [InlineData("G2", true)]
    [InlineData("H2", false)]
    [InlineData("J2", false)]
    [InlineData("D2:E2", true)]
    [InlineData("F2", true)]
    [InlineData("E3", true)]
    [InlineData("E5", false)]
    public void TextOverflowShouldContinueWhenFirstColumnWithValueIsReached(string address, bool expected)
    {
        // Arrange: the text of D1 ends in column G, and column F, row 3, and the last row are hidden
        using var stream = CreateOverflowWorkbook(
            sheet =>
            {
                sheet.Cell("D1").Value = OverflowText;
                sheet.Range(address).FirstCell().Value = "Next";
                if (address.Contains(':', StringComparison.Ordinal))
                {
                    sheet.Range(address).Merge();
                }

                sheet.Cell("A4").Value = "Total";
                sheet.Cell("E4").Style.Fill.BackgroundColor = XLColor.Red;
                sheet.Row(3).Hide();
                sheet.Row(5).Hide();
            },
            static document => TestWorkbookFactory.SetSheetFormat(
                document,
                new SheetFormatProperties { DefaultRowHeight = 13.5d },
                new Column { Min = 1, Max = 5, Width = 20d, CustomWidth = true },
                new Column { Min = 6, Max = 6, Width = 20d, CustomWidth = true, Hidden = true },
                new Column { Min = 7, Max = 9, Width = 20d, CustomWidth = true }));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldContinueWhenFirstColumnWithValueIsReached)}_{address}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageText(pdfBytes, 2).Contains(OverflowText, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("F1")]
    [InlineData("E1")]
    [InlineData("D1")]
    public void TextOverflowShouldStopAtNextText(string address)
    {
        // Arrange: the text of C1 is as wide as four columns
        using var stream = CreateOverflowWorkbook(sheet =>
        {
            sheet.Cell("C1").Value = OverflowText + OverflowText;
            sheet.Cell(address).Value = "Stop";
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldStopAtNextText)}_{address}", stream);

        // Assert
        Assert.DoesNotContain(OverflowText, TestHelper.GetPageText(pdfBytes, 2), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true, false, true)]
    [InlineData(true, true, false)]
    [InlineData(false, false, false)]
    public void TextOverflowShouldContinueWhenEmptyTextIsReached(bool isEmptyText, bool isAssigned, bool expected)
    {
        // Arrange: a cell that was set to an empty text has no value
        using var stream = CreateOverflowWorkbook(
            static sheet =>
            {
                sheet.Cell("D1").Value = OverflowText;
                sheet.Cell("E2").Style.Fill.BackgroundColor = XLColor.Red;
            },
            document =>
            {
                if (isEmptyText)
                {
                    var cell = document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>().Single(static x => x.CellReference == "E2");
                    cell.DataType = CellValues.String;
                    cell.CellValue = new CellValue(string.Empty);
                }
            });
        using var workbook = new TemplateWorkbook(stream);
        if (isAssigned)
        {
            workbook.Sheets[0].SetCellValue(2, 5, string.Empty);
        }

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldContinueWhenEmptyTextIsReached)}_{isEmptyText}_{isAssigned}", workbook);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageText(pdfBytes, 2).Contains(OverflowText, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("Short", "E2", false)]
    [InlineData("The text ends in the next column", "E2", true)]
    [InlineData("The text ends in the next column", "F2", false)]
    public void TextOverflowShouldContinueWhenTextReachesValue(string text, string address, bool expected)
    {
        // Arrange
        using var stream = CreateOverflowWorkbook(sheet =>
        {
            sheet.Cell("D1").Value = text;
            sheet.Cell(address).Value = "Next";
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldContinueWhenTextReachesValue)}_{text}_{address}", stream);

        // Assert
        Assert.Equal([text, expected ? $"{text}EndNext" : "EndNext"], GetPageTexts(pdfBytes));
    }

    [Theory]
    [InlineData("Short", "Next", false)]
    [InlineData("The text ends in the next column", "Next", true)]
    [InlineData("The text ends in the next column", null, false)]
    public void TextOverflowShouldContinueWhenTextReachesMergedCell(string text, string? value, bool expected)
    {
        // Arrange: C3:F3 continues on the second page
        using var stream = CreateOverflowWorkbook(sheet =>
        {
            sheet.Cell("D1").Value = text;
            sheet.Range("C3:F3").Merge();
            if (value is not null)
            {
                sheet.Cell("C3").Value = value;
            }
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldContinueWhenTextReachesMergedCell)}_{text}_{value}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageText(pdfBytes, 2).Contains(text, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("E3 F4", true)]
    [InlineData("F4 E6", true)]
    [InlineData("F4 E7", false)]
    [InlineData("E1 E2 E3 F3 G3 G4", true)]
    [InlineData("E2 F4", false)]
    [InlineData("F3 E4", true)]
    [InlineData("F3 G4", false)]
    public void TextOverflowShouldContinueWhenTextReachesRegionOfValues(string addresses, bool expected)
    {
        // Arrange: D5 is on the page of rows 4 to 6, and its text ends in column E
        const string text = "The text ends in the next column";
        using var stream = CreateOverflowWorkbook(sheet =>
        {
            sheet.Cell("D5").Value = text;
            sheet.Cell("A8").Value = "End";
            sheet.PageSetup.AddHorizontalPageBreak(3);
            sheet.PageSetup.AddHorizontalPageBreak(6);
            foreach (var address in addresses.Split(' '))
            {
                sheet.Cell(address).Value = "Next";
            }
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldContinueWhenTextReachesRegionOfValues)}_{addresses}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageText(pdfBytes, 5).Contains(text, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(null, OverflowText)]
    [InlineData("H3", "")]
    [InlineData("G3", "")]
    [InlineData("E3", OverflowText)]
    public void TextOverflowShouldContinueWhenTextReachesEndOfWidenedRange(string? address, string expected)
    {
        // Arrange: the text of D1 widens the print range to column G, and the text of D2 ends in column E
        using var stream = CreatePagingWorkbook(1, 4, sheet =>
        {
            sheet.Cell("D1").Value = OverflowText;
            sheet.Cell("D2").Value = "The text ends in the next column";
            if (address is not null)
            {
                sheet.Cell(address).Style.Fill.BackgroundColor = XLColor.Red;
            }
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldContinueWhenTextReachesEndOfWidenedRange)}_{address}", stream);

        // Assert
        Assert.Equal(2, TestHelper.GetPageCount(pdfBytes));
        Assert.Equal(expected, TestHelper.GetPageText(pdfBytes, 2));
    }

    [Theory]
    [InlineData(5, true)]
    [InlineData(6, true)]
    [InlineData(7, false)]
    public void TextOverflowShouldContinueWhenTextReachesEndOfPicture(int column, bool expected)
    {
        // Arrange: the text of D1 ends in column G, and the end of the picture may widen the print range
        using var stream = CreatePagingWorkbook(
            1,
            4,
            static sheet => sheet.Cell("D1").Value = OverflowText,
            document => TestWorkbookFactory.SetDrawing(document, TwoCellAnchor(4, 2, column, 3, Picture("Logo")), OnePxPng));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldContinueWhenTextReachesEndOfPicture)}_{column}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageText(pdfBytes, 2).Contains(OverflowText, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("E5", false, true)]
    [InlineData("E4", false, false)]
    [InlineData("E8", false, false)]
    [InlineData("F5", true, true)]
    [InlineData("E5", true, false)]
    public void TextOverflowShouldContinueWhenTextReachesVisibleValue(string address, bool isHidden, bool expected)
    {
        // Arrange: rows 4 and 8 are hidden, and D6 is on the page of rows 4 to 8 and columns A to D
        const string text = "The text ends in the next column";
        using var stream = CreateOverflowWorkbook(
            sheet =>
            {
                sheet.Cell("D6").Value = text;
                sheet.Cell("H6").Style.Fill.BackgroundColor = XLColor.Red;
                sheet.Cell("A9").Value = "End";
                sheet.Cell(address).Value = "Next";
                sheet.Row(4).Hide();
                sheet.Row(8).Hide();
                sheet.PageSetup.AddHorizontalPageBreak(3);
                sheet.PageSetup.AddHorizontalPageBreak(8);
                sheet.PageSetup.AddVerticalPageBreak(4);
            },
            document => HideColumns(document, isHidden ? [5] : []));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldContinueWhenTextReachesVisibleValue)}_{address}_{isHidden}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageText(pdfBytes, 5).Contains(text, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("C1", null, true)]
    [InlineData("D1", null, false)]
    [InlineData("C1", "C1:C2", false)]
    public void TextOverflowShouldContinueOnlyFromVisibleSingleCell(string address, string? mergedRange, bool expected)
    {
        // Arrange: column D is hidden, and F2 is on the second page
        using var stream = CreateOverflowWorkbook(
            sheet =>
            {
                sheet.Cell(address).Value = OverflowText + OverflowText;
                sheet.Cell("F2").Value = "Next";
                if (mergedRange is not null)
                {
                    sheet.Range(mergedRange).Merge();
                }
            },
            static document => HideColumns(document, 4));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldContinueOnlyFromVisibleSingleCell)}_{address}_{mergedRange}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageText(pdfBytes, 2).Contains(OverflowText, StringComparison.Ordinal));
    }

    [Fact]
    public void TextOverflowShouldEnterPrintAreaFromOutside()
    {
        // Arrange
        using var stream = CreateOverflowWorkbook(static sheet =>
        {
            sheet.Cell("A1").Value = OverflowText;
            sheet.Cell("B2").Value = "Inside";
            sheet.PageSetup.PrintAreas.Add("B1:C2");
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(TextOverflowShouldEnterPrintAreaFromOutside), stream);

        // Assert
        Assert.Equal([$"{OverflowText}Inside"], GetPageTexts(pdfBytes));
        Assert.Equal(36d + 1.92d - 110.4d, GetTextLeft(pdfBytes, 1), 2);
    }

    [Theory]
    [InlineData(XLAlignmentHorizontalValues.Left, null, "1384,4,2070,264")]
    [InlineData(XLAlignmentHorizontalValues.Left, "D1", "1384,4,682,264 2074,4,682,264")]
    [InlineData(XLAlignmentHorizontalValues.Left, "E1", "1384,4,1372,264 2764,4,682,264")]
    [InlineData(XLAlignmentHorizontalValues.Left, "E1:E2", "1384,4,1372,264")]
    [InlineData(XLAlignmentHorizontalValues.Right, null, "4,4,2062,264")]
    [InlineData(XLAlignmentHorizontalValues.Right, "B1", "694,4,682,264 1384,4,682,264")]
    [InlineData(XLAlignmentHorizontalValues.Right, "A1", "4,4,682,264 694,4,1372,264")]
    [InlineData(XLAlignmentHorizontalValues.Center, null, "4,4,2760,264")]
    [InlineData(XLAlignmentHorizontalValues.Center, "B1", "694,4,682,264 1384,4,1380,264")]
    [InlineData(XLAlignmentHorizontalValues.Center, "D1", "4,4,2062,264 2074,4,682,264")]
    [InlineData(XLAlignmentHorizontalValues.Justify, null, "1384,4,682,264")]
    public void TextOverflowShouldBeCutAtNextValue(XLAlignmentHorizontalValues horizontal, string? address, string expected)
    {
        // Arrange: the text of C1 is wider than two columns of 690 dots, and a merged cell stops the text even if it is empty
        using var stream = CreateTextWorkbook(
            cell =>
            {
                var sheet = cell.Worksheet;
                sheet.Cell("B1").Style.Fill.BackgroundColor = XLColor.Red;
                sheet.Cell("D1").Style.Fill.BackgroundColor = XLColor.Red;
                sheet.Cell("C1").Value = "あいうえおかきくけこさしすせそg";
                sheet.Cell("C1").Style.Alignment.Horizontal = horizontal;
                if (address?.Contains(':', StringComparison.Ordinal) == true)
                {
                    sheet.Range(address).Merge();
                }
                else if (address is not null)
                {
                    sheet.Cell(address).Value = "g";
                }
            },
            columnWidth: 15d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextOverflowShouldBeCutAtNextValue)}_{horizontal}_{address}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetClipPositions(pdfBytes));
    }

    [Theory]
    [InlineData("あ", false, false, false, false, "")]
    [InlineData("g", false, false, false, false, "4,4,912,264")]
    [InlineData("あ", true, false, false, false, "4,4,912,264")]
    [InlineData("あ", false, true, false, false, "4,4,912,264")]
    [InlineData("あ", false, false, true, false, "4,4,912,264")]
    [InlineData("あ", false, false, false, true, "")]
    public void TextOverflowShouldNotClipLettersInsideCell(string text, bool isBold, bool isItalic, bool isUnderlined, bool isStrikethrough, string expected)
    {
        // Arrange: the line is taller than the letters, and the underline is below the cell
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = text;
            cell.Style.Font.Bold = isBold;
            cell.Style.Font.Italic = isItalic;
            cell.Style.Font.Underline = isUnderlined ? XLFontUnderlineValues.Single : XLFontUnderlineValues.None;
            cell.Style.Font.Strikethrough = isStrikethrough;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextOverflowShouldNotClipLettersInsideCell)}_{text}_{isBold}_{isItalic}_{isUnderlined}_{isStrikethrough}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetClipPositions(pdfBytes));
    }

    [Fact]
    public void TextOverflowShouldHideLettersInVeryNarrowCell()
    {
        // Arrange: the cell is six dots wide, and the space on each side is four dots
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "あ";
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cell.CellRight().Value = "い";
            },
            static document => SetColumns(document, 0.125d, 20d));

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextOverflowShouldHideLettersInVeryNarrowCell), stream);

        // Assert
        Assert.Equal("4,4,0,264", TestHelper.GetClipPositions(pdfBytes));
    }

    [Theory]
    [InlineData(false, "4,4,912,264", 1)]
    [InlineData(true, "4,4,1840,264", 2)]
    public void TextOverflowShouldStopAtEmptyText(bool isAssigned, string expected, int expectedPages)
    {
        // Arrange: the text of A1 is as wide as three columns, and column C is on the second page
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "あいうえおかきくけこさしすせそたちつてとなにぬねの";
                cell.Worksheet.Cell("B1").Style.Fill.BackgroundColor = XLColor.Red;
                cell.Worksheet.PageSetup.AddVerticalPageBreak(2);
            },
            static document =>
            {
                var cell = TestWorkbookFactory.GetWorksheet(document).Descendants<Cell>().Single(static x => x.CellReference == "B1");
                cell.DataType = CellValues.String;
                cell.CellValue = new CellValue(string.Empty);
            });
        using var workbook = new TemplateWorkbook(stream);
        if (isAssigned)
        {
            workbook.Sheets[0].SetCellValue(1, 2, string.Empty);
        }

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldStopAtEmptyText)}_{isAssigned}", workbook, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        Assert.Equal(expected, TestHelper.GetClipPositions(pdfBytes));
        Assert.Equal(expectedPages, TestHelper.GetPageCount(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentHorizontalValues.Left, 1, "4,4,912,264 4,548,912,264")]
    [InlineData(XLAlignmentHorizontalValues.Right, 3, "4,4,912,264 1844,548,912,264")]
    public void TextOverflowShouldBeCutAtMergedCellWithoutEnd(XLAlignmentHorizontalValues horizontal, int column, string expected)
    {
        // Arrange: row 3 is not in the file
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = "g";
                cell.Style.Alignment.Horizontal = horizontal;
            },
            static document =>
            {
                var styleIndex = TestWorkbookFactory.GetWorksheet(document).Descendants<Cell>().First().StyleIndex!.Value;
                TestWorkbookFactory.SetSheetFormat(document, new SheetFormatProperties { DefaultRowHeight = 36d, CustomHeight = true }, new Column { Min = 1, Max = 3, Width = 20d, CustomWidth = true, Style = styleIndex });
                SetMergedRange(document, "B1:B1048576");
            });
        using var workbook = new TemplateWorkbook(stream);

        // Act
        workbook.Sheets[0].SetCellValue(3, column, "あいうえおかきくけこさ");
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldBeCutAtMergedCellWithoutEnd)}_{horizontal}", workbook, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        Assert.Equal(expected, TestHelper.GetClipPositions(pdfBytes));
    }

    [Theory]
    [InlineData(null, "4,4,1840,264 4,276,912,94")]
    [InlineData("F1", "4,4,912,264 924,4,912,264 4,276,912,94")]
    public void TextOverflowShouldBeCutOnNextPage(string? address, string expected)
    {
        // Arrange: the second page starts in column E, and the text of D1 is as wide as three columns
        using var stream = CreateTextWorkbook(
            cell =>
            {
                var sheet = cell.Worksheet;
                sheet.Cell("D1").Value = "あいうえおかきくけこさしすせそたちつてとなにぬねの";
                sheet.Cell("E2").Value = "g";
                if (address is not null)
                {
                    sheet.Cell(address).Value = "g";
                }
            },
            static document => SetColumns(document, 20d, 20d, 20d, 20d, 20d, 20d, 20d));

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextOverflowShouldBeCutOnNextPage)}_{address}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetClipPositions(pdfBytes, 2));
    }

    [Theory]
    [InlineData("_(@_)", "4,4,1840,264")]
    [InlineData("* @", "4,4,1840,264")]
    [InlineData("@", "4,4,1840,264")]
    public void TextOverflowShouldFollowFormat(string format, string expected)
    {
        // Arrange: the text is wider than A1
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいうえおかきくけこg";
            cell.Style.NumberFormat.Format = format;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextOverflowShouldFollowFormat)}_{format.Length}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetClipPositions(pdfBytes));
    }

    [Theory]
    [InlineData(OverflowText, XLAlignmentHorizontalValues.Left, null, 2)]
    [InlineData(OverflowText, XLAlignmentHorizontalValues.Center, null, 2)]
    [InlineData(OverflowText, XLAlignmentHorizontalValues.Right, null, 1)]
    [InlineData(OverflowText, XLAlignmentHorizontalValues.Left, "Report!$A$1:$D$1", 1)]
    [InlineData(OverflowText, XLAlignmentHorizontalValues.Left, "Report!$1:$1", 2)]
    [InlineData("1111111111111111111", XLAlignmentHorizontalValues.Left, null, 1)]
    [InlineData("11111111111111111111", XLAlignmentHorizontalValues.Left, null, 2)]
    [InlineData("1111111111111111111", XLAlignmentHorizontalValues.Center, null, 1)]
    [InlineData("11111111111111111111", XLAlignmentHorizontalValues.Center, null, 2)]
    public void TextOverflowShouldWidenPrintRange(string text, XLAlignmentHorizontalValues horizontal, string? printArea, int expected)
    {
        // Arrange: D1 is the last column of the sheet and of the first page, and it holds 19 digits
        using var stream = CreatePagingWorkbook(
            1,
            4,
            sheet =>
            {
                sheet.Cell("D1").Value = text;
                sheet.Cell("D1").Style.Alignment.Horizontal = horizontal;
            },
            document =>
            {
                SetColumns(document, 20d, 20d, 20d, 20d, 20d);
                if (printArea is not null)
                {
                    SetPrintArea(document, printArea);
                }
            });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldWidenPrintRange)}_{text.Length}_{horizontal}_{printArea?.Length}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCount(pdfBytes));
    }

    [Theory]
    [InlineData(true, false, null, false, 1)]
    [InlineData(false, true, null, false, 1)]
    [InlineData(false, false, "D1:D2", false, 1)]
    [InlineData(false, false, null, true, 1)]
    [InlineData(false, false, "E1:F1", false, 2)]
    [InlineData(false, false, "E2:E3", false, 2)]
    [InlineData(false, false, null, false, 2)]
    public void TextOverflowShouldWidenPrintRangeOnlyFromVisibleSingleCell(bool isWrapped, bool isShrunk, string? mergedRange, bool isHidden, int expected)
    {
        // Arrange: D2 is the last cell of the sheet
        using var stream = CreatePagingWorkbook(2, 4, sheet =>
        {
            sheet.Cell("D1").Value = OverflowText;
            sheet.Cell("D1").Style.Alignment.WrapText = isWrapped;
            sheet.Cell("D1").Style.Alignment.ShrinkToFit = isShrunk;
            if (mergedRange is not null)
            {
                sheet.Range(mergedRange).Merge();
            }

            if (isHidden)
            {
                sheet.Row(1).Hide();
            }
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldWidenPrintRangeOnlyFromVisibleSingleCell)}_{isWrapped}_{isShrunk}_{mergedRange}_{isHidden}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCount(pdfBytes));
    }

    [Theory]
    [InlineData("あ", 12d, 20d, 1)]
    [InlineData("あ1", 12d, 20d, 2)]
    [InlineData("ああ", 9d, 2d, 1)]
    [InlineData("ああ1", 9d, 2d, 2)]
    public void TextOverflowShouldWidenPrintRangeOnlyWhenTextExceedsColumn(string text, double previousWidth, double nextWidth, int expected)
    {
        // Arrange: F1 is exactly as wide as one letter, and the edge of the first page is at the end of the text without the digit
        using var stream = CreateTextWorkbook(cell => cell.Worksheet.Cell("F1").Value = text, document => SetColumns(document, 20d, 20d, 20d, 20d, previousWidth, 2.25d, nextWidth, 20d));

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextOverflowShouldWidenPrintRangeOnlyWhenTextExceedsColumn)}_{text}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCount(pdfBytes));
    }

    [Theory]
    [InlineData("E1", "Text", false, false, 2)]
    [InlineData("E1", "Text", true, false, 2)]
    [InlineData("E1", "Text", false, true, 2)]
    [InlineData("E1", 1d, false, false, 2)]
    [InlineData("F1", "Text", false, false, 1)]
    public void TextOverflowShouldWidenPrintRangeToEndOfCenteredCells(string address, object value, bool isWrapped, bool isShrunk, int expected)
    {
        // Arrange: D1 and E1 are on different pages
        using var stream = CreatePagingWorkbook(
            1,
            4,
            sheet =>
            {
                sheet.Cell("D1").Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                sheet.Cell("D1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
                sheet.Cell("D1").Style.Alignment.WrapText = isWrapped;
                sheet.Cell("D1").Style.Alignment.ShrinkToFit = isShrunk;
                sheet.Cell(address).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
            },
            static document => SetColumns(document, 20d, 20d, 20d, 20d, 20d, 20d));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldWidenPrintRangeToEndOfCenteredCells)}_{address}_{value}_{isWrapped}_{isShrunk}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCount(pdfBytes));
    }

    [Fact]
    public void TextOverflowShouldNotWidenPrintRangeFromMergedCellToCenteredCells()
    {
        // Arrange: D1 and E1 are on different pages
        using var stream = CreatePagingWorkbook(
            1,
            4,
            static sheet =>
            {
                sheet.Cell("D1").Value = "Text";
                sheet.Range("D1:E1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
                sheet.Range("D1:D2").Merge();
            },
            static document => SetColumns(document, 20d, 20d, 20d, 20d, 20d, 20d));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(TextOverflowShouldNotWidenPrintRangeFromMergedCellToCenteredCells), stream);

        // Assert
        Assert.Equal(1, TestHelper.GetPageCount(pdfBytes));
    }

    [Theory]
    [InlineData(false, "2764,4,920,264", "4,4,920,264 4,276,912,94")]
    [InlineData(true, "2764,4,920,264", "4,4,920,264 4,276,912,94")]
    public void TextOverflowShouldBeCutAtEndOfPageWhenCenteredAcrossCells(bool isWrapped, string expectedFirst, string expectedSecond)
    {
        // Arrange: the text is as wide as D1:E1, and the second page starts in column E
        using var stream = CreateTextWorkbook(
            cell =>
            {
                var sheet = cell.Worksheet;
                sheet.Cell("D1").Value = "あいうえおかきくけこさしすせそたちつて";
                sheet.Cell("D1").Style.Alignment.WrapText = isWrapped;
                sheet.Range("D1:E1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
                sheet.Cell("E2").Value = "g";
            },
            static document => SetColumns(document, 20d, 20d, 20d, 20d, 20d, 20d));

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextOverflowShouldBeCutAtEndOfPageWhenCenteredAcrossCells)}_{isWrapped}", stream);

        // Assert
        Assert.Equal(expectedFirst, TestHelper.GetClipPositions(pdfBytes));
        Assert.Equal(expectedSecond, TestHelper.GetClipPositions(pdfBytes, 2));
    }

    [Theory]
    [InlineData("あいうえお", true, false, 0, true, "あいうえお@-227,254 と@16,356")]
    [InlineData("あいうえおかきくけこさしすせそたちつてとなにぬねの", true, false, 0, true, "あいうえおかきくけこさしすせそたちつて@-871,152 となにぬねの@-273,254 と@16,356")]
    [InlineData("あいうえおかきくけこさしすせそたちつてとなにぬねの", false, true, 0, true, "あいうえおかきくけこさしすせそたちつてとなにぬねの@-896,254 と@16,356")]
    [InlineData(1234567890d, false, false, 0, true, "1234567890@-286,254 と@16,356")]
    [InlineData(true, false, false, 0, true, "TRUE@-116,254 と@16,356")]
    [InlineData("あいうえお", true, false, 90, true, "と@16,356")]
    [InlineData("あいうえお", true, false, 0, false, "")]
    [InlineData(1234567890d, false, false, 0, false, "")]
    [InlineData("あいうえおかきくけこさしすせそたちつてとなにぬねの", true, false, 0, false, "あいうえおかきくけこさしすせそたちつて@-871,152 となにぬねの@-273,254")]
    public void TextOverflowShouldContinueValuesCenteredAcrossCells(object value, bool isWrapped, bool isShrunk, int rotation, bool hasValue, string expected)
    {
        // Arrange: the second page starts in column E
        using var stream = CreateTextWorkbook(
            cell =>
            {
                var sheet = cell.Worksheet;
                sheet.Cell("D1").Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                sheet.Range("D1:E1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
                sheet.Range("D1:E1").Style.Alignment.WrapText = isWrapped;
                sheet.Range("D1:E1").Style.Alignment.ShrinkToFit = isShrunk;
                sheet.Range("D1:E1").Style.Alignment.TextRotation = rotation;
                if (hasValue)
                {
                    sheet.Cell("E2").Value = "と";
                }
            },
            static document => SetColumns(document, 20d, 20d, 20d, 20d, 20d, 20d));

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextOverflowShouldContinueValuesCenteredAcrossCells)}_{value}_{isWrapped}_{isShrunk}_{rotation}_{hasValue}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes, 2));
    }

    [Theory]
    [InlineData("あいうえおかきくけ1", "@", true, false, "と@16,356")]
    [InlineData("あいうえお", "@", false, true, "あいうえお@-226,254 と@16,356")]
    [InlineData(12d, "0_)\"円\"", false, false, "")]
    public void TextOverflowShouldContinueValueCenteredAcrossCellsOnce(object value, string format, bool isItalic, bool isMerged, string expected)
    {
        // Arrange: D1 is on the first page, and the slanted letters reach the second page
        using var stream = CreateTextWorkbook(
            cell =>
            {
                var sheet = cell.Worksheet;
                sheet.Cell("D1").Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                sheet.Cell("D1").Style.NumberFormat.Format = format;
                sheet.Cell("D1").Style.Font.Italic = isItalic;
                sheet.Cell("D1").Style.Alignment.WrapText = isItalic;
                sheet.Range(isItalic ? "D1:D1" : "D1:E1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
                sheet.Cell(isItalic || isMerged ? "E2" : "D2").Value = "と";
                if (isMerged)
                {
                    sheet.Range("D1:E1").Merge();
                }
            },
            static document => SetColumns(document, 20d, 20d, 20d, 20d, 20d, 20d));

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextOverflowShouldContinueValueCenteredAcrossCellsOnce)}_{value}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes, 2));
    }

    [Fact]
    public void TextOverflowShouldKeepPlaceOfMergedTextWhenNextPageIsPrintedFirst()
    {
        // Arrange: the text is centered in D1:E1, and column E is on the first page
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                var sheet = cell.Worksheet;
                sheet.Cell("D1").Value = "あいうえお";
                sheet.Cell("D1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
                sheet.Range("D1:E1").Merge();
                sheet.Cell("E2").Value = "と";
            },
            static document => SetPrintArea(document, "Report!$E$1:$E$2,Report!$A$1:$D$2"));

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextOverflowShouldKeepPlaceOfMergedTextWhenNextPageIsPrintedFirst), stream);

        // Assert
        Assert.Equal("あいうえお@-226,254 と@16,356", TestHelper.GetTextPositions(pdfBytes));
        Assert.Equal("あいうえお@3454,254", TestHelper.GetTextPositions(pdfBytes, 2));
    }

    [Theory]
    [InlineData(null, "あいg@1726,254", "4,4,3672,264")]
    [InlineData("Report!$A$1:$B$1", "あいg@1726,254", "4,4,1840,264")]
    public void TextOverflowShouldKeepPlaceOfTextCenteredAcrossCellsOutsidePrintArea(string? printArea, string expected, string expectedClip)
    {
        // Arrange: the text is centered in A1:D1
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "あいg";
                cell.Worksheet.Range("A1:D1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
            },
            document =>
            {
                if (printArea is not null)
                {
                    SetPrintArea(document, printArea);
                }
            });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextOverflowShouldKeepPlaceOfTextCenteredAcrossCellsOutsidePrintArea)}_{printArea is null}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
        Assert.Equal(expectedClip, TestHelper.GetClipPositions(pdfBytes));
    }

    [Theory]
    [InlineData("日月火水木金土日月", 920, 92)]
    [InlineData("日月火水木金土日月火", 865, 86)]
    public void TextOverflowShouldWidenPrintRangeAtFullScale(string text, int expected, int expectedSize)
    {
        // Arrange: the scale is ignored when the sheet is fit to a page, and the page is four columns wide
        using var stream = CreatePagingWorkbook(
            1,
            4,
            sheet => sheet.Cell("D1").Value = text,
            static document =>
            {
                SetColumns(document, 20d, 20d, 20d, 20d, 20d);
                SetFitToPage(document, 1, 1);
                GetPageSetup(document).Scale = 10;
            });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextOverflowShouldWidenPrintRangeAtFullScale)}_{text.Length}", stream);

        // Assert
        Assert.Equal(expected, GetFirstColumnWidth(pdfBytes));
        Assert.Equal(expectedSize * 0.12d, TestHelper.GetLetters(pdfBytes, 1)[0].PointSize, 2);
    }

    // H1 makes the sheet two pages wide
    private static MemoryStream CreateOverflowWorkbook(Action<IXLWorksheet> configure, Action<SpreadsheetDocument>? postProcess = null) =>
        CreatePagingWorkbook(
            1,
            8,
            sheet =>
            {
                sheet.Range("A1:H1").Clear();
                sheet.Cell("H1").Value = "End";
                configure(sheet);
            },
            postProcess);

    private static double GetTextLeft(byte[] pdfBytes, int pageNumber) =>
        TestHelper.GetLetters(pdfBytes, pageNumber)[0].StartBaseLine.X;
}
