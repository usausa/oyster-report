namespace OysterReport.Tests;

using DocumentFormat.OpenXml.Packaging;

public sealed partial class FeatureTests
{
    //--------------------------------------------------------------------------------
    // Split
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(false, "1-8/1-4 9-16/1-4 17-20/1-4 1-8/5-8 9-16/5-8 17-20/5-8 1-8/9-10 9-16/9-10 17-20/9-10")]
    [InlineData(true, "1-8/1-4 1-8/5-8 1-8/9-10 9-16/1-4 9-16/5-8 9-16/9-10 17-20/1-4 17-20/5-8 17-20/9-10")]
    public void PagingShouldSplitSheetInPageOrder(bool overThenDown, string expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(20, 10, postProcess: document =>
            GetPageSetup(document).PageOrder = overThenDown ? PageOrderValues.OverThenDown : PageOrderValues.DownThenOver);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldSplitSheetInPageOrder)}_{overThenDown}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    [Fact]
    public void PagingShouldFillPageWithVisibleRows()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(20, 1, static sheet => sheet.Rows(3, 10).Hide());

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PagingShouldFillPageWithVisibleRows), stream);

        // Assert
        Assert.Equal("1-2,11-16/1 17-20/1", TestHelper.GetPageCells(pdfBytes));
    }

    [Fact]
    public void PagingShouldPrintRowTallerThanPageOnItsOwnPage()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(3, 1, static sheet =>
        {
            sheet.PageSetup.PaperSize = XLPaperSize.A5Paper;
            sheet.PageSetup.PageOrientation = XLPageOrientation.Landscape;
            sheet.PageSetup.CenterVertically = true;
            sheet.Row(2).Height = 400d;
            sheet.Cell("A2").Style.Fill.BackgroundColor = XLColor.Lime;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PagingShouldPrintRowTallerThanPageOnItsOwnPage), stream);

        // Assert: the row starts at the top margin even though the page is centered
        Assert.Equal("1/1 2/1 3/1", TestHelper.GetPageCells(pdfBytes));
        Assert.Equal(36d, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 2, (0d, 1d, 0d))).Y, 2);
    }

    [Theory]
    [InlineData(false, 668.5d, "1-8/1 9-10/1", 920)]
    [InlineData(false, 669.5d, "1-7/1 8-10/1", 920)]
    [InlineData(true, 667.5d, "1-10/1", 736)]
    [InlineData(true, 668.5d, "1-10/1", 727)]
    public void PagingShouldKeepLastDotsOfPageBlank(bool fitToPage, double bottomMargin, string expected, int expectedColumnWidth)
    {
        // Arrange: eight rows at 100% and ten rows at 80% are 6040 dots, and the margin leaves 6049 dots or less
        using var stream = CreatePagingWorkbook(10, 1, sheet => sheet.PageSetup.Margins.Bottom = bottomMargin / 600d, document =>
        {
            if (fitToPage)
            {
                SetFitToPage(document, 1u, 1u);
            }
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldKeepLastDotsOfPageBlank)}_{fitToPage}_{bottomMargin}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
        Assert.Equal(expectedColumnWidth, GetFirstColumnWidth(pdfBytes));
    }

    //--------------------------------------------------------------------------------
    // Blank page
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(new[] { 2 }, new[] { 1, 3 }, new int[0], "1/1 - 3/1 4/1")]
    [InlineData(new[] { 1, 2 }, new[] { 3 }, new int[0], "- 3/1 4/1")]
    [InlineData(new[] { 1, 2 }, new int[0], new[] { 1, 2 }, "- - 3-4/1")]
    public void PagingShouldPrintBlankPageForHiddenRows(int[] hiddenRows, int[] tallRows, int[] pageBreaks, string expected)
    {
        // Arrange: a tall row does not fit on a page with other rows
        using var stream = CreatePagingWorkbook(4, 1, sheet =>
        {
            sheet.PageSetup.PaperSize = XLPaperSize.A5Paper;
            sheet.PageSetup.PageOrientation = XLPageOrientation.Landscape;
            Array.ForEach(hiddenRows, x => sheet.Row(x).Hide());
            Array.ForEach(tallRows, x => sheet.Row(x).Height = 400d);
            Array.ForEach(pageBreaks, sheet.PageSetup.AddHorizontalPageBreak);
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldPrintBlankPageForHiddenRows)}_{expected}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    [Fact]
    public void PagingShouldPrintBlankPageForHiddenColumn()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(
            1,
            9,
            static sheet =>
            {
                sheet.PageSetup.AddVerticalPageBreak(4);
                sheet.PageSetup.AddVerticalPageBreak(5);
            },
            static document => HideColumns(document, 5));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PagingShouldPrintBlankPageForHiddenColumn), stream);

        // Assert
        Assert.Equal("1/1-4 - 1/6-9", TestHelper.GetPageCells(pdfBytes));
    }

    [Theory]
    [InlineData(null, "1-8/1")]
    [InlineData("Report!$A:$A", "1-8/1")]
    [InlineData("Report!$1:$9", "1-8/1 -")]
    [InlineData("Report!$A$1:$A$9", "1-8/1 -")]
    public void PagingShouldOmitTrailingHiddenRows(string? printArea, string expected)
    {
        // Arrange: the second page has only the hidden row 9
        using var stream = CreatePagingWorkbook(
            9,
            1,
            static sheet =>
            {
                sheet.Row(9).Hide();
                sheet.PageSetup.AddHorizontalPageBreak(8);
            },
            document =>
            {
                if (printArea is not null)
                {
                    SetPrintArea(document, printArea);
                }
            });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldOmitTrailingHiddenRows)}_{printArea}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    [Theory]
    [InlineData(null, null, "1/1 - 20/1 - - - 1/10")]
    [InlineData("A1:J20", null, "1/1 - 20/1 - - - 1/10 - -")]
    [InlineData(null, 2, "1/1 - 20/1 - - - 1/10 - -")]
    public void PagingShouldOmitTrailingBlankPages(string? printArea, int? titleRow, string expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(20, 10, sheet =>
        {
            foreach (var cell in sheet.CellsUsed().Where(static x => x.Address.ToString() is not ("A1" or "A20" or "J1")))
            {
                cell.Clear();
            }

            if (printArea is not null)
            {
                sheet.PageSetup.PrintAreas.Add(printArea);
            }

            if (titleRow is { } row)
            {
                sheet.PageSetup.SetRowsToRepeatAtTop(row, row);
            }
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldOmitTrailingBlankPages)}_{printArea}_{titleRow}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    //--------------------------------------------------------------------------------
    // Scale
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(50u, "1-12/1-7", 460)]
    [InlineData(75u, "1-11/1-6 12/1-6 1-11/7 12/7", 690)]
    [InlineData(120u, "1-7/1-3 8-12/1-3 1-7/4-6 8-12/4-6 1-7/7 8-12/7", 1104)]
    public void PagingShouldApplyScale(uint scale, string expected, int expectedColumnWidth)
    {
        // Arrange: the fit settings have no effect without fitToPage
        using var stream = CreatePagingWorkbook(12, 7, postProcess: document =>
        {
            var setup = GetPageSetup(document);
            setup.Scale = scale;
            setup.FitToWidth = 1u;
            setup.FitToHeight = 1u;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldApplyScale)}_{scale}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
        Assert.Equal(expectedColumnWidth, GetFirstColumnWidth(pdfBytes));
    }

    [Theory]
    [InlineData(0u, 920)]
    [InlineData(5u, 92)]
    [InlineData(500u, 3680)]
    public void PagingShouldLimitScale(uint scale, int expectedColumnWidth)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(2, 1, postProcess: document => GetPageSetup(document).Scale = scale);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldLimitScale)}_{scale}", stream);

        // Assert
        Assert.Equal("1-2/1", TestHelper.GetPageCells(pdfBytes));
        Assert.Equal(expectedColumnWidth, GetFirstColumnWidth(pdfBytes));
    }

    [Theory]
    [InlineData(100u, false, 150d, "1/1 1/2 1/3", 4361)]
    [InlineData(50u, false, 255d, "1/1 1/2 1/3", 4361)]
    [InlineData(50u, false, 150d, "1/1-2 1/3", 3450)]
    [InlineData(100u, true, 150d, "1/1 1/2 1/3", 5175)]
    public void PagingShouldLimitColumnToWidthOfPage(uint scale, bool fitToHeight, double width, string expected, int expectedColumnWidth)
    {
        // Arrange: 4361 dots are between the margins, and the row of 400 points shrinks to 75% on the short page
        using var stream = CreatePagingWorkbook(
            1,
            3,
            sheet =>
            {
                sheet.Cell("B1").Style.Fill.BackgroundColor = XLColor.Lime;
                if (fitToHeight)
                {
                    sheet.Row(1).Height = 400d;
                    sheet.PageSetup.Margins.Bottom = (7016d - 300d - 2275.5d) / 600d;
                }
            },
            document =>
            {
                SetColumns(document, 20d, width, 20d);
                GetPageSetup(document).Scale = scale;
                if (fitToHeight)
                {
                    SetFitToPage(document, 0u, 1u);
                }
            });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldLimitColumnToWidthOfPage)}_{scale}_{fitToHeight}_{width}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
        var column = Assert.Single(Enumerable.Range(1, TestHelper.GetPageCount(pdfBytes)).SelectMany(x => TestHelper.GetFilledRects(pdfBytes, x, (0d, 1d, 0d))));
        Assert.Equal(expectedColumnWidth, (int)Math.Round(column.Width * 600d / 72d));
    }

    [Fact]
    public void PagingShouldNotRenderColumnsWhenMarginsExceedPage()
    {
        // Arrange: the margins exceed the width of the page by 300 dots
        using var stream = CreatePagingWorkbook(1, 2, static sheet => sheet.PageSetup.Margins.Right = 4961.5d / 600d);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PagingShouldNotRenderColumnsWhenMarginsExceedPage), stream);

        // Assert
        Assert.Equal(2, TestHelper.GetPageCount(pdfBytes));
        Assert.Empty(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d)));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("A1:B1")]
    public void PagingShouldAlignTextInLimitedColumn(string? mergedRange)
    {
        // Arrange: the column ends at 559.32 points
        using var stream = CreatePagingWorkbook(
            1,
            2,
            sheet =>
            {
                sheet.Range("A1:B1").Clear();
                sheet.Cell(mergedRange is null ? "B1" : "A1").Value = "Right";
                sheet.Range("A1:B1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
                if (mergedRange is not null)
                {
                    sheet.Range(mergedRange).Merge();
                }
            },
            static document => SetColumns(document, 10d, 150d));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldAlignTextInLimitedColumn)}_{mergedRange}", stream);

        // Assert
        Assert.Equal(557.4d, TestHelper.GetLetters(pdfBytes, 2)[^1].EndBaseLine.X, 0.1d);
    }

    [Theory]
    [InlineData(20, 10, null, null, "1-20/1-10", 386)]
    [InlineData(20, 10, 1u, 0u, "1-18/1-10 19-20/1-10", 432)]
    [InlineData(20, 12, 0u, 1u, "1-20/1-11 1-20/12", 386)]
    [InlineData(20, 12, UInt32.MaxValue, 1u, "1-20/1-11 1-20/12", 386)]
    [InlineData(20, 12, 1u, 1u, "1-20/1-12", 359)]
    [InlineData(2, 2, 1u, 1u, "1-2/1-2", 920)]
    public void PagingShouldFitSheetToPages(int rowCount, int columnCount, uint? width, uint? height, string expected, int expectedColumnWidth)
    {
        // Arrange: the scale has no effect with fitToPage
        using var stream = CreatePagingWorkbook(rowCount, columnCount, postProcess: document =>
        {
            SetFitToPage(document, width, height);
            GetPageSetup(document).Scale = 50u;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldFitSheetToPages)}_{rowCount}x{columnCount}_{width}_{height}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
        Assert.Equal(expectedColumnWidth, GetFirstColumnWidth(pdfBytes));
    }

    [Theory]
    [InlineData(40, 23.65d, "1-40/1", 828)]
    [InlineData(100, 400d, "1-21/1 22-42/1 43-63/1 64-84/1 85-100/1", 92)]
    public void PagingShouldFitRowsToPage(int rowCount, double height, string expected, int expectedColumnWidth)
    {
        // Arrange: rows of 178 dots are 160 dots at 90%, and the scale does not go below 10%
        using var stream = CreatePagingWorkbook(rowCount, 1, sheet => sheet.Rows(1, rowCount).Height = height, static document => SetFitToPage(document, 1u, 1u));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldFitRowsToPage)}_{rowCount}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
        Assert.Equal(expectedColumnWidth, GetFirstColumnWidth(pdfBytes));
    }

    [Theory]
    [InlineData("Report!$A:$A,Report!$C:$D")]
    [InlineData("Report!$A:$A,Report!$50:$200")]
    public void PagingShouldIgnoreRangeWithoutContentWhenFittingToPage(string printArea)
    {
        // Arrange: the ranges without content are larger than the page
        using var stream = CreatePagingWorkbook(2, 1, postProcess: document =>
        {
            SetColumns(document, 20d, 20d, 100d, 100d);
            SetPrintArea(document, printArea);
            SetFitToPage(document, 1u, 1u);
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldIgnoreRangeWithoutContentWhenFittingToPage)}_{printArea}", stream);

        // Assert
        Assert.Equal("1-2/1", TestHelper.GetPageCells(pdfBytes));
        Assert.Equal(920, GetFirstColumnWidth(pdfBytes));
    }

    [Fact]
    public void PagingShouldShrinkRowTallerThanPageWhenFittingToPages()
    {
        // Arrange: the rows are on two pages without shrinking as well
        using var stream = CreatePagingWorkbook(
            2,
            1,
            static sheet =>
            {
                sheet.PageSetup.PaperSize = XLPaperSize.A5Paper;
                sheet.PageSetup.PageOrientation = XLPageOrientation.Landscape;
                sheet.Row(1).Height = 400d;
            },
            static document => SetFitToPage(document, 1u, 2u));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PagingShouldShrinkRowTallerThanPageWhenFittingToPages), stream);

        // Assert
        Assert.Equal("1/1 2/1", TestHelper.GetPageCells(pdfBytes));
        Assert.Equal(874, GetFirstColumnWidth(pdfBytes));
    }

    [Theory]
    [InlineData(false, 708)]
    [InlineData(true, 552)]
    public void PagingShouldReserveTitleRowsWhenFittingToPage(bool hasTitle, int expectedColumnWidth)
    {
        // Arrange: the title rows take their height twice, also on a single page
        using var stream = CreatePagingWorkbook(11, 1, sheet =>
        {
            if (hasTitle)
            {
                sheet.PageSetup.SetRowsToRepeatAtTop(1, 3);
            }
        }, static document => SetFitToPage(document, 1u, 1u));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldReserveTitleRowsWhenFittingToPage)}_{hasTitle}", stream);

        // Assert
        Assert.Equal("1-11/1", TestHelper.GetPageCells(pdfBytes));
        Assert.Equal(expectedColumnWidth, GetFirstColumnWidth(pdfBytes));
    }

    //--------------------------------------------------------------------------------
    // Page break
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(false, null, null, "1-5/1-3 6-13/1-3 14-20/1-3 1-5/4-7 6-13/4-7 14-20/4-7 1-5/8-10 6-13/8-10 14-20/8-10")]
    [InlineData(true, 1u, 0u, "1-5/1-10 6-20/1-10")]
    [InlineData(true, 0u, 1u, "1-20/1-3 1-20/4-10")]
    [InlineData(true, 1u, 1u, "1-20/1-10")]
    public void PagingShouldApplyManualPageBreaks(bool fitToPage, uint? width, uint? height, string expected)
    {
        // Arrange: a direction with a page count ignores its breaks
        using var stream = CreatePagingWorkbook(
            20,
            10,
            static sheet =>
            {
                sheet.PageSetup.AddHorizontalPageBreak(5);
                sheet.PageSetup.AddVerticalPageBreak(3);
            },
            document =>
            {
                if (fitToPage)
                {
                    SetFitToPage(document, width, height);
                }
            });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldApplyManualPageBreaks)}_{fitToPage}_{width}_{height}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    [Fact]
    public void PagingShouldIgnoreAutomaticPageBreaks()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(
            8,
            4,
            static sheet =>
            {
                sheet.PageSetup.AddHorizontalPageBreak(5);
                sheet.PageSetup.AddVerticalPageBreak(3);
            },
            static document =>
            {
                foreach (var pageBreak in TestWorkbookFactory.GetWorksheet(document).Descendants<Break>())
                {
                    pageBreak.ManualPageBreak = null;
                }
            });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PagingShouldIgnoreAutomaticPageBreaks), stream);

        // Assert
        Assert.Equal("1-8/1-4", TestHelper.GetPageCells(pdfBytes));
    }

    [Theory]
    [InlineData(2, null, "1-6/1 7-14/1 15-21/1")]
    [InlineData(5, null, "1-6/1 7-14/1 15-21/1")]
    [InlineData(6, null, "1-5/1 6-13/1 14-21/1")]
    [InlineData(null, 2, "1-4/1 5-12/1 13-19/1")]
    [InlineData(null, 5, "1-4/1 5-12/1 13-19/1")]
    [InlineData(null, 6, "1-8/1 9-16/1 17-19/1")]
    public void PagingShouldMovePageBreakWithRows(int? copiedRow, int? deletedRow, string expected)
    {
        // Arrange: the break stays above the row that it precedes (row 6)
        using var stream = CreatePagingWorkbook(20, 1, static sheet => sheet.PageSetup.AddHorizontalPageBreak(5));
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        if (copiedRow is { } sourceRow)
        {
            sheet.GetRow(sourceRow).InsertCopyBelow();
        }

        if (deletedRow is { } row)
        {
            sheet.DeleteRows(row, row);
        }

        NumberFirstColumn(sheet);
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldMovePageBreakWithRows)}_{copiedRow}_{deletedRow}", workbook);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    //--------------------------------------------------------------------------------
    // Print titles
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(1, 2, "1-8/1 1-2,9-14/1 1-2,15-20/1")]
    [InlineData(3, 4, "1-8/1 3-4,9-14/1 3-4,15-20/1")]
    [InlineData(7, 10, "1-8/1 7-14/1 7-10,15-18/1 7-10,19-20/1")]
    [InlineData(10, 11, "1-8/1 9-16/1 10-11,17-20/1")]
    public void PagingShouldRepeatTitleRows(int firstRow, int lastRow, string expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(20, 1, sheet => sheet.PageSetup.SetRowsToRepeatAtTop(firstRow, lastRow));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldRepeatTitleRows)}_{firstRow}_{lastRow}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    [Fact]
    public void PagingShouldRepeatTitleColumnsAndRows()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(10, 8, static sheet =>
        {
            sheet.PageSetup.SetRowsToRepeatAtTop(1, 1);
            sheet.PageSetup.SetColumnsToRepeatAtLeft(1, 2);
            sheet.Cell("E9").Style.Fill.BackgroundColor = XLColor.Lime;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PagingShouldRepeatTitleColumnsAndRows), stream);

        // Assert
        Assert.Equal("1-8/1-4 1,9-10/1-4 1-8/1-2,5-6 1,9-10/1-2,5-6 1-8/1-2,7-8 1,9-10/1-2,7-8", TestHelper.GetPageCells(pdfBytes));
        AssertRect(256.8d, 126.6d, 110.4d, 90.6d, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 4, (0d, 1d, 0d))));
    }

    [Theory]
    [InlineData(1, null, "1-8/1 3-4,9-14/1 3-4,15-19/1")]
    [InlineData(2, null, "1-8/1 2-4,9-13/1 2-4,14-18/1 2-4,19/1")]
    [InlineData(3, null, "1-8/1 2-3,9-14/1 2-3,15-19/1")]
    [InlineData(null, 1, "1-8/1 1-2,9-14/1 1-2,15-17/1")]
    [InlineData(null, 3, "1-8/1 2,9-15/1 2,16-17/1")]
    public void PagingShouldMoveTitleRowsWithRows(int? copiedRow, int? deletedRow, string expected)
    {
        // Arrange: rows 2 and 3 are the title
        using var stream = CreatePagingWorkbook(18, 1, static sheet => sheet.PageSetup.SetRowsToRepeatAtTop(2, 3));
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        if (copiedRow is { } sourceRow)
        {
            sheet.GetRow(sourceRow).InsertCopyBelow();
        }

        if (deletedRow is { } row)
        {
            sheet.DeleteRows(row, row);
        }

        NumberFirstColumn(sheet);
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PagingShouldMoveTitleRowsWithRows)}_{copiedRow}_{deletedRow}", workbook);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    //--------------------------------------------------------------------------------
    // Helper
    //--------------------------------------------------------------------------------

    // Every cell holds its R1C1 address for TestHelper.GetPageCells; 8 rows and 4 columns fit on the A4 page
    private static MemoryStream CreatePagingWorkbook(int rowCount, int columnCount, Action<IXLWorksheet>? configure = null, Action<SpreadsheetDocument>? postProcess = null) =>
        TestWorkbookFactory.CreateWorkbook(
            workbook =>
            {
                var sheet = workbook.AddWorksheet("Report");
                for (var row = 1; row <= rowCount; row++)
                {
                    sheet.Row(row).Height = 100d;
                    for (var column = 1; column <= columnCount; column++)
                    {
                        sheet.Cell(row, column).Value = $"R{row}C{column}";
                    }
                }

                sheet.Cell("A1").Style.Fill.BackgroundColor = XLColor.Red;
                sheet.PageSetup.PaperSize = XLPaperSize.A4Paper;
                sheet.PageSetup.Margins.Left = 0.5d;
                sheet.PageSetup.Margins.Top = 0.5d;
                sheet.PageSetup.Margins.Right = 0.5d;
                sheet.PageSetup.Margins.Bottom = 0.5d;
                configure?.Invoke(sheet);
            },
            document =>
            {
                TestWorkbookFactory.SetStandardFont(document, "ＭＳ Ｐゴシック", 11d);
                TestWorkbookFactory.SetSheetFormat(document, new SheetFormatProperties { DefaultRowHeight = 13.5d }, new Column { Min = 1, Max = (uint)columnCount, Width = 20d, CustomWidth = true });
                postProcess?.Invoke(document);
            });

    // The cells that are not in the sheet have the same size as the other cells
    private static void HideColumns(SpreadsheetDocument document, params int[] hiddenColumns) =>
        TestWorkbookFactory.SetSheetFormat(
            document,
            new SheetFormatProperties { DefaultRowHeight = 100d, CustomHeight = true },
            Enumerable.Range(1, 10).Select(x => new Column { Min = (uint)x, Max = (uint)x, Width = 20d, CustomWidth = true, Hidden = hiddenColumns.Contains(x) }).ToArray());

    private static void SetColumns(SpreadsheetDocument document, params double[] widths) =>
        TestWorkbookFactory.SetSheetFormat(
            document,
            new SheetFormatProperties { DefaultRowHeight = 13.5d },
            widths.Select(static (x, i) => new Column { Min = (uint)i + 1, Max = (uint)i + 1, Width = x, CustomWidth = true }).ToArray());

    private static PageSetup GetPageSetup(SpreadsheetDocument document) =>
        TestWorkbookFactory.GetWorksheet(document).GetFirstChild<PageSetup>()!;

    private static void SetFitToPage(SpreadsheetDocument document, uint? width, uint? height)
    {
        TestWorkbookFactory.GetWorksheet(document).SheetProperties = new SheetProperties { PageSetupProperties = new PageSetupProperties { FitToPage = true } };
        var setup = GetPageSetup(document);
        setup.FitToWidth = width is null ? null : new DocumentFormat.OpenXml.UInt32Value(width.Value);
        setup.FitToHeight = height is null ? null : new DocumentFormat.OpenXml.UInt32Value(height.Value);
    }

    // In dots (1/600 inch) of the first page
    private static int GetFirstColumnWidth(byte[] pdfBytes) =>
        (int)Math.Round(Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d))).Width * 600d / 72d);

    private static void NumberFirstColumn(TemplateSheet sheet)
    {
        foreach (var row in sheet.UnderlyingSheet.Rows)
        {
            sheet.SetCellValue(row.Index, 1, $"R{row.Index}C1");
        }
    }
}
