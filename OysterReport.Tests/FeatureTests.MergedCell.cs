namespace OysterReport.Tests;

using DocumentFormat.OpenXml.Packaging;

public sealed partial class FeatureTests
{
    [Fact]
    public void MergedCellShouldRenderTextInHorizontalMerge()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "HorizontalMerge";
            sheet.Range("A1:D1").Merge();
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(MergedCellShouldRenderTextInHorizontalMerge),
            stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("HorizontalMerge", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void MergedCellShouldRenderTextInVerticalMerge()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "VerticalMerge";
            sheet.Range("A1:A4").Merge();
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(MergedCellShouldRenderTextInVerticalMerge),
            stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("VerticalMerge", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void MergedCellShouldRenderTextInRectangularMerge()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("B2").Value = "RectMerge";
            sheet.Range("B2:D4").Merge();
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(MergedCellShouldRenderTextInRectangularMerge),
            stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("RectMerge", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void MergedCellShouldRenderMultipleMergedRanges()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Header";
            sheet.Range("A1:C1").Merge();
            sheet.Cell("A2").Value = "Left";
            sheet.Range("A2:A4").Merge();
            sheet.Cell("B2").Value = "Right";
            sheet.Range("B2:C4").Merge();
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(MergedCellShouldRenderMultipleMergedRanges), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("Header", text, StringComparison.Ordinal);
        Assert.Contains("Left", text, StringComparison.Ordinal);
        Assert.Contains("Right", text, StringComparison.Ordinal);
    }

    [Fact]
    public void MergedCellShouldNotDuplicateTextFromSubCells()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "MergeOwner";
            sheet.Range("A1:C1").Merge();
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(MergedCellShouldNotDuplicateTextFromSubCells),
            stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var count = CountSubstringOccurrences(TestHelper.ExtractAllText(pdfBytes), "MergeOwner");
        Assert.Equal(1, count);
    }

    [Fact]
    public void MergedCellShouldMoveMergeWhenRowWithHorizontalMergeIsCopied()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Title";
            sheet.Cell("A2").Value = "{{Line}}";
            sheet.Range("A2:C2").Merge();
            sheet.Cell("A3").Value = "Footer";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);
        var template = sheet.FindRow("Line");

        var last = template;
        foreach (var value in new[] { "LineA", "LineB" })
        {
            last = template.InsertCopyAfter(last);
            last.ReplacePlaceholder("Line", value);
        }

        template.Delete();

        // Assert — each copied row owns its merged range moved to its own row
        var underlying = sheet.UnderlyingSheet;
        for (var row = 2; row <= 3; row++)
        {
            var owner = underlying.FindCell(row, 1);
            Assert.NotNull(owner);
            Assert.NotNull(owner.Merge);
            Assert.Equal(row, owner.Merge.Range.StartRow);
            Assert.Equal(row, owner.Merge.Range.EndRow);
            Assert.Equal(1, owner.Merge.Range.StartColumn);
            Assert.Equal(3, owner.Merge.Range.EndColumn);
            Assert.Contains(
                underlying.MergedRanges,
                x => (x.Range.StartRow == row) && (x.Range.EndRow == row) && (x.Range.StartColumn == 1) && (x.Range.EndColumn == 3));
        }

        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(MergedCellShouldMoveMergeWhenRowWithHorizontalMergeIsCopied),
            workbook);
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Equal(1, CountSubstringOccurrences(text, "LineA"));
        Assert.Equal(1, CountSubstringOccurrences(text, "LineB"));
    }

    [Fact]
    public void MergedCellShouldBeCopiedWithDetailOfTwoRows()
    {
        // Arrange: A2:A3 is merged in the detail
        using var stream = CreatePagingWorkbook(4, 2, static sheet =>
        {
            sheet.Range("A1:B4").Clear();
            CreateOutlinedMerge(sheet.Range("A2:A3"), XLAlignmentVerticalValues.Center);
            sheet.Cell("A2").Value = "{{Group}}";
            sheet.Cell("B3").Value = "{{Item}}";
            sheet.Cell("B4").Value = "End";
        });
        using var workbook = new TemplateWorkbook(stream);
        var template = workbook.Sheets[0].FindRows("Item");

        // Act
        var last = template;
        foreach (var (group, item) in new[] { ("G1", "I1"), ("G2", "I2") })
        {
            last = template.InsertCopyAfter(last);
            last.ReplacePlaceholder("Group", group);
            last.ReplacePlaceholder("Item", item);
        }

        template.Delete();
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(MergedCellShouldBeCopiedWithDetailOfTwoRows), workbook);

        // Assert
        Assert.Equal(["G1I1G2I2End"], GetPageTexts(pdfBytes));
        Assert.Collection(
            TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d)),
            static x => AssertRect(36d, 126.6d, 110.4d, 90.6d * 2, x),
            static x => AssertRect(36d, 126.6d + (90.6d * 2), 110.4d, 90.6d * 2, x));
        var lines = TestHelper.GetFilledRects(pdfBytes, 1, (0d, 0d, 1d)).Where(static x => x.Width > x.Height).Select(static x => Math.Round((x.Y + (x.Height / 2d) - 126.6d) / 90.6d, 2)).Distinct().Order();
        Assert.Equal([0d, 2d, 4d], lines);
    }

    [Theory]
    [InlineData("A2:A3", 2, 3, 3, "A2:A3 A4:A5", "A2,B2,C2,D2,E2/,B3,C3,D3,E3")]
    [InlineData("B2:C3", 2, 4, 4, "B2:C3 B5:C6", "A2,B2,,D2,E2/A3,,,D3,E3/A4,B4,C4,D4,E4")]
    [InlineData("A2:A3 B3:C3", 2, 3, 3, "A2:A3 B3:C3 A4:A5 B5:C5", "A2,B2,C2,D2,E2/,B3,,D3,E3")]
    [InlineData("A5:A6", 5, 6, 2, "A7:A8 A3:A4", "A5,B5,C5,D5,E5/,B6,C6,D6,E6")]
    [InlineData("A1:A2", 2, 3, 3, "A1:A2", ",B2,C2,D2,E2/A3,B3,C3,D3,E3")]
    [InlineData("A3:A4", 2, 3, 7, "A3:A4", "A2,B2,C2,D2,E2/A3,B3,C3,D3,E3")]
    [InlineData("A5:A8", 3, 3, 4, "A6:A9", "A3,B3,C3,D3,E3")]
    [InlineData("A5:A8", 3, 3, 5, "A5:A9", ",B3,C3,D3,E3")]
    [InlineData("A5:A8", 3, 3, 7, "A5:A9", ",B3,C3,D3,E3")]
    [InlineData("A5:A8", 3, 3, 8, "A5:A8", "A3,B3,C3,D3,E3")]
    [InlineData("A5:A8", 6, 6, 6, "A5:A9", ",B6,C6,D6,E6")]
    [InlineData("A3:A5", 6, 7, 3, "A3:A7", ",B6,C6,D6,E6/,B7,C7,D7,E7")]
    [InlineData("A2:A3 A5:A8", 2, 3, 6, "A2:A3 A5:A10", ",B2,C2,D2,E2/,B3,C3,D3,E3")]
    [InlineData("B3:C3 B5:B8", 3, 3, 6, "B3:C3 B5:B9", "A3,,,D3,E3")]
    [InlineData("B3:C3 C5:C8", 3, 3, 6, "B3:C3 C5:C9", "A3,B3,,D3,E3")]
    [InlineData("A3:D3 B5:C8", 3, 3, 6, "A3:D3 B5:C9", "A3,,,,E3")]
    [InlineData("B3:C3 A5:A8", 3, 3, 6, "B3:C3 A5:A9 B7:C7", ",B3,,D3,E3")]
    [InlineData("B3:C3 D5:D8", 3, 3, 6, "B3:C3 D5:D9 B7:C7", "A3,B3,,,E3")]
    public void MergedCellShouldFollowCopiedRows(string merges, int startRow, int endRow, int afterRow, string expectedMerges, string expectedTexts)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var range = workbook.AddWorksheet("Report").Range("A1:E8");
            range.Style.Fill.BackgroundColor = XLColor.Red;
            foreach (var cell in range.Cells())
            {
                cell.Value = $"{cell.Address}";
            }

            foreach (var merge in merges.Split(' '))
            {
                range.Worksheet.Range(merge).Merge();
            }
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = workbook.Sheets[0];

        // Act
        var copy = sheet.GetRows(startRow, endRow).InsertCopyAfter(sheet.GetRows(afterRow, afterRow));

        // Assert
        var underlying = sheet.UnderlyingSheet;
        Assert.Equal(expectedMerges, String.Join(' ', underlying.MergedRanges.Select(static x => x.Range)));
        Assert.Equal(expectedTexts, String.Join('/', Enumerable.Range(copy.StartRow, copy.RowCount).Select(x => String.Join(',', Enumerable.Range(1, 5).Select(y => sheet.GetCellText(x, y))))));
        Assert.Equal(5 * (8 + copy.RowCount), underlying.Cells.Select(static x => x.Address).Distinct().Count());
        Assert.All(underlying.Cells, x => Assert.Equal(underlying.MergedRanges.SingleOrDefault(y => y.Range.Contains(x.Row, x.Column))?.Range, x.Merge?.Range));
    }

    [Fact]
    public void MergedCellShouldAbsorbCopiedRow()
    {
        // Arrange: B2:B4 and C2:C4 are merged, and the row to copy has no cell in column B
        using var stream = CreatePagingWorkbook(4, 3, static sheet =>
        {
            sheet.Range("A1:C4").Clear();
            CreateOutlinedMerge(sheet.Range("B2:B4"), XLAlignmentVerticalValues.Top);
            CreateOutlinedMerge(sheet.Range("C2:C4"), XLAlignmentVerticalValues.Top);
            sheet.Cell("A1").Value = OverflowText;
            sheet.Cell("C1").Value = "Source";
            sheet.Cell("C1").Style.Fill.BackgroundColor = XLColor.Lime;
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = workbook.Sheets[0];

        // Act
        sheet.GetRow(1).InsertCopyAfter(sheet.GetRow(2));
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(MergedCellShouldAbsorbCopiedRow), workbook);

        // Assert: the merged cells continue in the copied row, and its text stops there
        Assert.Equal([$"{OverflowText}SourceMergedMerged{OverflowText}"], GetPageTexts(pdfBytes));
        Assert.Equal([219.84d, 109.44d], TestHelper.GetClipRects(pdfBytes, 1).Select(static x => Math.Round(x.Width, 2)));
        AssertRect(256.8d, 36d, 110.4d, 90.6d, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (0d, 1d, 0d))));
        Assert.Collection(
            TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d)),
            static x => AssertRect(146.4d, 126.6d, 110.4d, 90.6d * 4, x),
            static x => AssertRect(256.8d, 126.6d, 110.4d, 90.6d * 4, x));
        Assert.Equal((true, true), HasHorizontalLines(pdfBytes, 1, 126.6d, 126.6d + (90.6d * 4)));
        var center = 36d + (90.6d * 2.5d);
        var lines = TestHelper.GetFilledRects(pdfBytes, 1, (0d, 0d, 1d)).Where(x => (x.Y < center) && (x.Y + x.Height > center)).Select(static x => Math.Round((x.X + (x.Width / 2d) - 36d) / 110.4d, 2)).Distinct().Order();
        Assert.Equal([1d, 2d, 3d], lines);
    }

    [Theory]
    [InlineData("2", 2, "ABA", false, true)]
    [InlineData("4", 2, "ABMergedA", true, false)]
    [InlineData("4,2", 1, "ABA", false, false)]
    public void MergedCellShouldKeepFormatWhenRowsAreDeletedAfterCopy(string deletedRows, int expectedRows, string expectedText, bool expectedTop, bool expectedBottom)
    {
        // Arrange: B2:B3 is merged, and grows to B2:B4
        using var stream = CreatePagingWorkbook(3, 2, static sheet =>
        {
            sheet.Range("A1:B3").Clear();
            CreateOutlinedMerge(sheet.Range("B2:B3"), XLAlignmentVerticalValues.Top);
            sheet.Cell("A1").Value = "A";
            sheet.Cell("B1").Value = "B";
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = workbook.Sheets[0];

        // Act
        sheet.GetRow(1).InsertCopyAfter(sheet.GetRow(2));
        foreach (var row in deletedRows.Split(','))
        {
            sheet.GetRow(Int32.Parse(row, CultureInfo.InvariantCulture)).Delete();
        }

        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(MergedCellShouldKeepFormatWhenRowsAreDeletedAfterCopy)}_{deletedRows}", workbook);

        // Assert
        Assert.Equal([expectedText], GetPageTexts(pdfBytes));
        AssertRect(146.4d, 126.6d, 110.4d, 90.6d * expectedRows, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d))));
        Assert.Equal((expectedTop, expectedBottom), HasHorizontalLines(pdfBytes, 1, 126.6d, 126.6d + (90.6d * expectedRows)));
        Assert.Equal((true, true), HasVerticalLines(pdfBytes, 1, 146.4d, 256.8d));
    }

    [Fact]
    public void MergedCellShouldKeepTextWhenTemplateRowIsDeleted()
    {
        // Arrange: A1:A2 begins at the row to copy
        using var stream = CreatePagingWorkbook(2, 2, static sheet =>
        {
            sheet.Range("A1:A2").Clear();
            CreateOutlinedMerge(sheet.Range("A1:A2"), XLAlignmentVerticalValues.Top);
        });
        using var workbook = new TemplateWorkbook(stream);
        var template = workbook.Sheets[0].GetRow(1);

        // Act
        template.InsertCopyBelow().InsertCopyBelow();
        template.Delete();
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(MergedCellShouldKeepTextWhenTemplateRowIsDeleted), workbook);

        // Assert
        Assert.Equal(["MergedR1C2R1C2R2C2"], GetPageTexts(pdfBytes));
        AssertRect(36d, 36d, 110.4d, 90.6d * 3, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d))));
        Assert.Equal((true, true), HasHorizontalLines(pdfBytes, 1, 36d, 36d + (90.6d * 3)));
    }

    [Theory]
    [InlineData(1, 1, "2:5")]
    [InlineData(1, 4, "1:2")]
    [InlineData(2, 3, "2:4")]
    [InlineData(2, 7, null)]
    [InlineData(3, 3, "3:5")]
    [InlineData(3, 6, null)]
    [InlineData(4, 5, "3:4")]
    [InlineData(4, 6, "3:3")]
    [InlineData(6, 8, "3:5")]
    [InlineData(7, 8, "3:6")]
    public void MergedCellShouldFollowDeletedRows(int startRow, int endRow, string? expectedRows)
    {
        // Arrange
        using var stream = CreateMergeAndTableWorkbook();
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        sheet.DeleteRows(startRow, endRow);

        // Assert
        AssertMergeAndTableRows(sheet.UnderlyingSheet, expectedRows);
    }

    [Theory]
    [InlineData(2, "4:7")]
    [InlineData(3, "3:7")]
    [InlineData(5, "3:7")]
    [InlineData(6, "3:6")]
    public void MergedCellShouldFollowInsertedRows(int sourceRow, string expectedRows)
    {
        // Arrange
        using var stream = CreateMergeAndTableWorkbook();
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        sheet.GetRow(sourceRow).InsertCopyBelow();

        // Assert
        AssertMergeAndTableRows(sheet.UnderlyingSheet, expectedRows);
    }

    private static MemoryStream CreateMergeAndTableWorkbook() =>
        TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            for (var row = 1; row <= 8; row++)
            {
                sheet.Cell(row, 1).Value = $"Row{row}";
            }

            sheet.Cell("B3").Value = "Merged";
            sheet.Range("B3:C6").Merge();
            sheet.Range("E3:F6").CreateTable("Items");
        });

    private static void AssertMergeAndTableRows(ReportSheet sheet, string? expectedRows)
    {
        if (expectedRows is null)
        {
            Assert.Empty(sheet.MergedRanges);
            Assert.Empty(sheet.Tables);
            Assert.All(sheet.Cells, static x => Assert.Null(x.Merge));
            return;
        }

        var rows = expectedRows.Split(':').Select(static x => Int32.Parse(x, CultureInfo.InvariantCulture)).ToArray();
        var merged = new ReportRange { StartRow = rows[0], StartColumn = 2, EndRow = rows[1], EndColumn = 3 };
        Assert.Equal(merged, Assert.Single(sheet.MergedRanges).Range);
        Assert.Equal(merged with { StartColumn = 5, EndColumn = 6 }, Assert.Single(sheet.Tables).Range);
        Assert.All(sheet.Cells, x => Assert.Equal(merged.Contains(x.Row, x.Column) ? merged : null, x.Merge?.Range));
        Assert.Equal((rows[1] - rows[0] + 1) * 2, sheet.Cells.Count(static x => x.Merge is not null));
    }

    [Theory]
    [InlineData(1, 2)]
    [InlineData(2, 3)]
    public void MergedCellShouldBeReleasedWhenOnlyOneCellRemains(int startRow, int endRow)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Merged";
            sheet.Range("A1:A3").Merge();
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        sheet.DeleteRows(startRow, endRow);

        // Assert
        Assert.Empty(sheet.UnderlyingSheet.MergedRanges);
        Assert.Null(sheet.UnderlyingSheet.FindCell(1, 1)!.Merge);
    }

    [Theory]
    [InlineData(1, false, true)]
    [InlineData(2, true, true)]
    [InlineData(3, true, false)]
    public void MergedCellShouldDrawOutlineOfRemainingRows(int deletedRow, bool expectedTop, bool expectedBottom)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Merged";
            sheet.Range("A1:A3").Merge();
            sheet.Range("A1:A3").Style.Border.OutsideBorder = XLBorderStyleValues.Thick;
            sheet.Range("A1:A3").Style.Border.OutsideBorderColor = XLColor.Red;
            sheet.Cell("A4").Value = "Next";
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        sheet.DeleteRows(deletedRow, deletedRow);
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(MergedCellShouldDrawOutlineOfRemainingRows)}_{deletedRow}", workbook);

        // Assert
        var lines = TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d));
        var sides = lines.Where(static x => x.Width < x.Height).ToList();
        var top = sides.Min(static x => x.Y);
        var bottom = sides.Max(static x => x.Bottom);
        var horizontals = lines.Where(static x => x.Width > x.Height).ToList();
        Assert.Equal(expectedTop, horizontals.Any(x => Math.Abs(x.Y - top) < 2d));
        Assert.Equal(expectedBottom, horizontals.Any(x => Math.Abs(x.Bottom - bottom) < 2d));
        Assert.Equal((expectedTop ? 1 : 0) + (expectedBottom ? 1 : 0), horizontals.Count);
    }

    //--------------------------------------------------------------------------------
    // Page boundary
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(XLAlignmentVerticalValues.Top, "Merged", "")]
    [InlineData(XLAlignmentVerticalValues.Center, "", "Merged")]
    [InlineData(XLAlignmentVerticalValues.Bottom, "", "Merged")]
    public void MergedCellShouldContinueOnNextPage(XLAlignmentVerticalValues alignment, string expectedFirst, string expectedSecond)
    {
        // Arrange: B7:B11 is split into two rows and three rows
        using var stream = CreatePagingWorkbook(12, 2, sheet =>
        {
            sheet.Range("A1:B12").Clear();
            CreateOutlinedMerge(sheet.Range("B7:B11"), alignment);
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(MergedCellShouldContinueOnNextPage)}_{alignment}", stream);

        // Assert: the page boundary has no line, and the text keeps its place in the whole merged cell
        Assert.Equal([expectedFirst, expectedSecond], GetPageTexts(pdfBytes));
        AssertRect(146.4d, 36d + (90.6d * 6), 110.4d, 90.6d * 2, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d))));
        AssertRect(146.4d, 36d, 110.4d, 90.6d * 3, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 2, (1d, 0d, 0d))));
        Assert.Equal((true, false), HasHorizontalLines(pdfBytes, 1, 36d + (90.6d * 6), 36d + (90.6d * 8)));
        Assert.Equal((false, true), HasHorizontalLines(pdfBytes, 2, 36d, 36d + (90.6d * 3)));
    }

    [Theory]
    [InlineData("2", false, true)]
    [InlineData("4", true, false)]
    [InlineData("3", true, true)]
    public void MergedCellShouldKeepTextWhenPartOfItIsHidden(string hiddenRow, bool expectedTop, bool expectedBottom)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(5, 2, sheet =>
        {
            sheet.Range("A1:B5").Clear();
            CreateOutlinedMerge(sheet.Range("B2:B4"), XLAlignmentVerticalValues.Top);
            sheet.Row(Int32.Parse(hiddenRow, CultureInfo.InvariantCulture)).Hide();
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(MergedCellShouldKeepTextWhenPartOfItIsHidden)}_{hiddenRow}", stream);

        // Assert
        Assert.Equal(["Merged"], GetPageTexts(pdfBytes));
        AssertRect(146.4d, 126.6d, 110.4d, 90.6d * 2, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d))));
        Assert.Equal((expectedTop, expectedBottom), HasHorizontalLines(pdfBytes, 1, 126.6d, 126.6d + (90.6d * 2)));
    }

    [Theory]
    [InlineData(XLAlignmentHorizontalValues.Left, "Merged", "")]
    [InlineData(XLAlignmentHorizontalValues.Center, "", "Merged")]
    [InlineData(XLAlignmentHorizontalValues.Right, "", "Merged")]
    public void MergedCellShouldContinueOnNextPageToRight(XLAlignmentHorizontalValues alignment, string expectedFirst, string expectedSecond)
    {
        // Arrange: D1:F1 is split into one column and two columns
        using var stream = CreatePagingWorkbook(1, 6, sheet =>
        {
            sheet.Range("A1:F1").Clear();
            CreateOutlinedMerge(sheet.Range("D1:F1"), XLAlignmentVerticalValues.Top);
            sheet.Range("D1:F1").Style.Alignment.Horizontal = alignment;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(MergedCellShouldContinueOnNextPageToRight)}_{alignment}", stream);

        // Assert
        Assert.Equal([expectedFirst, expectedSecond], GetPageTexts(pdfBytes));
        AssertRect(367.2d, 36d, 110.4d, 90.6d, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d))));
        AssertRect(36d, 36d, 220.8d, 90.6d, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 2, (1d, 0d, 0d))));
        Assert.Equal((true, false), HasVerticalLines(pdfBytes, 1, 367.2d, 477.6d));
        Assert.Equal((false, true), HasVerticalLines(pdfBytes, 2, 36d, 256.8d));
    }

    [Theory]
    [InlineData(2, false, true)]
    [InlineData(4, true, false)]
    [InlineData(3, true, true)]
    public void MergedCellShouldKeepTextWhenColumnIsHidden(int hiddenColumn, bool expectedLeft, bool expectedRight)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(
            1,
            4,
            static sheet =>
            {
                sheet.Range("A1:D1").Clear();
                CreateOutlinedMerge(sheet.Range("B1:D1"), XLAlignmentVerticalValues.Top);
            },
            document => HideColumns(document, hiddenColumn));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(MergedCellShouldKeepTextWhenColumnIsHidden)}_{hiddenColumn}", stream);

        // Assert
        Assert.Equal(["Merged"], GetPageTexts(pdfBytes));
        AssertRect(146.4d, 36d, 220.8d, 90.6d, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d))));
        Assert.Equal((expectedLeft, expectedRight), HasVerticalLines(pdfBytes, 1, 146.4d, 367.2d));
    }

    private static void CreateOutlinedMerge(IXLRange range, XLAlignmentVerticalValues alignment)
    {
        range.FirstCell().Value = "Merged";
        range.Merge();
        range.Style.Fill.BackgroundColor = XLColor.Red;
        range.Style.Alignment.Vertical = alignment;
        range.Style.Border.OutsideBorder = XLBorderStyleValues.Thick;
        range.Style.Border.OutsideBorderColor = XLColor.Blue;
    }

    private static (bool Top, bool Bottom) HasHorizontalLines(byte[] pdfBytes, int pageNumber, double top, double bottom)
    {
        var lines = TestHelper.GetFilledRects(pdfBytes, pageNumber, (0d, 0d, 1d)).Where(static x => x.Width > x.Height).ToList();
        Assert.All(lines, x => Assert.True((Math.Abs(x.Y - top) < 3d) || (Math.Abs(x.Y - bottom) < 3d)));
        return (lines.Exists(x => Math.Abs(x.Y - top) < 3d), lines.Exists(x => Math.Abs(x.Y - bottom) < 3d));
    }

    private static (bool Left, bool Right) HasVerticalLines(byte[] pdfBytes, int pageNumber, double left, double right)
    {
        var lines = TestHelper.GetFilledRects(pdfBytes, pageNumber, (0d, 0d, 1d)).Where(static x => x.Height > x.Width).ToList();
        Assert.All(lines, x => Assert.True((Math.Abs(x.X - left) < 3d) || (Math.Abs(x.X - right) < 3d)));
        return (lines.Exists(x => Math.Abs(x.X - left) < 3d), lines.Exists(x => Math.Abs(x.X - right) < 3d));
    }

    //--------------------------------------------------------------------------------
    // Printed range
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("F1:F1048576", null, 2)]
    [InlineData("F5:F1048576", null, 2)]
    [InlineData("F10:F1048576", null, 1)]
    [InlineData("F2:G1048576", null, 2)]
    [InlineData("A10:XFD10", null, 2)]
    [InlineData("C10:XFD10", null, 2)]
    [InlineData("F10:XFD10", null, 1)]
    [InlineData("F2:XFD2", null, 1)]
    [InlineData("F1:XFD1048576", null, 1)]
    [InlineData("F2:F1048576", "Report!$1:$5", 2)]
    [InlineData("C10:XFD10", "Report!$A:$B", 1)]
    public void MergedCellWithoutEndShouldEndAtUsedRange(string reference, string? printArea, int expected)
    {
        // Arrange: the other cells (A1:D8) fill the page
        using var stream = CreatePagingWorkbook(8, 4, postProcess: document =>
        {
            HideColumns(document);
            SetMergedRange(document, reference);
            if (printArea is not null)
            {
                SetPrintArea(document, printArea);
            }
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(MergedCellWithoutEndShouldEndAtUsedRange)}_{reference}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCount(pdfBytes));
    }

    [Theory]
    [InlineData("あ", "あ@2776,254 / ", " / ")]
    [InlineData("あいうえおかきくけこさしすせそ", "あいうえおかきくけこさしすせそ@2776,254 / あいうえおかきくけこさしすせそ@-904,254", "2760,0,924,272 / 4,0,916,272")]
    public void MergedCellShouldCutTextAtEdgeOfPage(string text, string expectedText, string expectedClip)
    {
        // Arrange: the second page starts in column E
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Worksheet.Cell("D1").Value = text;
            cell.Worksheet.Range("D1:E1").Merge();
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(MergedCellShouldCutTextAtEdgeOfPage)}_{text.Length}", stream);

        // Assert
        Assert.Equal(expectedText, $"{TestHelper.GetTextPositions(pdfBytes)} / {TestHelper.GetTextPositions(pdfBytes, 2)}");
        Assert.Equal(expectedClip, $"{TestHelper.GetClipPositions(pdfBytes)} / {TestHelper.GetClipPositions(pdfBytes, 2)}");
    }

    [Theory]
    [InlineData("A1:XFD1", "あ@1338,81")]
    [InlineData("A1:A1048576", "あ@418,183")]
    public void MergedCellWithoutEndShouldCenterText(string reference, string expected)
    {
        // Arrange: the used range ends at C3
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "あ";
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                cell.Worksheet.Cell("C3").Style.Fill.BackgroundColor = XLColor.Yellow;
            },
            document => SetMergedRange(document, reference),
            rowHeight: 13.5d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(MergedCellWithoutEndShouldCenterText)}_{reference.Length}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Fact]
    public void MergedCellShouldShowValueSetToUndefinedCell()
    {
        // Arrange: the merged range starts below the used range
        using var stream = CreateTextWorkbook(static cell => cell.Value = "あ", static document => SetMergedRange(document, "A3:B1048576"));
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        sheet.SetCellValue(3, 1, "あいうえおかきくけこさし");
        sheet.SetCellValue(4, 1, "あいうえおかきくけこさし");
        sheet.SetCellImage(3, 1, OnePxPng, ReportImageFit.Fill);
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(MergedCellShouldShowValueSetToUndefinedCell), workbook, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert: A4 is not the first cell of the merged range
        Assert.Equal("あ@16,254 あいうえおかきくけこさし@16,560", TestHelper.GetTextPositions(pdfBytes));
        Assert.Equal("4,4,912,264", TestHelper.GetClipPositions(pdfBytes));
        Assert.Equal(1840 * 0.12d, Assert.Single(TestHelper.GetImageBounds(pdfBytes, 1)).Width, 1);
    }

    [Theory]
    [InlineData("B1:B1048576", 1, 2, "920,0,920,306")]
    [InlineData("B2:C1048576", 2, 2, "920,102,1840,204")]
    [InlineData("A2:XFD2", 2, 1, "0,102,2760,102")]
    [InlineData("B2:XFD3", 2, 2, "920,102,1840,204")]
    [InlineData("A1:XFD1048576", 1, 1, "0,0,2760,306")]
    public void MergedCellWithoutEndShouldHoldImage(string reference, int row, int column, string expected)
    {
        // Arrange: the used range ends at C3
        using var stream = CreateTextWorkbook(
            static cell => cell.Worksheet.Cell("C3").Value = "End",
            document => SetMergedRange(document, reference),
            rowHeight: 13.5d);
        using var workbook = new TemplateWorkbook(stream);

        // Act
        workbook.Sheets[0].SetCellImage(row, column, OnePxPng, ReportImageFit.Fill);
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(MergedCellWithoutEndShouldHoldImage)}_{reference}", workbook, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        Assert.Equal(1, TestHelper.GetPageCount(pdfBytes));
        Assert.Equal(expected, TestHelper.GetImagePositions(pdfBytes));
    }

    [Theory]
    [InlineData("Insert", "920,102,920,510")]
    [InlineData("Delete", "920,102,920,306")]
    public void MergedCellWithoutEndShouldHoldImageWhenRowsChange(string operation, string expected)
    {
        // Arrange: the image is in B2, and the used range ends at C5
        using var stream = CreateTextWorkbook(
            static cell => cell.Worksheet.Cell("C5").Value = "End",
            static document => SetMergedRange(document, "B2:B1048576"),
            rowHeight: 13.5d);
        using var workbook = new TemplateWorkbook(stream);
        var sheet = workbook.Sheets[0];
        sheet.SetCellImage(2, 2, OnePxPng, ReportImageFit.Fill);

        // Act
        if (operation == "Insert")
        {
            sheet.GetRow(3).InsertCopyBelow();
        }
        else
        {
            sheet.DeleteRows(3, 3);
        }

        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(MergedCellWithoutEndShouldHoldImageWhenRowsChange)}_{operation}", workbook, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        Assert.Equal(1, TestHelper.GetPageCount(pdfBytes));
        Assert.Equal(expected, TestHelper.GetImagePositions(pdfBytes));
    }

    private static void SetMergedRange(SpreadsheetDocument document, string reference)
    {
        var worksheet = TestWorkbookFactory.GetWorksheet(document);
        worksheet.InsertAfter(new MergeCells(new MergeCell { Reference = reference }), worksheet.GetFirstChild<SheetData>());
    }

    private static int CountSubstringOccurrences(string source, string value)
    {
        var count = 0;
        var index = 0;
        while ((index = source.IndexOf(value, index, StringComparison.Ordinal)) >= 0)
        {
            count++;
            index += value.Length;
        }

        return count;
    }
}
