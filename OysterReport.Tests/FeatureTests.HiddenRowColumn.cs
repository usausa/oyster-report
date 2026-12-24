namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Fact]
    public void HiddenRowColumnShouldExcludeHiddenRow()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "VisibleRow";
            sheet.Cell("A2").Value = "HiddenRow";
            sheet.Row(2).Hide();
            sheet.Cell("A3").Value = "VisibleRow2";
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HiddenRowColumnShouldExcludeHiddenRow), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("VisibleRow", text, StringComparison.Ordinal);
        Assert.DoesNotContain("HiddenRow", text, StringComparison.Ordinal);
    }

    [Fact]
    public void HiddenRowColumnShouldExcludeHiddenColumn()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "VisibleCol";
            sheet.Cell("B1").Value = "HiddenCol";
            sheet.Column(2).Hide();
            sheet.Cell("C1").Value = "VisibleCol2";
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HiddenRowColumnShouldExcludeHiddenColumn), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("VisibleCol", text, StringComparison.Ordinal);
        Assert.DoesNotContain("HiddenCol", text, StringComparison.Ordinal);
    }

    [Fact]
    public void HiddenRowColumnShouldExcludeRowsHiddenByDefault()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook =>
            {
                var sheet = workbook.AddWorksheet("Report");
                sheet.Cell("A1").Style.Fill.BackgroundColor = XLColor.Red;
                sheet.Cell("A5").Style.Fill.BackgroundColor = XLColor.Lime;
                sheet.Range("B1:B5").Merge();
            },
            static document => TestWorkbookFactory.SetSheetFormat(document, new SheetFormatProperties { DefaultRowHeight = 15d, ZeroHeight = true }));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HiddenRowColumnShouldExcludeRowsHiddenByDefault), workbook);
        workbook.Sheets[0].SetCellValue(3, 1, "Hidden");
        var editedPdfBytes = TestHelper.GeneratePdfAndSave(nameof(HiddenRowColumnShouldExcludeRowsHiddenByDefault) + "Edited", workbook);

        // Assert
        var top = Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d)));
        var bottom = Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (0d, 1d, 0d)));
        Assert.Equal(top.Bottom, bottom.Y, 2);
        Assert.Equal(bottom, Assert.Single(TestHelper.GetFilledRects(editedPdfBytes, 1, (0d, 1d, 0d))));
        Assert.DoesNotContain("Hidden", TestHelper.ExtractAllText(editedPdfBytes), StringComparison.Ordinal);
    }

    //--------------------------------------------------------------------------------
    // Printed range
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("F1", null, new[] { 6 }, 1)]
    [InlineData("F2", 2, new int[0], 1)]
    [InlineData("F1:G1", null, new[] { 6 }, 2)]
    [InlineData("F1:G1", null, new[] { 6, 7 }, 1)]
    [InlineData("F2:G2", 2, new int[0], 1)]
    [InlineData("F2:G3", 2, new int[0], 2)]
    public void HiddenRowColumnShouldNotExtendPrintedRange(string address, int? hiddenRow, int[] hiddenColumns, int expected)
    {
        // Arrange: the other cells fill the page
        using var stream = CreatePagingWorkbook(
            8,
            4,
            sheet =>
            {
                if (address.Contains(':', StringComparison.Ordinal))
                {
                    sheet.Range(address).Merge();
                }
                else
                {
                    sheet.Cell(address).Value = "Outside";
                }

                if (hiddenRow is { } row)
                {
                    sheet.Row(row).Hide();
                }
            },
            document => HideColumns(document, hiddenColumns));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(HiddenRowColumnShouldNotExtendPrintedRange)}_{address}_{hiddenColumns.Length}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCount(pdfBytes));
    }

    [Theory]
    [InlineData("F2:G4", new[] { 2, 3, 4 })]
    [InlineData("A7:B9", new[] { 9 })]
    public void HiddenRowColumnShouldExtendPrintedRangeInsideTable(string address, int[] hiddenRows)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(
            8,
            4,
            sheet =>
            {
                sheet.Range(address).CreateTable("Items");
                sheet.PageSetup.AddHorizontalPageBreak(8);
                Array.ForEach(hiddenRows, x => sheet.Row(x).Hide());
            },
            static document => HideColumns(document));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(HiddenRowColumnShouldExtendPrintedRangeInsideTable)}_{address}", stream);

        // Assert
        Assert.Equal(2, TestHelper.GetPageCount(pdfBytes));
    }
}
