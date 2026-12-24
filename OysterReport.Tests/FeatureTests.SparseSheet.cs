namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Fact]
    public void SparseSheetShouldNotMaterializeBlankCellsAcrossWidePrintArea()
    {
        // Arrange — real data in two cells but a print area spanning 10,000 empty coordinates
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Header";
            sheet.Cell("B2").Value = "Body";
            sheet.PageSetup.PrintAreas.Add("A1:J1000");
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Assert — only the two real cells are materialized, not the full A1:J1000 grid
        Assert.Equal(2, sheet.UnderlyingSheet.Cells.Count);
        Assert.NotNull(sheet.UnderlyingSheet.FindCell(1, 1));
        Assert.NotNull(sheet.UnderlyingSheet.FindCell(2, 2));
        Assert.Null(sheet.UnderlyingSheet.FindCell(5, 5));

        // Rows are sparse too: only the rows carrying the two cells are materialized
        Assert.Equal(2, sheet.UnderlyingSheet.Rows.Count);

        // Rendering the wide print area still succeeds and keeps the real content
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(SparseSheetShouldNotMaterializeBlankCellsAcrossWidePrintArea),
            workbook);
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("Header", text, StringComparison.Ordinal);
        Assert.Contains("Body", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SparseSheetShouldRenderImageAnchoredOnBlankRow()
    {
        // Arrange — image anchored far down on a row that carries no cell (a non-materialized row)
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Top";
            // Data in column C keeps the image's column B inside the used range, while row 30 stays empty
            sheet.Cell("C60").Value = "Bottom";
            using var imgStream = new MemoryStream(OnePxPng, writable: false);
            sheet.AddPicture(imgStream, XLPictureFormat.Png, "Pic")
                .MoveTo(sheet.Cell("B30"))
                .WithSize(40, 30);
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Row 30 carries no cell, so it is not materialized
        Assert.Null(sheet.UnderlyingSheet.FindCell(30, 2));

        // Act — the image on the blank row is still placed via gap-interpolated offsets
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(SparseSheetShouldRenderImageAnchoredOnBlankRow),
            workbook);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Equal(1, TestHelper.GetImageCount(pdfBytes, 1));
    }

    [Fact]
    public void SparseSheetShouldRenderValueSetOnBlankRow()
    {
        // Arrange — a marker row at the top and a footer defining the used range, blank rows between
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "{{Item}}";
            sheet.Cell("A10").Value = "Footer";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act — multi-row fill writes into the blank (non-materialized) rows 2 and 3
        var count = sheet.ReplacePlaceholders(new[]
        {
            new Dictionary<string, string?> { ["Item"] = "First" },
            new Dictionary<string, string?> { ["Item"] = "Second" },
            new Dictionary<string, string?> { ["Item"] = "Third" }
        });

        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(SparseSheetShouldRenderValueSetOnBlankRow),
            workbook);

        // Assert — values placed on formerly blank rows must be rendered
        Assert.Equal(3, count);
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("First", text, StringComparison.Ordinal);
        Assert.Contains("Second", text, StringComparison.Ordinal);
        Assert.Contains("Third", text, StringComparison.Ordinal);
        Assert.Contains("Footer", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SparseSheetShouldRenderValueSetOutsideUsedRange()
    {
        // Arrange: the column style, or the default style, applies to the cells that the template does not have
        using var stream = CreatePagingWorkbook(1, 1, postProcess: static document =>
        {
            var stylesheet = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            stylesheet.Fonts!.Elements<Font>().First().Color = new Color { Rgb = "FF00FF00" };
            stylesheet.Fonts.Append(new Font(new FontSize { Val = 20d }, new Color { Rgb = "FF0000FF" }, new FontName { Val = "Arial" }));
            stylesheet.CellFormats!.Append(new CellFormat { FontId = (uint)stylesheet.Fonts.Elements<Font>().Count() - 1, ApplyFont = true });
            var styleIndex = (uint)stylesheet.CellFormats.Elements<CellFormat>().Count() - 1;
            TestWorkbookFactory.SetSheetFormat(
                document,
                new SheetFormatProperties { DefaultRowHeight = 100d, DefaultColumnWidth = 20d },
                new Column { Min = 6, Max = 6, Width = 20d, CustomWidth = true, Style = styleIndex });
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        sheet.SetCellValue(10, 5, "Plain");
        sheet.SetCellValue(10, 6, "Styled");
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(SparseSheetShouldRenderValueSetOutsideUsedRange), workbook);

        // Assert: row 10 and columns 5 and 6 are on the last of the four pages
        Assert.Equal(["R1C1", string.Empty, string.Empty, "PlainStyled"], GetPageTexts(pdfBytes));
        var letters = TestHelper.GetLetters(pdfBytes, 4);
        Assert.Equal(11.04d, letters[0].FontSize, 2);
        Assert.Equal((0d, 1d, 0d), letters[0].Color.ToRGBValues());
        Assert.Equal(36d + 1.92d, letters[0].StartBaseLine.X, 2);
        Assert.Equal(20.04d, letters[5].FontSize, 2);
        Assert.Equal((0d, 0d, 1d), letters[5].Color.ToRGBValues());
        Assert.Equal(36d + 3.36d + 110.4d, letters[5].StartBaseLine.X, 2);
    }

    [Fact]
    public void SparseSheetShouldPrintBlankRowsOfTable()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(12, 2, static sheet =>
        {
            sheet.Range("A1:B12").Clear();
            sheet.Cell("A1").Value = "Name";
            sheet.Cell("B1").Value = "Price";
            sheet.Range("A1:B12").CreateTable("Items").Theme = XLTableTheme.TableStyleMedium2;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(SparseSheetShouldPrintBlankRowsOfTable), stream);

        // Assert: the stripes of rows 10 and 12 are on the second page
        Assert.Equal(["NamePrice", string.Empty], GetPageTexts(pdfBytes));
        var stripe = TestHelper.GetFillColors(pdfBytes, 1).GroupBy(static x => x).Single(static x => x.Count() == 8).Key;
        Assert.Equal([1, 1, 3, 3], TestHelper.GetFilledRects(pdfBytes, 2, stripe).Select(static x => (int)Math.Round((x.Y - 36d) / 90.6d)));
    }
}
