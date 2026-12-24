namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Fact]
    public void MultiSheetShouldRenderOnePagePerSheet()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            workbook.AddWorksheet("Sheet1").Cell("A1").Value = "ContentSheet1";
            workbook.AddWorksheet("Sheet2").Cell("A1").Value = "ContentSheet2";
            workbook.AddWorksheet("Sheet3").Cell("A1").Value = "ContentSheet3";
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(MultiSheetShouldRenderOnePagePerSheet), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.True(TestHelper.GetPageCount(pdfBytes) >= 3);
    }

    [Fact]
    public void MultiSheetShouldContainTextFromAllSheets()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            workbook.AddWorksheet("Alpha").Cell("A1").Value = "AlphaSheet";
            workbook.AddWorksheet("Beta").Cell("A1").Value = "BetaSheet";
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(MultiSheetShouldContainTextFromAllSheets), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("AlphaSheet", text, StringComparison.Ordinal);
        Assert.Contains("BetaSheet", text, StringComparison.Ordinal);
    }

    //--------------------------------------------------------------------------------
    // Hidden and blank sheets
    //--------------------------------------------------------------------------------

    [Fact]
    public void MultiSheetShouldPrintOnlyVisibleSheetsWithContent()
    {
        // Arrange
        using var stream = CreateHiddenSheetWorkbook(static document =>
        {
            var setup = TestWorkbookFactory.GetWorksheet(document, "Hidden").GetFirstChild<PageSetup>()!;
            setup.UseFirstPageNumber = true;
            setup.FirstPageNumber = 10u;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(MultiSheetShouldPrintOnlyVisibleSheetsWithContent), stream);

        // Assert: the omitted sheets do not affect the page numbers
        Assert.Equal(["FirstP1/2", "LastP2/2"], GetPageTexts(pdfBytes));
    }

    [Theory]
    [InlineData("Hidden")]
    [InlineData("VeryHidden")]
    public void MultiSheetShouldPrintHiddenSheetWhenSpecified(string sheetName)
    {
        // Arrange
        using var stream = CreateHiddenSheetWorkbook();
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var pdfBytes = TestHelper.GenerateSheetPdfAndSave($"{nameof(MultiSheetShouldPrintHiddenSheetWhenSpecified)}_{sheetName}", workbook.GetSheet(sheetName));

        // Assert
        Assert.Equal([$"{sheetName}P1/1"], GetPageTexts(pdfBytes));
    }

    [Fact]
    public void MultiSheetShouldPrintCopyOfHiddenSheet()
    {
        // Arrange
        using var stream = CreateHiddenSheetWorkbook();
        using var template = new TemplateWorkbook(stream);
        using var workbook = template.Clone();

        // Act
        workbook.CopySheet("Hidden", "Copy");
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(MultiSheetShouldPrintCopyOfHiddenSheet), workbook);

        // Assert: the hidden template itself stays unprinted
        Assert.Equal(["FirstP1/3", "LastP2/3", "HiddenP3/3"], GetPageTexts(pdfBytes));
    }

    [Fact]
    public void MultiSheetShouldPrintBlankPageWhenNothingIsPrinted()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 1, static sheet => sheet.Workbook.AddWorksheet("Other"), static document =>
        {
            SetPaperSize(document, 11u);
            document.WorkbookPart!.Workbook!.Descendants<Sheet>().First().State = SheetStateValues.Hidden;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(MultiSheetShouldPrintBlankPageWhenNothingIsPrinted), stream);

        // Assert
        Assert.Equal([string.Empty], GetPageTexts(pdfBytes));
        Assert.Equal(419.53d, TestHelper.GetPageSize(pdfBytes, 1).Width, 2);
    }

    [Fact]
    public void MultiSheetShouldPrintCopyAsOriginal()
    {
        // Arrange: rows 11 to 13 are hidden, column 5 has a style, and columns 6 and 7 have the default width
        using var stream = CreatePagingWorkbook(
            10,
            4,
            static sheet =>
            {
                sheet.Cell("A14").Value = "R14C1";
                sheet.PageSetup.SetRowsToRepeatAtTop(1, 1);
                sheet.PageSetup.SetColumnsToRepeatAtLeft(1, 1);
            },
            static document =>
            {
                document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!.Elements<Font>().First().Color = new Color { Rgb = "FF00FF00" };
                document.WorkbookPart!.Workbook!.DefinedNames!.Append(new DefinedName("OFFSET(Report!$A$1,0,0,14,7)") { Name = "_xlnm.Print_Area", LocalSheetId = 0u });
                var styleIndex = TestWorkbookFactory.GetWorksheet(document).Descendants<Cell>().First().StyleIndex!.Value;
                TestWorkbookFactory.SetSheetFormat(
                    document,
                    new SheetFormatProperties { DefaultRowHeight = 13.5d, DefaultColumnWidth = 15d, ZeroHeight = true },
                    new Column { Min = 1, Max = 4, Width = 20d, CustomWidth = true },
                    new Column { Min = 5, Max = 5, Width = 20d, CustomWidth = true, Style = styleIndex });
            });
        using var template = new TemplateWorkbook(stream);
        using var workbook = template.Clone();
        workbook.CopySheet("Report", "Copy");
        workbook.RemoveSheet("Report");
        for (var column = 5; column <= 7; column++)
        {
            template.Sheets[0].SetCellValue(1, column, $"R1C{column}");
            workbook.Sheets[0].SetCellValue(1, column, $"R1C{column}");
        }

        // Act
        var (expected, expectedWarnings) = GenerateWithWarnings(nameof(MultiSheetShouldPrintCopyAsOriginal) + "Original", template);
        var (actual, actualWarnings) = GenerateWithWarnings(nameof(MultiSheetShouldPrintCopyAsOriginal), workbook);

        // Assert
        Assert.Equal("1-8/1-4 1,9-10,14/1-4 1-8/1,5-7 1,9-10,14/1,5-7", TestHelper.GetPageCells(expected));
        for (var i = 1; i <= TestHelper.GetPageCount(expected); i++)
        {
            Assert.Equal(GetLetterPlaces(expected, i), GetLetterPlaces(actual, i));
            Assert.Equal(TestHelper.GetFilledRects(expected, i, (1d, 0d, 0d)), TestHelper.GetFilledRects(actual, i, (1d, 0d, 0d)));
        }

        Assert.Equal(Assert.Single(expectedWarnings).Message, Assert.Single(actualWarnings).Message);
    }

    private static List<(string Value, double X, double Y, (double R, double G, double B) Color)> GetLetterPlaces(byte[] pdfBytes, int pageNumber) =>
        TestHelper.GetLetters(pdfBytes, pageNumber).Select(static x => (x.Value, x.StartBaseLine.X, x.StartBaseLine.Y, x.Color.ToRGBValues())).ToList();

    private static MemoryStream CreateHiddenSheetWorkbook(Action<DocumentFormat.OpenXml.Packaging.SpreadsheetDocument>? postProcess = null) =>
        TestWorkbookFactory.CreateWorkbook(
            static workbook =>
            {
                foreach (var name in "First,Hidden,VeryHidden,Blank,Last".Split(','))
                {
                    var sheet = workbook.AddWorksheet(name);
                    sheet.PageSetup.Footer.Center.AddText("P", XLHFOccurrence.AllPages);
                    sheet.PageSetup.Footer.Center.AddText(XLHFPredefinedText.PageNumber, XLHFOccurrence.AllPages);
                    sheet.PageSetup.Footer.Center.AddText("/", XLHFOccurrence.AllPages);
                    sheet.PageSetup.Footer.Center.AddText(XLHFPredefinedText.NumberOfPages, XLHFOccurrence.AllPages);
                    if (name != "Blank")
                    {
                        sheet.Cell("A1").Value = name;
                    }
                }

                workbook.Worksheet("Hidden").Visibility = XLWorksheetVisibility.Hidden;
                workbook.Worksheet("VeryHidden").Visibility = XLWorksheetVisibility.VeryHidden;
                workbook.Worksheet("Blank").Cell("B2").Style.Font.Bold = true;
            },
            document => postProcess?.Invoke(document));

    private static List<string> GetPageTexts(byte[] pdfBytes) =>
        Enumerable.Range(1, TestHelper.GetPageCount(pdfBytes)).Select(x => TestHelper.GetPageText(pdfBytes, x)).ToList();

    //--------------------------------------------------------------------------------
    // Name
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("N_x005f_x3042_M", "N_x3042_M")]
    [InlineData("N_x005F_x3042_M", "N_x3042_M")]
    [InlineData("売上_2026", "売上_2026")]
    public void MultiSheetShouldDecodeSheetName(string storedName, string expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 1, postProcess: document => document.WorkbookPart!.Workbook!.Descendants<Sheet>().First().Name = storedName);

        // Act
        using var workbook = new TemplateWorkbook(stream);

        // Assert
        Assert.Equal(expected, Assert.Single(workbook.Sheets).Name);
    }
}
