namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    //--------------------------------------------------------------------------------
    // Page setup
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("Print_Area", "OFFSET(Report!$A$1,0,0,2,2)", "Print area cannot be resolved; the whole sheet is printed. formula=[OFFSET(Report!$A$1,0,0,2,2)]")]
    [InlineData("Print_Area", "Unknown", "Print area cannot be resolved; the whole sheet is printed. formula=[Unknown]")]
    [InlineData("Print_Area", "_xlnm.Print_Area", "Print area cannot be resolved; the whole sheet is printed. formula=[_xlnm.Print_Area]")]
    [InlineData("Print_Area", "'Report:Report'!$A$1", "Print area cannot be resolved; the whole sheet is printed. formula=['Report:Report'!$A$1]")]
    [InlineData("Print_Titles", "INDEX(Report!$1:$5,1)", "Print titles cannot be resolved; they are not repeated. formula=[INDEX(Report!$1:$5,1)]")]
    [InlineData("Print_Titles", "Report!$A$1:$B$2", "Print titles cannot be resolved; they are not repeated. formula=[Report!$A$1:$B$2]")]
    public void RenderWarningShouldReportUnresolvedPrintName(string name, string formula, string expectedMessage)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(20, 1, postProcess: document => TestWorkbookFactory.SetDefinedNames(document, new DefinedName(formula) { Name = $"_xlnm.{name}", LocalSheetId = 0u }));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var (pdfBytes, warnings) = GenerateWithWarnings($"{nameof(RenderWarningShouldReportUnresolvedPrintName)}_{name}", workbook);

        // Assert
        Assert.Equal("1-8/1 9-16/1 17-20/1", TestHelper.GetPageCells(pdfBytes));
        var warning = Assert.Single(warnings);
        Assert.Equal(ReportRenderWarningKind.UnsupportedPageSetup, warning.Kind);
        Assert.Equal("Report", warning.SheetName);
        Assert.Equal(name, warning.Source);
        Assert.Equal(expectedMessage, warning.Message);
    }

    [Fact]
    public void RenderWarningShouldReportUnsupportedPaperSize()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(20, 1, postProcess: static document => SetPaperSize(document, 256u));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var (pdfBytes, warnings) = GenerateWithWarnings(nameof(RenderWarningShouldReportUnsupportedPaperSize), workbook);
        var (_, resolvedWarnings) = GenerateWithWarnings(nameof(RenderWarningShouldReportUnsupportedPaperSize) + "Resolved", workbook, static x => x.PageSizeResolver = static _ => (595.28d, 841.89d));

        // Assert
        Assert.Equal(595.28d, TestHelper.GetPageSize(pdfBytes, 1).Width, 2);
        var warning = Assert.Single(warnings);
        Assert.Equal(ReportRenderWarningKind.UnsupportedPageSetup, warning.Kind);
        Assert.Equal("Report", warning.SheetName);
        Assert.Equal("paperSize", warning.Source);
        Assert.Equal("Paper size is not supported; A4 is used. paperSize=[256]", warning.Message);
        Assert.Empty(resolvedWarnings);
    }

    //--------------------------------------------------------------------------------
    // Drawing
    //--------------------------------------------------------------------------------

    [Fact]
    public void RenderWarningShouldReportUnsupportedDrawingsOncePerSheet()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(20, 1, postProcess: static document => TestWorkbookFactory.SetDrawing(
            document,
            TwoCellAnchor(1, 1, 2, 2, Shape("Box")) +
            TwoCellAnchor(1, 10, 2, 11, Connector("Line")) +
            TwoCellAnchor(1, 18, 2, 19, Chart("Graph"))));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var (_, warnings) = GenerateWithWarnings(nameof(RenderWarningShouldReportUnsupportedDrawingsOncePerSheet), workbook);
        var (_, repeatedWarnings) = GenerateWithWarnings(nameof(RenderWarningShouldReportUnsupportedDrawingsOncePerSheet), workbook);

        // Assert
        var warning = Assert.Single(warnings);
        Assert.Equal(ReportRenderWarningKind.UnsupportedDrawing, warning.Kind);
        Assert.Equal("Report", warning.SheetName);
        Assert.Null(warning.Source);
        Assert.Equal("Drawings are not rendered. count=[3], names=[Box, Line, Graph]", warning.Message);
        Assert.Equal(warnings, repeatedWarnings);
    }

    [Fact]
    public void RenderWarningShouldLimitNamesOfUnsupportedDrawings()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 1, postProcess: static document => TestWorkbookFactory.SetDrawing(
            document,
            String.Concat(Enumerable.Range(1, 25).Select(static x => TwoCellAnchor(0, 0, 1, 1, Shape($"S{x}"))))));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var (_, warnings) = GenerateWithWarnings(nameof(RenderWarningShouldLimitNamesOfUnsupportedDrawings), workbook);

        // Assert
        var names = String.Join(", ", Enumerable.Range(1, 20).Select(static x => $"S{x}"));
        Assert.Equal($"Drawings are not rendered. count=[25], names=[{names}] (+5)", Assert.Single(warnings).Message);
    }

    [Fact]
    public void RenderWarningShouldIgnoreDrawingsThatAreNotPrinted()
    {
        // Arrange: outside the print area, not printed, and hidden
        using var stream = CreatePagingWorkbook(10, 1, postProcess: static document =>
        {
            SetPrintArea(document, "Report!$A$1:$B$5");
            TestWorkbookFactory.SetDrawing(
                document,
                TwoCellAnchor(1, 7, 2, 8, Shape("Outside")) +
                TwoCellAnchor(1, 1, 2, 2, Shape("NotPrinted"), clientData: """<xdr:clientData fPrintsWithSheet="0"/>""") +
                TwoCellAnchor(1, 1, 2, 2, Shape("Hidden", """ hidden="1" """)));
        });
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var (_, warnings) = GenerateWithWarnings(nameof(RenderWarningShouldIgnoreDrawingsThatAreNotPrinted), workbook);

        // Assert
        Assert.Empty(warnings);
    }

    [Theory]
    [InlineData("1 1", "1 3", true)]
    [InlineData("4 1", "4 3", true)]
    [InlineData("1+5 1+10", "1+5 1+10", false)]
    [InlineData("1 2", "2 2", false)]
    [InlineData("1 2", "2 2+50", false)]
    [InlineData("1 2", "2 3", false)]
    public void RenderWarningShouldReportOnlyVisibleDrawings(string from, string to, bool expected)
    {
        // Arrange: row 3 is hidden, and the lines are at the left edge of columns B and E
        using var stream = CreateDrawingWorkbook(8, 4, TwoCellAnchor(from, to, Connector("Line")), configure: static sheet => sheet.Row(3).Hide());
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var (_, warnings) = GenerateWithWarnings($"{nameof(RenderWarningShouldReportOnlyVisibleDrawings)}_{from}_{to}", workbook);

        // Assert
        Assert.Equal(expected ? 1 : 0, warnings.Count);
    }

    [Theory]
    [InlineData("1 2", "1 4", true)]
    [InlineData("4 2", "4 4", true)]
    [InlineData("1 1", "3 1", true)]
    [InlineData("1 6", "3 6", true)]
    [InlineData("0 2", "0 4", false)]
    [InlineData("5 2", "5 4", false)]
    [InlineData("1 0", "3 0", false)]
    [InlineData("1 7", "3 7", false)]
    public void RenderWarningShouldReportDrawingsOnEdgeOfPrintArea(string from, string to, bool expected)
    {
        // Arrange
        using var stream = CreateDrawingWorkbook(8, 5, TwoCellAnchor(from, to, Connector("Line")), static document => SetPrintArea(document, "Report!$B$2:$D$6"));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var (_, warnings) = GenerateWithWarnings($"{nameof(RenderWarningShouldReportDrawingsOnEdgeOfPrintArea)}_{from}_{to}", workbook);

        // Assert
        Assert.Equal(expected ? 1 : 0, warnings.Count);
    }

    [Theory]
    [InlineData("1 4+10", "2 4+50", 1, null)]
    [InlineData("1 1+10", "2 1+50", null, 2)]
    public void RenderWarningShouldIgnoreDrawingsMovedOutOfPrintArea(string from, string to, int? copiedRow, int? deletedRow)
    {
        // Arrange: the shape is on the row below the print area, or on the deleted row
        using var stream = CreateDrawingWorkbook(6, 4, TwoCellAnchor(from, to, Shape("Box")), static document => SetPrintArea(document, "Report!$A$1:$D$4"));
        using var workbook = new TemplateWorkbook(stream);
        var sheet = workbook.Sheets[0];

        // Act
        if (copiedRow is { } sourceRow)
        {
            sheet.GetRow(sourceRow).InsertCopyBelow();
        }

        if (deletedRow is { } row)
        {
            sheet.DeleteRows(row, row);
        }

        var (_, warnings) = GenerateWithWarnings($"{nameof(RenderWarningShouldIgnoreDrawingsMovedOutOfPrintArea)}_{copiedRow}_{deletedRow}", workbook);

        // Assert
        Assert.Empty(warnings);
    }

    [Fact]
    public void RenderWarningShouldReportPictureWithoutImageData()
    {
        // Arrange: a linked picture and a picture whose image part is missing
        using var stream = CreatePagingWorkbook(1, 1, postProcess: static document => TestWorkbookFactory.SetDrawing(
            document,
            TwoCellAnchor(0, 0, 1, 1, Picture("Linked", """r:link="rId8" """)) +
            TwoCellAnchor(0, 0, 1, 1, Picture("Missing", """r:embed="rId9" """))));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var (pdfBytes, warnings) = GenerateWithWarnings(nameof(RenderWarningShouldReportPictureWithoutImageData), workbook);

        // Assert
        Assert.Equal(0, TestHelper.GetImageCount(pdfBytes, 1));
        Assert.Equal("Drawings are not rendered. count=[2], names=[Linked, Missing]", Assert.Single(warnings).Message);
    }

    [Fact]
    public void RenderWarningShouldBeReportedOnlyForPrintedSheets()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(
            1,
            1,
            static sheet => sheet.Workbook.AddWorksheet("Other").Cell("A1").Value = "Other",
            static document =>
            {
                SetPrintArea(document, "OFFSET(Report!$A$1,0,0,1,1)");
                SetPaperSize(document, 256u);
                TestWorkbookFactory.SetDrawing(document, TwoCellAnchor(0, 0, 1, 1, Shape("Box")));
                document.WorkbookPart!.Workbook!.Descendants<Sheet>().First().State = SheetStateValues.Hidden;
            });
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var (pdfBytes, warnings) = GenerateWithWarnings(nameof(RenderWarningShouldBeReportedOnlyForPrintedSheets), workbook);

        // Assert
        Assert.Equal(1, TestHelper.GetPageCount(pdfBytes));
        Assert.Empty(warnings);
    }

    //--------------------------------------------------------------------------------
    // Text
    //--------------------------------------------------------------------------------

    [Fact]
    public void RenderWarningShouldReportClippedTexts()
    {
        // Arrange: the texts of rows 1, 2, 3 and 7 do not fit, and the text of row 1 is in the template
        using var stream = CreatePagingWorkbook(8, 3, static sheet =>
        {
            sheet.Cell("A1").Value = OverflowText;
            sheet.Cell("A2").Value = "{{name}}";
            sheet.Range("B5:C5").Clear();
            sheet.Cell("A6").Style.Alignment.ShrinkToFit = true;
            sheet.Cell("B7").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = workbook.Sheets[0];
        sheet.ReplacePlaceholder("name", OverflowText);
        sheet.SetCellValue(3, 1, OverflowText);
        sheet.SetCellValue(4, 1, "Short");
        sheet.SetCellValue(5, 1, OverflowText);
        sheet.SetCellValue(6, 1, OverflowText);
        sheet.SetCellValue(7, 2, OverflowText);
        sheet.SetCellValue(8, 1, "Short".PadRight(80));

        // Act
        var (_, warnings) = GenerateWithWarnings(nameof(RenderWarningShouldReportClippedTexts), workbook);

        // Assert
        Assert.Equal(["A2", "A3", "B7"], warnings.Select(static x => x.Source));
        Assert.All(warnings, static x =>
        {
            Assert.Equal(ReportRenderWarningKind.TextClipped, x.Kind);
            Assert.Equal("Report", x.SheetName);
            Assert.Equal($"Cell text is clipped. cell=[{x.Source}]", x.Message);
        });
    }

    [Theory]
    [InlineData(20, false, false)]
    [InlineData(21, false, true)]
    [InlineData(19, true, false)]
    [InlineData(20, true, true)]
    public void RenderWarningShouldMeasureLettersOfRotatedText(int length, bool isBold, bool expected)
    {
        // Arrange: letters are 79 dots apart in the rotated text, and 80 dots apart in the other text
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Style.Font.FontSize = 9.5d;
                cell.Style.Font.Bold = isBold;
                cell.Style.Alignment.TextRotation = -90;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            },
            rowHeight: 211.5d);
        using var workbook = new TemplateWorkbook(stream);
        workbook.Sheets[0].SetCellValue(1, 1, new string('あ', length));
        var font = File.ReadAllBytes(TestHelper.IpaExGothicFontPath);
        TestHelper.FindFontTable(font, "OS/2")[35] = 9;

        // Act
        var (_, warnings) = GenerateWithWarnings($"{nameof(RenderWarningShouldMeasureLettersOfRotatedText)}_{length}_{isBold}", workbook, fontResolver: new TestFontResolver(font));

        // Assert
        Assert.Equal(expected ? 1 : 0, warnings.Count);
    }

    [Theory]
    [InlineData("あ\nい", false)]
    [InlineData("あ\nい\nう", true)]
    public void RenderWarningShouldReportHiddenLinesOfRotatedText(string value, bool expected)
    {
        // Arrange: two lines are visible in the cell
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Style.Alignment.TextRotation = 90;
                cell.Style.Alignment.WrapText = true;
            },
            columnWidth: 5d);
        using var workbook = new TemplateWorkbook(stream);
        workbook.Sheets[0].SetCellValue(1, 1, value);

        // Act
        var (_, warnings) = GenerateWithWarnings($"{nameof(RenderWarningShouldReportHiddenLinesOfRotatedText)}_{value.Length}", workbook, fontResolver: new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        Assert.Equal(expected ? 1 : 0, warnings.Count);
    }

    [Theory]
    [InlineData("1\n2\n3", 45d, false)]
    [InlineData("1\n2\n3\n4", 45d, true)]
    [InlineData("1\n2\n3\n\n", 45d, false)]
    [InlineData("1\n2\n3", 38d, true)]
    [InlineData("1\n2\n3", 27d, true)]
    [InlineData("1\n2", 27d, false)]
    [InlineData("1", 13.5d, false)]
    [InlineData("1", 9d, true)]
    public void RenderWarningShouldReportHiddenLines(string value, double height, bool expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 1, sheet =>
        {
            sheet.Row(1).Height = height;
            sheet.Cell("A1").Style.Alignment.WrapText = true;
            sheet.Cell("A1").Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
        });
        using var workbook = new TemplateWorkbook(stream);
        workbook.Sheets[0].SetCellValue(1, 1, value);

        // Act
        var (_, warnings) = GenerateWithWarnings($"{nameof(RenderWarningShouldReportHiddenLines)}_{value.Length}_{height}", workbook);

        // Assert
        Assert.Equal(expected ? 1 : 0, warnings.Count);
    }

    [Theory]
    [InlineData("D1", null, false)]
    [InlineData("D1", "F1", true)]
    [InlineData("D1:F1", null, false)]
    [InlineData("D1:E1", null, true)]
    public void RenderWarningShouldReportTextOfAllPagesOnce(string range, string? stopAddress, bool expected)
    {
        // Arrange: the text of D1 ends in column F, and the second page starts in column E
        using var stream = CreateOverflowWorkbook(sheet =>
        {
            sheet.Range(range).Merge();
            sheet.Cell("E2").Value = "Next";
            if (stopAddress is not null)
            {
                sheet.Cell(stopAddress).Value = "Stop";
            }
        });
        using var workbook = new TemplateWorkbook(stream);
        workbook.Sheets[0].SetCellValue(1, 4, OverflowText);

        // Act
        var (pdfBytes, warnings) = GenerateWithWarnings($"{nameof(RenderWarningShouldReportTextOfAllPagesOnce)}_{range}_{stopAddress}", workbook);

        // Assert
        Assert.Contains(OverflowText, TestHelper.GetPageText(pdfBytes, 2), StringComparison.Ordinal);
        Assert.Equal(expected ? ["D1"] : [], warnings.Select(static x => x.Source));
    }

    [Theory]
    [InlineData("A1", OverflowText, true)]
    [InlineData("A1:A4", "Middle", false)]
    public void RenderWarningShouldReportTextInPrintTitlesOnce(string range, string value, bool expected)
    {
        // Arrange: rows 1 and 2 are repeated, and only the upper half of the text in the middle of A1:A4 is on the second page
        using var stream = CreatePagingWorkbook(12, 2, sheet =>
        {
            sheet.PageSetup.SetRowsToRepeatAtTop(1, 2);
            sheet.Range(range).Merge();
            sheet.Range(range).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        });
        using var workbook = new TemplateWorkbook(stream);
        workbook.Sheets[0].SetCellValue(1, 1, value);

        // Act
        var (pdfBytes, warnings) = GenerateWithWarnings($"{nameof(RenderWarningShouldReportTextInPrintTitlesOnce)}_{range}", workbook);

        // Assert
        Assert.Contains(value, TestHelper.GetPageText(pdfBytes, 2), StringComparison.Ordinal);
        Assert.Equal(expected ? ["A1"] : [], warnings.Select(static x => x.Source));
    }

    [Fact]
    public void RenderWarningShouldReportCopiedTexts()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(2, 2);
        using var workbook = new TemplateWorkbook(stream);
        var sheet = workbook.Sheets[0];
        sheet.SetCellValue(1, 1, OverflowText);
        sheet.GetRow(1).InsertCopyBelow();
        workbook.CopySheet("Report", "Copy");

        // Act
        var (_, warnings) = GenerateWithWarnings(nameof(RenderWarningShouldReportCopiedTexts), workbook);

        // Assert
        Assert.Equal([("Report", "A1"), ("Report", "A2"), ("Copy", "A1"), ("Copy", "A2")], warnings.Select(static x => (x.SheetName, x.Source)));
    }

    [Fact]
    public void RenderWarningShouldIgnoreTextsThatAreNotPrinted()
    {
        // Arrange: a hidden row, a hidden column, and outside the print area
        using var stream = CreatePagingWorkbook(
            4,
            4,
            static sheet =>
            {
                sheet.PageSetup.PrintAreas.Add("A1:C3");
                sheet.Row(2).Hide();
            },
            static document => HideColumns(document, 2));
        using var workbook = new TemplateWorkbook(stream);
        var sheet = workbook.Sheets[0];
        sheet.SetCellValue(2, 1, OverflowText);
        sheet.SetCellValue(3, 2, OverflowText);
        sheet.SetCellValue(4, 1, OverflowText);

        // Act
        var (_, warnings) = GenerateWithWarnings(nameof(RenderWarningShouldIgnoreTextsThatAreNotPrinted), workbook);

        // Assert
        Assert.Empty(warnings);
    }

    //--------------------------------------------------------------------------------
    // Helper
    //--------------------------------------------------------------------------------

    private static (byte[] PdfBytes, IReadOnlyList<ReportRenderWarning> Warnings) GenerateWithWarnings(string testName, TemplateWorkbook workbook, Action<ReportRenderOption>? configure = null, IReportFontResolver? fontResolver = null)
    {
        var warnings = new List<ReportRenderWarning>();
        var engine = new OysterReportEngine { FontResolver = fontResolver, RenderingOptions = { OnRenderWarning = warnings.Add } };
        configure?.Invoke(engine.RenderingOptions);
        using var output = new MemoryStream();
        engine.GeneratePdf(workbook, output);
        var pdfBytes = output.ToArray();
        TestHelper.SavePdf(testName, pdfBytes);
        return (pdfBytes, warnings);
    }
}
