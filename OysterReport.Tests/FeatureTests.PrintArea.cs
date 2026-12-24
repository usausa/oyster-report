namespace OysterReport.Tests;

using DocumentFormat.OpenXml.Packaging;

public sealed partial class FeatureTests
{
    [Fact]
    public void PrintAreaShouldExcludeContentOutsidePrintArea()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "InPrintArea";
            sheet.Cell("A2").Value = "InPrintArea2";
            sheet.Cell("A10").Value = "OutsidePrintArea";
            sheet.PageSetup.PrintAreas.Add("A1:B5");
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PrintAreaShouldExcludeContentOutsidePrintArea), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("InPrintArea", text, StringComparison.Ordinal);
        Assert.DoesNotContain("OutsidePrintArea", text, StringComparison.Ordinal);
    }

    [Fact]
    public void PrintAreaShouldContainRowsInsertedBelowLastRow()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Header";
            sheet.Cell("A2").Value = "{{Item}}";
            sheet.Cell("A5").Value = "OutsidePrintArea";
            sheet.PageSetup.PrintAreas.Add("A1:B2");
        });

        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);
        var items = new[] { "ItemA", "ItemB", "ItemC" };
        var template = sheet.FindRow("Item");
        for (var i = 1; i < items.Length; i++)
        {
            template.InsertCopyBelow();
        }

        sheet.ReplacePlaceholders(items.Select(static x => new Dictionary<string, string?> { ["Item"] = x }));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PrintAreaShouldContainRowsInsertedBelowLastRow), workbook);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("ItemA", text, StringComparison.Ordinal);
        Assert.Contains("ItemB", text, StringComparison.Ordinal);
        Assert.Contains("ItemC", text, StringComparison.Ordinal);
        Assert.DoesNotContain("OutsidePrintArea", text, StringComparison.Ordinal);
    }

    [Fact]
    public void PrintAreaShouldFollowRowsShiftedUpByDeletionAboveStart()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "AbovePrintArea";
            sheet.Cell("A2").Value = "Deleted1";
            sheet.Cell("A3").Value = "Deleted2";
            sheet.Cell("A4").Value = "Kept1";
            sheet.Cell("A5").Value = "Kept2";
            sheet.Cell("A6").Value = "BelowPrintArea";
            sheet.PageSetup.PrintAreas.Add("A3:B5");
        });

        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);
        sheet.DeleteRows(2, 3);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PrintAreaShouldFollowRowsShiftedUpByDeletionAboveStart), workbook);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("Kept1", text, StringComparison.Ordinal);
        Assert.Contains("Kept2", text, StringComparison.Ordinal);
        Assert.DoesNotContain("AbovePrintArea", text, StringComparison.Ordinal);
        Assert.DoesNotContain("BelowPrintArea", text, StringComparison.Ordinal);
    }

    //--------------------------------------------------------------------------------
    // Ranges
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("Report!$A$1:$B$2,Report!$D$4:$E$5,Report!$H$9:$I$12", "1-2/1-2 4-5/4-5 9-12/8-9")]
    [InlineData("Report!$I$12", "12/9")]
    [InlineData("Report!$B$3:$A$2", "2-3/1-2")]
    [InlineData("Report!$C$2:$D$10", "2-9/3-4 10/3-4")]
    [InlineData("Report!$A$1:$C$5 Report!$B$2:$F$9", "2-5/2-3")]
    public void PrintAreaShouldPrintEachRangeOnItsOwnPages(string formula, string expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(12, 9, postProcess: document => SetPrintArea(document, formula));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PrintAreaShouldPrintEachRangeOnItsOwnPages)}_{formula}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    [Theory]
    [InlineData("Report!$A:$C", "1-8/1-3 9-10/1")]
    [InlineData("Report!$A$1:$C$1048576", "1-8/1-3 9-10/1")]
    [InlineData("Report!$B:$B", "1-3/2")]
    [InlineData("Report!$1:$3", "1-3/1-4 1-3/5")]
    [InlineData("Report!$5:$10", "5-10/1")]
    [InlineData("Report!$A$2:$XFD$3", "2-3/1-4 2-3/5")]
    [InlineData("Report!$A:$XFD", "1-8/1-4 9-10/1 1-3/5 -")]
    public void PrintAreaShouldEndAtLastUsedCellOfWholeColumnsAndRows(string formula, string expected)
    {
        // Arrange: column A is used down to row 10, the other columns down to row 3
        using var stream = CreatePagingWorkbook(10, 5, static sheet => sheet.Range("B4:E10").Clear(), document => SetPrintArea(document, formula));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PrintAreaShouldEndAtLastUsedCellOfWholeColumnsAndRows)}_{formula}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    [Theory]
    [InlineData("Report!$A:$A", 3, null, "1-8/1 9-11/1")]
    [InlineData("Report!$A:$A", null, 1, "1-8/1 9/1")]
    [InlineData("Report!$A$2:$A$1048576", 3, null, "2-9/1 10-11/1")]
    [InlineData("Report!$A$2:$A$1048576", null, 3, "2-9/1")]
    public void PrintAreaShouldEndAtLastUsedRowAfterRowsAreChanged(string formula, int? copiedRow, int? deletedRow, string expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(10, 1, postProcess: document => SetPrintArea(document, formula));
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
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PrintAreaShouldEndAtLastUsedRowAfterRowsAreChanged)}_{formula}_{deletedRow}", workbook);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    [Theory]
    [InlineData(null, 5)]
    [InlineData("Report!$A:$C", 5)]
    [InlineData("Report!$A$1:$C$8", 8)]
    public void PrintAreaShouldFillBlankRowsWithColumnStyle(string? formula, int expectedRowCount)
    {
        // Arrange: only A1 and C5 have a value, and column B has the fill of A1
        using var stream = CreatePagingWorkbook(1, 1, static sheet => sheet.Cell("C5").Value = "End", document =>
        {
            var styleIndex = TestWorkbookFactory.GetWorksheet(document).Descendants<Cell>().First().StyleIndex!.Value;
            TestWorkbookFactory.SetSheetFormat(
                document,
                new SheetFormatProperties { DefaultRowHeight = 13.5d },
                new Column { Min = 1, Max = 1, Width = 20d, CustomWidth = true },
                new Column { Min = 2, Max = 2, Width = 20d, CustomWidth = true, Style = styleIndex },
                new Column { Min = 3, Max = 3, Width = 20d, CustomWidth = true });
            if (formula is not null)
            {
                SetPrintArea(document, formula);
            }
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PrintAreaShouldFillBlankRowsWithColumnStyle)}_{formula}", stream);

        // Assert
        Assert.Equal(expectedRowCount, TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d)).Count(static x => Math.Abs(x.X - 146.4d) < 0.01d));
    }

    [Theory]
    [InlineData("Report!$C$1:$D$4", 1)]
    [InlineData("Report!$D:$F", 0)]
    [InlineData("Report!$10:$12", 0)]
    public void PrintAreaShouldPrintBlankPageOnlyForBoundedRange(string formula, int expectedPageCount)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook =>
            {
                workbook.AddWorksheet("Report").Cell("A1").Value = "Report";
                workbook.AddWorksheet("Other").Cell("A1").Value = "Other";
            },
            document => SetPrintArea(document, formula));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PrintAreaShouldPrintBlankPageOnlyForBoundedRange)}_{formula}", stream);

        // Assert
        Assert.Equal(expectedPageCount + 1, TestHelper.GetPageCount(pdfBytes));
        Assert.DoesNotContain("Report", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    //--------------------------------------------------------------------------------
    // Formula
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("Report!Detail", "2-3/1-2")]
    [InlineData("Detail", "1-6/1-4")]
    [InlineData("Total", "5/1-3")]
    [InlineData("Report!Total", "5/1-3")]
    [InlineData("Report!Detail,Total", "2-3/1-2 5/1-3")]
    [InlineData("report!detail", "2-3/1-2")]
    [InlineData("Report!Both", "2-3/1-2")]
    [InlineData("Both", "5/1-3")]
    [InlineData("Nested", "2-3/1-2")]
    [InlineData("A", "4/2-3")]
    public void PrintAreaShouldResolveDefinedNames(string formula, string expected)
    {
        // Arrange: Excel finds the names of a sheet only through the sheet name
        using var stream = CreatePagingWorkbook(6, 4, postProcess: document => TestWorkbookFactory.SetDefinedNames(
            document,
            new DefinedName(formula) { Name = "_xlnm.Print_Area", LocalSheetId = 0u },
            new DefinedName("Report!$A$2:$B$3") { Name = "Detail", LocalSheetId = 0u },
            new DefinedName("Report!$A$5:$C$5") { Name = "Total" },
            new DefinedName("Report!$A$2:$B$3") { Name = "Both", LocalSheetId = 0u },
            new DefinedName("Report!$A$5:$C$5") { Name = "Both" },
            new DefinedName("Report!Detail") { Name = "Nested" },
            new DefinedName("Report!$B$4:$C$4") { Name = "A" }));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PrintAreaShouldResolveDefinedNames)}_{formula}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCells(pdfBytes));
    }

    [Theory]
    [InlineData("'O''Brien, #1 (2)'!$A$1:$B$2")]
    [InlineData("'o''brien, #1 (2)'!$A$1:$B$2")]
    public void PrintAreaShouldResolveQuotedSheetName(string formula)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(3, 3, static sheet => sheet.Name = "O'Brien, #1 (2)", document => SetPrintArea(document, formula));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PrintAreaShouldResolveQuotedSheetName)}_{formula[1]}", stream);

        // Assert
        Assert.Equal("1-2/1-2", TestHelper.GetPageCells(pdfBytes));
    }

    [Theory]
    [InlineData("#REF!")]
    [InlineData("Report!$A$1:$B$2,Report!#REF!")]
    [InlineData("Report!$A$1:$B$2 Report!$C$3")]
    [InlineData("Other!$A$1:$B$2")]
    [InlineData("Missing!$A$1:$B$2")]
    public void PrintAreaShouldPrintWholeSheetForInvalidReference(string formula)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(3, 3, static sheet => sheet.Workbook.AddWorksheet("Other"), document => SetPrintArea(document, formula));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var (pdfBytes, warnings) = GenerateWithWarnings($"{nameof(PrintAreaShouldPrintWholeSheetForInvalidReference)}_{formula}", workbook);

        // Assert: Excel ignores these print areas as well
        Assert.Equal("1-3/1-3", TestHelper.GetPageCells(pdfBytes));
        Assert.Empty(warnings);
    }

    [Fact]
    public void PrintAreaShouldBelongToSheetByPositionInWorkbook()
    {
        // Arrange: a chart sheet between the worksheets counts as a sheet
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook =>
            {
                var first = workbook.AddWorksheet("First");
                first.Cell("A1").Value = "FirstInside";
                first.Cell("A2").Value = "FirstOutside";
                var second = workbook.AddWorksheet("Second");
                second.Cell("A1").Value = "SecondInside";
                second.Cell("A2").Value = "SecondOutside";
            },
            static document =>
            {
                var workbookPart = document.WorkbookPart!;
                var chartsheetPart = workbookPart.AddNewPart<ChartsheetPart>();
                chartsheetPart.Chartsheet = new Chartsheet(new ChartSheetViews(new ChartSheetView { WorkbookViewId = 0u }));
                workbookPart.Workbook!.Sheets!.InsertAt(new Sheet { Name = "Chart", SheetId = 10u, Id = workbookPart.GetIdOfPart(chartsheetPart) }, 1);
                TestWorkbookFactory.SetDefinedNames(document, new DefinedName("Second!$A$1") { Name = "_xlnm.Print_Area", LocalSheetId = 2u });
            });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PrintAreaShouldBelongToSheetByPositionInWorkbook), stream);

        // Assert
        Assert.Equal(2, TestHelper.GetPageCount(pdfBytes));
        Assert.Equal("FirstInsideFirstOutside", TestHelper.GetPageText(pdfBytes, 1));
        Assert.Equal("SecondInside", TestHelper.GetPageText(pdfBytes, 2));
    }

    private static void SetPrintArea(SpreadsheetDocument document, string formula) =>
        TestWorkbookFactory.SetDefinedNames(document, new DefinedName(formula) { Name = "_xlnm.Print_Area", LocalSheetId = 0u });
}
