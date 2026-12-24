namespace OysterReport.Tests.Internal.OpenXml;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

public sealed class WorksheetLoaderTests
{
    //--------------------------------------------------------------------------------
    // Rows and cells without references
    //--------------------------------------------------------------------------------

    [Fact]
    public void LoadShouldNumberRowsAndCellsFromOneWhenReferencesOmitted()
    {
        // Arrange
        using var stream = CreateWorkbookWithoutReferences(["A1", "B1", "A2", "B2"], static _ => true, static _ => true);

        // Act
        using var template = new TemplateWorkbook(stream);

        // Assert
        AssertCellTexts(template, ["A1", "B1", "A2", "B2"]);
    }

    [Fact]
    public void LoadShouldPlaceRowsAndCellsWithoutReferenceAfterPreviousOnes()
    {
        // Arrange
        using var stream = CreateWorkbookWithoutReferences(
            ["B2", "C2", "A3", "D3", "E3", "A6", "A7", "B7"],
            static row => row is 3 or 7,
            static address => address is "C2" or "A3" or "E3" or "A7" or "B7");

        // Act
        using var template = new TemplateWorkbook(stream);

        // Assert
        AssertCellTexts(template, ["B2", "C2", "A3", "D3", "E3", "A6", "A7", "B7"]);
    }

    private static MemoryStream CreateWorkbookWithoutReferences(string[] addresses, Predicate<uint> removeRow, Predicate<string> removeCell) =>
        TestWorkbookFactory.CreateWorkbook(
            workbook =>
            {
                var sheet = workbook.AddWorksheet("Report");
                foreach (var address in addresses)
                {
                    sheet.Cell(address).Value = address;
                }
            },
            document =>
            {
                var worksheet = document.WorkbookPart!.WorksheetParts.First().Worksheet!;
                foreach (var row in worksheet.Descendants<Row>().Where(x => removeRow(x.RowIndex!.Value)))
                {
                    row.RowIndex = null;
                }

                foreach (var cell in worksheet.Descendants<Cell>().Where(x => removeCell(x.CellReference!.Value!)))
                {
                    cell.CellReference = null;
                }
            });

    private static void AssertCellTexts(TemplateWorkbook template, string[] addresses)
    {
        var cells = template.ReportWorkbook.Sheets[0].Cells.Where(static x => !String.IsNullOrEmpty(x.DisplayText)).ToList();
        Assert.Equal(addresses, cells.Select(static x => x.Address));
        Assert.Equal(addresses, cells.Select(static x => x.DisplayText));
    }

    //--------------------------------------------------------------------------------
    // Column widths and row heights (in dots of the Excel printout)
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("ＭＳ Ｐゴシック", 11d, 230, 385, 460, 581, 943, 46, 23, 1415)]
    [InlineData("游ゴシック", 11d, 255, 427, 510, 644, 1046, 51, 26, 1568)]
    [InlineData("Meiryo UI", 10d, 260, 436, 520, 657, 1066, 52, 26, 1599)]
    [InlineData("Calibri", 11d, 235, 396, 470, 591, 960, 47, 20, 1444)]
    [InlineData("Arial", 10d, 230, 388, 460, 578, 940, 46, 20, 1413)]
    public void LoadShouldResolveColumnWidthAsPrintedByExcel(string font, double size, params int[] expected)
    {
        // Arrange
        double[] widths = [5d, 8.38d, 10d, 12.625d, 20.5d, 1d, 0.5d, 30.75d];
        var columns = widths.Select(static (x, i) => new Column { Min = (uint)i + 1, Max = (uint)i + 1, Width = x, CustomWidth = true }).ToArray();
        using var stream = CreateSizedWorkbook("H1", font, size, new SheetFormatProperties { DefaultRowHeight = 13.5d }, columns);

        // Act
        using var template = new TemplateWorkbook(stream);

        // Assert
        Assert.Equal(expected, template.ReportWorkbook.Sheets[0].Columns.Select(static x => ToDots(x.WidthPoint)));
    }

    [Theory]
    [InlineData("ＭＳ Ｐゴシック", 11d, null, null, 414)]
    [InlineData("ＭＳ Ｐゴシック", 11d, 12u, null, 598)]
    [InlineData("ＭＳ Ｐゴシック", 11d, null, 12.625d, 581)]
    [InlineData("ＭＳ Ｐゴシック", 11d, 12u, 9d, 414)]
    [InlineData("Calibri", 11d, null, null, 430)]
    [InlineData("Calibri", 11d, 12u, null, 645)]
    [InlineData("Calibri", 11d, null, 9d, 423)]
    [InlineData("Arial", 24d, null, null, 987)]
    public void LoadShouldResolveDefaultColumnWidthAsPrintedByExcel(string font, double size, uint? baseColumnWidth, double? defaultColumnWidth, int expected)
    {
        // Arrange
        var format = new SheetFormatProperties
        {
            DefaultRowHeight = 13.5d,
            BaseColumnWidth = baseColumnWidth is null ? null : new UInt32Value(baseColumnWidth.Value),
            DefaultColumnWidth = defaultColumnWidth is null ? null : new DoubleValue(defaultColumnWidth.Value)
        };
        using var stream = CreateSizedWorkbook("C1", font, size, format);

        // Act
        using var template = new TemplateWorkbook(stream);

        // Assert
        Assert.Equal([expected, expected, expected], template.ReportWorkbook.Sheets[0].Columns.Select(static x => ToDots(x.WidthPoint)));
    }

    [Fact]
    public void LoadShouldTreatColumnWithoutWidthAsZeroWidth()
    {
        // Arrange
        using var stream = CreateSizedWorkbook("D1", "ＭＳ Ｐゴシック", 11d, new SheetFormatProperties { DefaultRowHeight = 13.5d }, new Column { Min = 2, Max = 3, Style = 0 });

        // Act
        using var template = new TemplateWorkbook(stream);

        // Assert
        Assert.Equal([414, 0, 0, 414], template.ReportWorkbook.Sheets[0].Columns.Select(static x => ToDots(x.WidthPoint)));
    }

    [Theory]
    [InlineData("ＭＳ Ｐゴシック", 11d, 13.5d, 75, 102, 113, 141)]
    [InlineData("游ゴシック", 11d, 18.75d, 81, 154, 123, 154)]
    [InlineData("Meiryo UI", 10d, 14.25d, 82, 118, 124, 155)]
    [InlineData("Calibri", 11d, 15d, 80, 121, 121, 151)]
    [InlineData("Arial", 10d, 12.75d, 80, 103, 121, 151)]
    public void LoadShouldResolveRowHeightAsPrintedByExcel(string font, double size, double defaultRowHeight, params int[] expected)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook =>
            {
                var sheet = workbook.AddWorksheet("Report");
                for (var row = 1; row <= 4; row++)
                {
                    sheet.Cell(row, 1).Value = row;
                }
            },
            document =>
            {
                TestWorkbookFactory.SetStandardFont(document, font, size);
                TestWorkbookFactory.SetSheetFormat(document, new SheetFormatProperties { DefaultRowHeight = defaultRowHeight });
                SetRowHeights(document, 10d, null, 15d, 18.75d);
            });

        // Act
        using var template = new TemplateWorkbook(stream);

        // Assert
        Assert.Equal(expected, template.ReportWorkbook.Sheets[0].Rows.Select(static x => ToDots(x.HeightPoint)));
    }

    [Theory]
    [InlineData(5d, 38)]
    [InlineData(5.2d, 39)]
    [InlineData(5.35d, 41)]
    [InlineData(10.3d, 78)]
    [InlineData(11.45d, 86)]
    [InlineData(12.55d, 95)]
    [InlineData(13.595d, 102)]
    [InlineData(14.1d, 106)]
    [InlineData(14.8d, 112)]
    [InlineData(27.75d, 209)]
    public void LoadShouldRoundRowHeightAsPrintedByExcel(double height, int expected)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook => workbook.AddWorksheet("Report").Cell("A1").Value = "Text",
            document =>
            {
                TestWorkbookFactory.SetStandardFont(document, "ＭＳ Ｐゴシック", 11d);
                SetRowHeights(document, height);
            });

        // Act
        using var template = new TemplateWorkbook(stream);

        // Assert
        Assert.Equal(expected, ToDots(Assert.Single(template.ReportWorkbook.Sheets[0].Rows).HeightPoint));
    }

    [Theory]
    [InlineData("ＭＳ Ｐゴシック", 11d, 102)]
    [InlineData("Calibri", 11d, 121)]
    public void LoadShouldUseStandardRowHeightWhenSheetFormatOmitted(string font, double size, int expected)
    {
        // Arrange
        using var stream = CreateSizedWorkbook("A1", font, size, null);

        // Act
        using var template = new TemplateWorkbook(stream);

        // Assert
        Assert.Equal(expected, ToDots(template.ReportWorkbook.Sheets[0].DefaultRowHeightPoint));
        Assert.Equal(expected, ToDots(Assert.Single(template.ReportWorkbook.Sheets[0].Rows).HeightPoint));
    }

    private static MemoryStream CreateSizedWorkbook(string address, string font, double size, SheetFormatProperties? format, params Column[] columns) =>
        TestWorkbookFactory.CreateWorkbook(
            workbook => workbook.AddWorksheet("Report").Cell(address).Value = "Text",
            document =>
            {
                TestWorkbookFactory.SetStandardFont(document, font, size);
                TestWorkbookFactory.SetSheetFormat(document, format, columns);
                SetRowHeights(document, [null]);
            });

    private static void SetRowHeights(SpreadsheetDocument document, params double?[] heights)
    {
        var rows = document.WorkbookPart!.WorksheetParts.First().Worksheet!.Descendants<Row>().ToList();
        for (var i = 0; i < heights.Length; i++)
        {
            rows[i].Height = heights[i] is { } height ? new DoubleValue(height) : null;
        }
    }

    private static int ToDots(double point)
    {
        var dots = point * 600d / 72d;
        Assert.Equal(Math.Round(dots), dots, 6);
        return (int)Math.Round(dots);
    }

    //--------------------------------------------------------------------------------
    // Style instance sharing
    //--------------------------------------------------------------------------------

    [Fact]
    public void LoadShouldShareStyleInstancesBetweenCellsWithSameStyle()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "One";
            sheet.Cell("B2").Value = "Two";
        });

        // Act
        using var template = new TemplateWorkbook(stream);
        var sheet = template.ReportWorkbook.Sheets[0];

        // Assert — styles are immutable, so cells with the same style index share one instance
        var first = sheet.FindCell(1, 1);
        var second = sheet.FindCell(2, 2);
        Assert.NotNull(first);
        Assert.NotNull(second);
        Assert.Same(first.Style, second.Style);
    }

    [Fact]
    public void CloneShouldKeepStyleInstancesSharedBetweenCells()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "One";
            sheet.Cell("B2").Value = "Two";
        });

        using var template = new TemplateWorkbook(stream);

        // Act
        using var clone = template.Clone();

        // Assert — cloning creates new instances but keeps the sharing between cells
        var original = template.ReportWorkbook.Sheets[0].FindCell(1, 1);
        var first = clone.ReportWorkbook.Sheets[0].FindCell(1, 1);
        var second = clone.ReportWorkbook.Sheets[0].FindCell(2, 2);
        Assert.NotNull(original);
        Assert.NotNull(first);
        Assert.NotNull(second);
        Assert.NotSame(original.Style, first.Style);
        Assert.Same(first.Style, second.Style);
    }
}
