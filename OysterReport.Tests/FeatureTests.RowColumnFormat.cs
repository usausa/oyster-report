namespace OysterReport.Tests;

using DocumentFormat.OpenXml;

public sealed partial class FeatureTests
{
    [Theory]
    [InlineData("A1 C5", new[] { 12 }, "", "- 4/1-3")]
    [InlineData("A1 C5", new[] { 16, 17 }, "", "- 8/1-3")]
    [InlineData("A1 C5", new[] { 17 }, "", "-")]
    [InlineData("A1 C5", new[] { 17 }, "17=1:3", "- - 1/1-3")]
    [InlineData("A1 C5", new[] { 17 }, "18=1:3", "- - 1/1-3")]
    [InlineData("A1 C5 B32*", new[] { 17 }, "", "- - 1/1-3")]
    [InlineData("A1 C5 B17*", new[] { 17 }, "", "-")]
    [InlineData("A1 C5 A17* C17*", new[] { 17 }, "", "- - 1/2")]
    [InlineData("A1 F2*", new[] { 3 }, "", "3/1-4 3/1-2")]
    [InlineData("A1 F20*", new[] { 3 }, "", "3/1")]
    [InlineData("A1 F20", new[] { 3 }, "", "3/1-4 - - 3/1-2 - -")]
    [InlineData("A1 C5", new[] { 3 }, "3=1:6", "3/1-4 3/1-2")]
    [InlineData("A1 C5", new[] { 3 }, "5=1:3 5:6", "3/1-4 3/1-2")]
    [InlineData("A1 C5", new[] { 3 }, "3=1:2", "3/1-3")]
    [InlineData("A1 C5", new[] { 3 }, "3=1:16385", "3/1-3")]
    public void RowFormatShouldBePrintedAmongCellsOfSixteenRows(string cells, int[] rows, string spans, string expected)
    {
        // Arrange
        using var stream = CreateFormattedWorkbook(cells, rows, [], spans);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(RowFormatShouldBePrintedAmongCellsOfSixteenRows)}_{cells.Replace('*', '_')}_{rows[0]}_{spans.Replace(':', '-')}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetFilledCells(pdfBytes, (0d, 0d, 1d), 110.4d, 90.6d));
    }

    [Theory]
    [InlineData("A1 C5", new[] { 2 }, "", "1-5/2")]
    [InlineData("A1 C5", new[] { 4, 5 }, "", "-")]
    [InlineData("A1 C5", new[] { 4, 5 }, "5=1:5", "1-5/4 1-5/1")]
    [InlineData("A1 C5 C7*", new[] { 2 }, "", "1-7/2")]
    [InlineData("A1 C5", new[] { 2 }, "7=1:1", "1-7/2")]
    [InlineData("A1 C5 C17*", new[] { 2 }, "", "1-5/2")]
    [InlineData("A1 C5 A17* C17*", new[] { 2 }, "", "1-8/2 1-8/2 1/2")]
    [InlineData("A1 C5 C17* A18*", new[] { 2 }, "", "1-8/2 1-8/2 1-2/2")]
    [InlineData("A1 C5", new[] { 2 }, "17=1:3", "1-8/2 1-8/2 1/2")]
    [InlineData("A1 C5 J3*", new[] { 4, 5 }, "", "1-5/4 1-5/1")]
    [InlineData("A1 C17 C18*", new[] { 2 }, "", "1-8/2 1-8/2 1/2")]
    [InlineData("A1 E3* A17", new[] { 4, 5 }, "", "1-8/4 1-8/4 1/4 1-2,4-8/1")]
    public void ColumnFormatShouldBePrintedAmongCellsOfSixteenRows(string cells, int[] columns, string spans, string expected)
    {
        // Arrange
        using var stream = CreateFormattedWorkbook(cells, [], columns, spans);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(ColumnFormatShouldBePrintedAmongCellsOfSixteenRows)}_{cells.Replace('*', '_')}_{columns[0]}_{spans.Replace(':', '-')}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetFilledCells(pdfBytes, (0d, 1d, 0d), 110.4d, 90.6d));
    }

    // 8 rows and 4 columns fit on the page. The rows are blue, the columns are green, and an asterisk marks a blank cell with another font
    private static MemoryStream CreateFormattedWorkbook(string cells, int[] rows, int[] columns, string spans) =>
        CreatePagingWorkbook(
            1,
            1,
            sheet =>
            {
                Array.ForEach(rows, x => sheet.Row(x).Style.Fill.BackgroundColor = XLColor.Blue);
                foreach (var cell in cells.Split(' '))
                {
                    if (cell[^1] == '*')
                    {
                        sheet.Cell(cell[..^1]).Style.Font.SetFontSize(12d).Fill.SetPatternType(XLFillPatternValues.None);
                    }
                    else
                    {
                        sheet.Cell(cell).Value = cell;
                    }
                }
            },
            document =>
            {
                var styleIndex = TestWorkbookFactory.AddFillFormat(document, "FF00FF00");
                TestWorkbookFactory.SetSheetFormat(
                    document,
                    new SheetFormatProperties { DefaultRowHeight = 100d, CustomHeight = true },
                    Enumerable.Range(1, 10).Select(x => new Column { Min = (uint)x, Max = (uint)x, Width = 20d, CustomWidth = true, Style = columns.Contains(x) ? styleIndex : 0u }).ToArray());
                SetSpans(TestWorkbookFactory.GetWorksheet(document).GetFirstChild<SheetData>()!, spans);
            });

    // Only one row has spans (e.g. "17=1:3"), and the heights are written because Excel measures the other rows
    private static void SetSpans(SheetData sheetData, string spans)
    {
        var values = (spans.Length == 0 ? "0=" : spans).Split('=');
        var target = UInt32.Parse(values[0], CultureInfo.InvariantCulture);
        if ((target > 0) && sheetData.Elements<Row>().All(x => x.RowIndex!.Value != target))
        {
            sheetData.InsertBefore(new Row { RowIndex = target }, sheetData.Elements<Row>().FirstOrDefault(x => x.RowIndex!.Value > target));
        }

        foreach (var row in sheetData.Elements<Row>())
        {
            row.Height = 100d;
            row.CustomHeight = true;
            row.Spans = row.RowIndex!.Value == target ? new ListValue<StringValue> { InnerText = values[1] } : null;
        }
    }
}
