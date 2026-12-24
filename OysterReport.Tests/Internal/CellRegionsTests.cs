namespace OysterReport.Tests.Internal;

public sealed class CellRegionsTests
{
    [Theory]
    [InlineData("", "A1", "")]
    [InlineData("B2", "A1:E5", "B")]
    [InlineData("B2", "C1:E5", "")]
    [InlineData("B2", "A3:E5", "")]
    [InlineData("E1 B2", "A1:E5", "B")]
    [InlineData("E1 B2", "A1:E1", "E")]
    public void FindFirstColumnShouldReturnFirstColumnWithValue(string values, string window, string expected)
    {
        Assert.Equal(expected, FindFirstColumn(values, window));
    }

    [Theory]
    [InlineData("B1 C2 D3", "A3:E3", "B")]
    [InlineData("B1 B2 C2 C3", "C3:E3", "C")]
    [InlineData("D1 C2 B3", "A1:E1", "D")]
    [InlineData("D1 C2 B3", "A2:E2", "C")]
    [InlineData("D1 C2 B3", "D3:E3", "D")]
    [InlineData("D1 C2 E2 B3 F3 F4 F5", "A5:G5", "B")]
    [InlineData("B1 B2 B3 C3 D3", "D1:E1", "D")]
    [InlineData("B1 C1 D1", "D1:E1", "D")]
    [InlineData("B1 C1 D1", "D2:E9", "")]
    public void FindFirstColumnShouldCoverRegionToBottomRight(string values, string window, string expected)
    {
        Assert.Equal(expected, FindFirstColumn(values, window));
    }

    [Theory]
    [InlineData("B1 C3", "A3:E3", "C")]
    [InlineData("B1 D1", "C1:E1", "D")]
    [InlineData("B1 B2 D4 D5", "A4:E5", "D")]
    public void FindFirstColumnShouldSplitRegionsAtBlank(string values, string window, string expected)
    {
        Assert.Equal(expected, FindFirstColumn(values, window));
    }

    [Theory]
    [InlineData("C1 D2 B3 A4 E4", "A3:E3", "B")]
    [InlineData("C1 C2 B2 A3", "A2:B2", "B")]
    [InlineData("C1 C2 B2 A3", "A3:B3", "A")]
    [InlineData("D1 E1 F1 G1 G2 G3 C4 G4 D5 G5 G6 G7", "D7:G7", "D")]
    public void FindFirstColumnShouldKeepEarlierRegion(string values, string window, string expected)
    {
        Assert.Equal(expected, FindFirstColumn(values, window));
    }

    [Theory]
    [InlineData("B1", "B1:D3", "C3:E3", "C")]
    [InlineData("", "B1:D3", "A1:E5", "")]
    [InlineData("A1", "B1:D3", "B2:E3", "")]
    [InlineData("B1 E4", "B1:D3", "A4:E4", "B")]
    [InlineData("F1", "B2:D3", "A1:G5", "F")]
    public void FindFirstColumnShouldFollowMergedRange(string values, string mergedRange, string window, string expected)
    {
        Assert.Equal(expected, FindFirstColumn(values, window, mergedRange));
    }

    [Fact]
    public void FindFirstColumnShouldIgnoreCellWithoutValue()
    {
        // Arrange
        var sheet = new ReportSheet();
        sheet.AddCell(new ReportCell { Row = 1, Column = 1 });
        sheet.AddCell(new ReportCell { Row = 1, Column = 3, Value = new ReportCellValue { Kind = CellValueKind.Text, RawValue = string.Empty } });

        // Act
        var result = new CellRegions(sheet, sheet.GetSortedCells()).FindFirstColumn(ParseRange("A1:E1"));

        // Assert
        Assert.Equal(3, result);
    }

    private static string FindFirstColumn(string values, string window, string? mergedRange = null)
    {
        var sheet = new ReportSheet();
        if (mergedRange is not null)
        {
            sheet.AddMergedRange(new ReportMergedRange { Range = ParseRange(mergedRange) });
        }

        foreach (var address in values.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            AddressHelper.ParseAddress(address, out var row, out var column);
            sheet.AddCell(new ReportCell { Row = row, Column = column, Value = new ReportCellValue { Kind = CellValueKind.Number, RawValue = 1d } });
        }

        var range = ParseRange(window);
        var result = new CellRegions(sheet, sheet.GetSortedCells()).FindFirstColumn(range);
        return result > range.EndColumn ? string.Empty : AddressHelper.ToAddress(1, result)[..^1];
    }

    private static ReportRange ParseRange(string reference)
    {
        var addresses = reference.Split(':');
        AddressHelper.ParseAddress(addresses[0], out var startRow, out var startColumn);
        AddressHelper.ParseAddress(addresses[^1], out var endRow, out var endColumn);
        return new ReportRange { StartRow = startRow, StartColumn = startColumn, EndRow = endRow, EndColumn = endColumn };
    }
}
