namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Theory]
    [InlineData(12d, XLAlignmentHorizontalValues.General, 0, false, "-------------@16,254")]
    [InlineData("あ", XLAlignmentHorizontalValues.Center, 0, false, "@@@@@@29,254")]
    [InlineData(true, XLAlignmentHorizontalValues.General, 0, false, "@@@@@@29,254")]
    [InlineData(12d, XLAlignmentHorizontalValues.Fill, 0, false, "-------------@16,254")]
    [InlineData(12d, XLAlignmentHorizontalValues.General, 0, true, "-------------@16,254")]
    [InlineData("あ", XLAlignmentHorizontalValues.General, 90, false, "@@↑@425,263")]
    [InlineData(12d, XLAlignmentHorizontalValues.General, 255, false, "-@214.5,151 -@214.5,253")]
    public void RepeatedCharacterShouldFillCellWithoutValue(object value, XLAlignmentHorizontalValues horizontal, int rotation, bool isWrapped, string expected)
    {
        // Arrange: the format has no place for the value
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                cell.Style.NumberFormat.Format = "*-;*-;*-;*@";
                cell.Style.Alignment.Horizontal = horizontal;
                cell.Style.Alignment.TextRotation = rotation;
                cell.Style.Alignment.WrapText = isWrapped;
            },
            columnWidth: 10d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(RepeatedCharacterShouldFillCellWithoutValue)}_{value}_{horizontal}_{rotation}_{isWrapped}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("\"¥\"*-#,##0", XLAlignmentHorizontalValues.Left, 0, "¥---------@16,254 1,234@372,254")]
    [InlineData("\"¥\"*-#,##0", XLAlignmentHorizontalValues.Left, 1, "¥----@154,254 1,234@372,254")]
    [InlineData("\"¥\"*-#,##0", XLAlignmentHorizontalValues.Right, 0, "¥---------1,234@17,254")]
    [InlineData("\"¥\"*-#,##0", XLAlignmentHorizontalValues.Right, 1, "¥----1,234@44,254")]
    [InlineData("\"¥\"*-#,##0\" \"", XLAlignmentHorizontalValues.Right, 1, "¥----1,234 @19,254")]
    [InlineData("\"¥\"*-#,##0_ ", XLAlignmentHorizontalValues.Right, 1, "¥----@19,254 1,234@347,254")]
    [InlineData("\"¥\"*-#,##0_)", XLAlignmentHorizontalValues.Right, 1, "¥---@46,254 1,234@341,254")]
    [InlineData("\"¥\"*-#,##0;0_ ", XLAlignmentHorizontalValues.Right, 1, "¥----1,234@44,254")]
    public void RepeatedCharacterShouldReserveIndent(string format, XLAlignmentHorizontalValues horizontal, int indent, string expected)
    {
        // Arrange: the part after the repeated character moves by the right indent only when the format has no blank
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = 1234d;
                cell.Style.NumberFormat.Format = format;
                cell.Style.Alignment.Horizontal = horizontal;
                cell.Style.Alignment.Indent = indent;
            },
            columnWidth: 14d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(RepeatedCharacterShouldReserveIndent)}_{format.Length}_{horizontal}_{indent}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(1234d, "*-0", XLAlignmentHorizontalValues.General, "1234@16,254")]
    [InlineData(1234d, "*-0", XLAlignmentHorizontalValues.Right, "1234@28,254")]
    [InlineData(123d, "\"¥\"*-0", XLAlignmentHorizontalValues.General, "¥@16,254 123@86,254")]
    [InlineData(true, "*-@", XLAlignmentHorizontalValues.General, "TRUE@22,254")]
    public void RepeatedCharacterShouldAlignValueWhenNothingFits(object value, string format, XLAlignmentHorizontalValues horizontal, string expected)
    {
        // Arrange: the rest of the cell is narrower than the repeated character
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                cell.Style.NumberFormat.Format = format;
                cell.Style.Alignment.Horizontal = horizontal;
            },
            columnWidth: 6d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(RepeatedCharacterShouldAlignValueWhenNothingFits)}_{value}_{format.Length}_{horizontal}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(12d, "\"¥\"*-0", XLAlignmentHorizontalValues.General, 0, "¥@16,254 12@328,254")]
    [InlineData(12d, "\"¥\"*-0", XLAlignmentHorizontalValues.Center, 0, "¥@147,254 12@328,254")]
    [InlineData(12d, "\"¥\"*-0", XLAlignmentHorizontalValues.Right, 0, "¥12@270,254")]
    [InlineData(12d, "\"¥\"*-0", XLAlignmentHorizontalValues.Fill, 0, "¥12¥12@16,254")]
    [InlineData(12d, "\"¥\"*-0", XLAlignmentHorizontalValues.General, 90, "¥12↑@425,263")]
    [InlineData(12d, "\"¥\"*-0", XLAlignmentHorizontalValues.General, 255, "¥@205.5,77 1@205.5,166 2@205.5,255")]
    [InlineData(12d, "*-0", XLAlignmentHorizontalValues.General, 0, "12@16,254")]
    [InlineData(12d, "*-0", XLAlignmentHorizontalValues.Center, 0, "12@176,254")]
    [InlineData(-12d, "*-General", XLAlignmentHorizontalValues.General, 0, "-@16,254 12@328,254")]
    [InlineData(-12d, "*-General\"円\"", XLAlignmentHorizontalValues.General, 0, "-@16,254 12円@236,254")]
    [InlineData("あ", "\"[\"@*-\"]\"", XLAlignmentHorizontalValues.General, 0, "[あ@16,254 ]@416,254")]
    [InlineData("あ", "\"[\"@*-\"]\"", XLAlignmentHorizontalValues.Fill, 0, "[あ][あ]@16,254")]
    public void RepeatedCharacterShouldBeRemovedWhenShrunk(object value, string format, XLAlignmentHorizontalValues horizontal, int rotation, string expected)
    {
        // Arrange: the value fits in the cell
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                cell.Style.NumberFormat.Format = format;
                cell.Style.Alignment.Horizontal = horizontal;
                cell.Style.Alignment.TextRotation = rotation;
                cell.Style.Alignment.ShrinkToFit = true;
            },
            columnWidth: 10d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(RepeatedCharacterShouldBeRemovedWhenShrunk)}_{value}_{format.Length}_{horizontal}_{rotation}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, 1d, "\"¥\"*-0", 0, "¥---1↑@97,263")]
    [InlineData(-90, 1d, "\"¥\"*-0", 1, "####↓@421,23")]
    [InlineData(90, "あ", "@*.", 0, "あ......↑@97,263")]
    [InlineData(90, "あ", "@*.", 1, "あ↑@235,263")]
    [InlineData(90, "あいうえお", "@*.", 0, "####↑@491,255")]
    [InlineData(90, "あいうえお", "@*.", 1, "あいうえお↑@235,263")]
    [InlineData(90, "あいうえお", "*.@", 0, "あいうえお↑@97,263")]
    [InlineData(255, 1d, "*-0", 0, "-@50.5,151 1@38,253")]
    [InlineData(255, 1d, "*-0", 1, "1@38,115")]
    [InlineData(255, "あ", "*-@", 0, "-@50.5,49 -@50.5,151 あ@21,253")]
    [InlineData(255, true, "*-@", 0, "R@37,49 U@32.5,151 E@39.5,253")]
    public void RepeatedCharacterShouldFillRotatedCell(int rotation, object value, string format, int indent, string expected)
    {
        // Arrange: numbers in a column are filled by the count of the letters, and texts are filled by their width
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
            cell.Style.NumberFormat.Format = format;
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.Indent = indent;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(RepeatedCharacterShouldFillRotatedCell)}_{rotation}_{value}_{format[0] == '*'}_{indent}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }
}
