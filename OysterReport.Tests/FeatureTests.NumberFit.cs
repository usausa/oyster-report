namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Theory]
    [InlineData(1234.5678d, "General", 12d, "1234.5678@48,254")]
    [InlineData(1234.5678d, "General", 11.5d, "1234.568@83,254")]
    [InlineData(1234.5678d, "General", 10d, "1234.57@72,254")]
    [InlineData(1234.5678d, "General", 6d, "1235@28,254")]
    [InlineData(1234.5678d, "General", 5d, "###@32,254")]
    [InlineData(1234567d, "General", 8d, "1E+06@61,254")]
    [InlineData(-1234.5678d, "General\"円\"", 10d, "-1235円@87,254")]
    [InlineData(1234.5678d, "@", 6d, "1235@16,254")]
    [InlineData(2.5d, "@", 0.5d, "")]
    [InlineData(2.5d, "General", 1.5d, "3@9,254")]
    [InlineData(2.5d, "General", 0.5d, "3@-13,254")]
    [InlineData(-2.5d, "General", 0.5d, "#@-13,254")]
    public void NumberFitShouldReduceDigits(double value, string format, double columnWidth, string expected)
    {
        // Arrange: digits are 58 dots wide
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = value;
                cell.Style.NumberFormat.Format = format;
            },
            columnWidth: columnWidth);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(NumberFitShouldReduceDigits)}_{value}_{format}_{columnWidth}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(false, "1234.57@49,254")]
    [InlineData(true, "1234.6@101,254 1234.6@103.9,254")]
    public void NumberFitShouldCountWidthOfBoldDigits(bool isBold, string expected)
    {
        // Arrange: a bold digit is one dot wider
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = 1234.5678d;
                cell.Style.Font.Bold = isBold;
            },
            columnWidth: 9.5d);
        var font = File.ReadAllBytes(TestHelper.IpaExGothicFontPath);
        TestHelper.FindFontTable(font, "head")[17] = 0x03;

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(NumberFitShouldCountWidthOfBoldDigits)}_{isBold}", stream, new TestFontResolver(font));

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(1234.5678d, "General", "#######@31,254")]
    [InlineData(123456d, "General", "#######@31,254")]
    [InlineData(12345d, "General", "12345@16,254")]
    [InlineData(1234.5d, "0.00", "#######@31,254")]
    [InlineData(12d, "0.00", "12.00@50,254")]
    public void NumberFitShouldIncludeIndent(double value, string format, string expected)
    {
        // Arrange: every number fits in the cell without the indent
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = value;
                cell.Style.NumberFormat.Format = format;
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
                cell.Style.Alignment.Indent = 1;
            },
            columnWidth: 10d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(NumberFitShouldIncludeIndent)}_{value}_{format}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(1234.5678d, "0.00", 6d, "####@26,254")]
    [InlineData(1234.5678d, "0.00", 0.5d, "")]
    [InlineData(45672d, "yyyy/m/d", 8d, "#####@43,254")]
    [InlineData(-1d, "yyyy/m/d", 20d, "###############@29,254")]
    [InlineData(true, "General", 4d, "##@38,254")]
    [InlineData(XLError.NoValueAvailable, "General", 4d, "##@38,254")]
    public void NumberFitShouldFillCellWithHashes(object value, string format, double columnWidth, string expected)
    {
        // Arrange: the alignment and the indent of the cell have no effect
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                cell.Style.NumberFormat.Format = format;
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                cell.Style.Alignment.Indent = 1;
            },
            columnWidth: columnWidth);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(NumberFitShouldFillCellWithHashes)}_{value}_{format}_{columnWidth}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(1234d, "_ \"¥\"* #,##0_ ;_ \"¥\"* -#,##0_ ;_ \"¥\"* \"-\"_ ;_ @_ ", XLAlignmentHorizontalValues.General, "¥@41,254 1,234@163,254")]
    [InlineData(0d, "_ \"¥\"* #,##0_ ;_ \"¥\"* -#,##0_ ;_ \"¥\"* \"-\"_ ;_ @_ ", XLAlignmentHorizontalValues.General, "¥@41,254 -@386,254")]
    [InlineData("あ", "_ \"¥\"* #,##0_ ;_ \"¥\"* -#,##0_ ;_ \"¥\"* \"-\"_ ;_ @_ ", XLAlignmentHorizontalValues.General, " あ @16,254")]
    [InlineData(12d, "0*-", XLAlignmentHorizontalValues.General, "12---------@16,254")]
    [InlineData(12d, "*-0", XLAlignmentHorizontalValues.Center, "---------@27,254 12@328,254")]
    [InlineData(12d, "0_)", XLAlignmentHorizontalValues.General, "12@297,254")]
    [InlineData(1.5d, "?0.0?", XLAlignmentHorizontalValues.General, "1.5@246,254")]
    [InlineData("あ", "@*.", XLAlignmentHorizontalValues.General, "あ..............@16,254")]
    public void NumberFitShouldFillBlanks(object value, string format, XLAlignmentHorizontalValues horizontal, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                cell.Style.NumberFormat.Format = format;
                cell.Style.Alignment.Horizontal = horizontal;
            },
            columnWidth: 10d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(NumberFitShouldFillBlanks)}_{value}_{format.Length}_{horizontal}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("あい", "@*.", 4d, "##@38,254")]
    [InlineData("あい", "*.@", 4d, "あい@16,254")]
    public void NumberFitShouldFitTextWithRepeatedCharacter(string value, string format, double columnWidth, string expected)
    {
        // Arrange: the text does not fit in the cell
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = value;
                cell.Style.NumberFormat.Format = format;
            },
            columnWidth: columnWidth);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(NumberFitShouldFitTextWithRepeatedCharacter)}_{format}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(1234.5678d, "General", XLAlignmentHorizontalValues.General, "1235@30,254")]
    [InlineData(1234.5678d, "General", XLAlignmentHorizontalValues.Left, "1235@16,254")]
    [InlineData(1234.5678d, "General", XLAlignmentHorizontalValues.Distributed, "1235@23,254")]
    [InlineData(12d, "0\" \"", XLAlignmentHorizontalValues.General, "12@146,254")]
    [InlineData(12d, "0_)", XLAlignmentHorizontalValues.General, "12@146,254")]
    [InlineData(1d, "*-0", XLAlignmentHorizontalValues.General, "-----1@16,254")]
    [InlineData(1d, "*-0", XLAlignmentHorizontalValues.Right, "-----1@39,254")]
    [InlineData("あ", "@*-", XLAlignmentHorizontalValues.General, "あ----@16,254")]
    public void NumberFitShouldKeepWrappedValueInLine(object value, string format, XLAlignmentHorizontalValues horizontal, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                cell.Style.NumberFormat.Format = format;
                cell.Style.Alignment.WrapText = true;
                cell.Style.Alignment.Horizontal = horizontal;
            },
            columnWidth: 6d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(NumberFitShouldKeepWrappedValueInLine)}_{value}_{format.Length}_{horizontal}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }
}
