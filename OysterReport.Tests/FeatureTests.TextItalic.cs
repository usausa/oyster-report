namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Theory]
    [InlineData(XLAlignmentHorizontalValues.Left, false, "あいう@16,85")]
    [InlineData(XLAlignmentHorizontalValues.Center, false, "あいう@318,85")]
    [InlineData(XLAlignmentHorizontalValues.Right, false, "あいう@613,85")]
    [InlineData(XLAlignmentHorizontalValues.CenterContinuous, false, "あいう@318,85")]
    [InlineData(XLAlignmentHorizontalValues.Distributed, false, "あ@16,85 い@407.5,85 う@799,85")]
    [InlineData(XLAlignmentHorizontalValues.Center, true, "あいう@315,85")]
    [InlineData(XLAlignmentHorizontalValues.Right, true, "あいう@615,85")]
    [InlineData(XLAlignmentHorizontalValues.CenterContinuous, true, "あいう@318,85")]
    public void TextItalicShouldReserveWidthForSlant(XLAlignmentHorizontalValues horizontal, bool isWrapped, string expected)
    {
        // Arrange: a fifth of the ascent is reserved on the right side of the letters
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいう";
            cell.Style.Font.Italic = true;
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            cell.Style.Alignment.WrapText = isWrapped;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextItalicShouldReserveWidthForSlant)}_{horizontal}_{isWrapped}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Fact]
    public void TextItalicShouldReserveWidthForItalicFace()
    {
        // Arrange: the system has an italic face, so the letters are not slanted by the library
        using var stream = CreateTextWorkbook(static cell =>
        {
            cell.Value = "H";
            cell.Style.Font.FontName = "Arial";
            cell.Style.Font.Italic = true;
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
        });

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextItalicShouldReserveWidthForItalicFace), stream);

        // Assert
        Assert.Equal("H@821,247", TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentHorizontalValues.Left, false, "あいうえおかきくけ1@16,85")]
    [InlineData(XLAlignmentHorizontalValues.Left, true, "あいうえおかきくけ@16,85 1@16,187")]
    [InlineData(XLAlignmentHorizontalValues.Justify, true, "あ@16,85 い@113.9,85 う@211.8,85 え@309.6,85 お@407.5,85 か@505.4,85 き@603.2,85 く@701.1,85 け@799,85 1@16,187")]
    public void TextItalicShouldWrapBeforeSlant(XLAlignmentHorizontalValues horizontal, bool isItalic, string expected)
    {
        // Arrange: the letters fit in the cell, but the slant does not
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいうえおかきくけ1";
            cell.Style.Font.Italic = isItalic;
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            cell.Style.Alignment.WrapText = true;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextItalicShouldWrapBeforeSlant)}_{horizontal}_{isItalic}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentHorizontalValues.Right, false, "あいうえおかきくけ1@18,254")]
    [InlineData(XLAlignmentHorizontalValues.Right, true, "あいうえおかきくけ1@43,254")]
    [InlineData(XLAlignmentHorizontalValues.CenterContinuous, false, "あいうえおかきくけ1@21,254")]
    [InlineData(XLAlignmentHorizontalValues.CenterContinuous, true, "あいうえおかきくけ1@18,254")]
    public void TextItalicShouldShrinkToFitWithSlant(XLAlignmentHorizontalValues horizontal, bool isItalic, string expected)
    {
        // Arrange: the slant is reserved on both sides, or on one side when the text is centered across cells
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいうえおかきくけ1";
            cell.Style.Font.Italic = isItalic;
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.ShrinkToFit = true;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextItalicShouldShrinkToFitWithSlant)}_{horizontal}_{isItalic}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Fact]
    public void TextItalicShouldLowerSizeUntilSlantFits()
    {
        // Arrange: the letters fit at 98 %, but the slant fits at 97 %
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "1234567890123456";
                cell.Style.Font.Italic = true;
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
                cell.Style.Alignment.ShrinkToFit = true;
            },
            columnWidth: 21.125d);

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextItalicShouldLowerSizeUntilSlantFits), stream);

        // Assert
        Assert.Equal("1234567890123456@45,254", TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(123456789012345d, "0", 19.625d, false, "123456789012345@17,254")]
    [InlineData(123456789012345d, "0", 19.625d, true, "##############@42,254")]
    [InlineData(12345678901d, "General", 14.625d, false, "12345678901@19,254")]
    [InlineData(12345678901d, "General", 14.625d, true, "1.2346E+10@95,254")]
    [InlineData(1d, "*-0", 20d, false, "-------------------------@16,254 1@846,254")]
    [InlineData(1d, "*-0", 20d, true, "------------------------@16,254 1@846,254")]
    public void TextItalicShouldFitValuesWithSlant(double value, string format, double columnWidth, bool isItalic, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = value;
                cell.Style.NumberFormat.Format = format;
                cell.Style.Font.Italic = isItalic;
            },
            columnWidth: columnWidth);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextItalicShouldFitValuesWithSlant)}_{value}_{format.Length}_{isItalic}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("あ", "@*-", 20d, true, false, "あ------------------------@16,254")]
    [InlineData("あ", "@*-", 20d, true, true, "あ-----------------------@16,254")]
    [InlineData(1d, "*-0", 20d, true, false, "-------------------------1@16,254")]
    [InlineData(1d, "*-0", 20d, true, true, "------------------------1@16,254")]
    [InlineData("123456789012345", "@*-", 19.625d, false, false, "123456789012345@16,254")]
    [InlineData("123456789012345", "@*-", 19.625d, false, true, "##############@42,254")]
    public void TextItalicShouldFillCellWithSlant(object value, string format, double columnWidth, bool isWrapped, bool isItalic, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                cell.Style.NumberFormat.Format = format;
                cell.Style.Font.Italic = isItalic;
                cell.Style.Alignment.WrapText = isWrapped;
            },
            columnWidth: columnWidth);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextItalicShouldFillCellWithSlant)}_{value}_{isItalic}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, XLAlignmentVerticalValues.Top, false, "あい↑@97,215")]
    [InlineData(90, XLAlignmentVerticalValues.Center, false, "あい↑@97,239")]
    [InlineData(90, XLAlignmentVerticalValues.Bottom, false, "あい↑@97,263")]
    [InlineData(90, XLAlignmentVerticalValues.Distributed, false, "あ↑@97,263 い↑@97,123")]
    [InlineData(90, XLAlignmentVerticalValues.Top, true, "あい↑@97,215")]
    [InlineData(-90, XLAlignmentVerticalValues.Top, false, "あい↓@27,31")]
    [InlineData(-90, XLAlignmentVerticalValues.Center, false, "あい↓@27,55")]
    [InlineData(-90, XLAlignmentVerticalValues.Bottom, false, "あい↓@27,79")]
    public void TextItalicShouldShiftRotatedText(int rotation, XLAlignmentVerticalValues vertical, bool isWrapped, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あい";
            cell.Style.Font.Italic = true;
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            cell.Style.Alignment.Vertical = vertical;
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.WrapText = isWrapped;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextItalicShouldShiftRotatedText)}_{rotation}_{vertical}_{isWrapped}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("あい1", 90, "あい↑@783,263 1↑@885,263")]
    [InlineData(1234d, 90, "###↑@491,234")]
    public void TextItalicShouldFitRotatedTextWithSlant(object value, int rotation, string expected)
    {
        // Arrange: the letters fit in the height of the cell, but the slant does not
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
            cell.Style.Font.Italic = true;
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.WrapText = value is string;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextItalicShouldFitRotatedTextWithSlant)}_{value}_{rotation}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(false, 1)]
    [InlineData(true, 2)]
    public void TextItalicShouldWidenPrintRangeWithSlant(bool isItalic, int expected)
    {
        // Arrange: F1 is exactly as wide as the letter, and its right edge is the edge of the first page
        using var stream = CreateTextWorkbook(
            cell =>
            {
                var target = cell.Worksheet.Cell("F1");
                target.Value = "あ";
                target.Style.Font.Italic = isItalic;
            },
            static document => SetColumns(document, 20d, 20d, 20d, 20d, 12d, 2.25d, 20d, 20d));

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextItalicShouldWidenPrintRangeWithSlant)}_{isItalic}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCount(pdfBytes));
    }
}
