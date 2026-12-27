namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Theory]
    [InlineData("あいうえおかきくけ", XLAlignmentHorizontalValues.General, XLAlignmentVerticalValues.Bottom, 92, "あいうえおかきくけ@16,254")]
    [InlineData("あいうえおかきくけこさ", XLAlignmentHorizontalValues.General, XLAlignmentVerticalValues.Bottom, 80, "あいうえおかきくけこさ@14,254")]
    [InlineData("あいうえおかきくけこさ", XLAlignmentHorizontalValues.Center, XLAlignmentVerticalValues.Center, 80, "あいうえおかきくけこさ@24,166")]
    [InlineData("あいうえおかきくけこさ", XLAlignmentHorizontalValues.CenterContinuous, XLAlignmentVerticalValues.Bottom, 81, "あいうえおかきくけこさ@18,254")]
    [InlineData("あいうえおかきくけこさ", XLAlignmentHorizontalValues.Right, XLAlignmentVerticalValues.Top, 80, "あいうえおかきくけこさ@26,75")]
    [InlineData("あいうえおかきくけこさ", XLAlignmentHorizontalValues.Distributed, XLAlignmentVerticalValues.Top, 92, "あ@16,85 い@115.8,85 う@215.5,85 え@315.2,85 お@415,85 か@514.8,85 き@614.5,85 く@714.2,85 け@814,85 こ@16,187 さ@814,187")]
    public void TextShrinkShouldFitWidth(string text, XLAlignmentHorizontalValues horizontal, XLAlignmentVerticalValues vertical, int size, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = text;
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.Vertical = vertical;
            cell.Style.Alignment.ShrinkToFit = true;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextShrinkShouldFitWidth)}_{text}_{horizontal}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
        Assert.Equal(size * 0.12d, TestHelper.GetLetters(pdfBytes, 1)[0].PointSize, 2);
    }

    [Fact]
    public void TextShrinkShouldIgnoreTextWithoutWidth()
    {
        // Arrange: the column is narrower than the padding of the cell
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "\t";
                cell.Style.Alignment.ShrinkToFit = true;
            },
            columnWidth: 0.25d);

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextShrinkShouldIgnoreTextWithoutWidth), stream);

        // Assert
        Assert.Equal(string.Empty, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(false, 92)]
    [InlineData(true, 80)]
    public void TextShrinkShouldNotReadMarksInValue(bool isShrunk, int expected)
    {
        // Arrange: the last letter of the value is a mark of the layout
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = $"あいうえおかきくけこ{LayoutMarks.Blank}";
            cell.Style.Alignment.ShrinkToFit = isShrunk;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextShrinkShouldNotReadMarksInValue)}_{isShrunk}", stream);

        // Assert
        Assert.Equal(expected * 0.12d, TestHelper.GetLetters(pdfBytes, 1)[0].PointSize, 2);
    }

    [Fact]
    public void TextShrinkShouldLowerSizeInGrowingSteps()
    {
        // Arrange: the text fits at 96 % of its size, and the tried sizes are 98 %, 97 %, and 95 %
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = new string('あ', 19);
                cell.Style.Font.FontSize = 7d;
                cell.Style.Alignment.ShrinkToFit = true;
            },
            columnWidth: 24d);

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextShrinkShouldLowerSizeInGrowingSteps), stream);

        // Assert
        Assert.Equal(55 * 0.12d, TestHelper.GetLetters(pdfBytes, 1)[0].PointSize, 2);
    }

    [Theory]
    [InlineData("123456789012345", 89)]
    [InlineData(123456789012345d, 88)]
    public void TextShrinkShouldSkipFirstStepOfValues(object value, int expected)
    {
        // Arrange: 98 % does not fit, so text is tried at 97 %, and values are tried at 96 %
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                cell.Style.NumberFormat.Format = "0";
                cell.Style.Alignment.ShrinkToFit = true;
            },
            columnWidth: 19.25d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextShrinkShouldSkipFirstStepOfValues)}_{expected}", stream);

        // Assert
        Assert.Equal(expected * 0.12d, TestHelper.GetLetters(pdfBytes, 1)[0].PointSize, 2);
    }

    [Fact]
    public void TextShrinkShouldBeIgnoredWhenWrapped()
    {
        // Arrange
        using var stream = CreateTextWorkbook(static cell =>
        {
            cell.Value = "あいうえおかきくけこさ";
            cell.Style.Alignment.WrapText = true;
            cell.Style.Alignment.ShrinkToFit = true;
        });

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextShrinkShouldBeIgnoredWhenWrapped), stream);

        // Assert
        Assert.Equal("あいうえおかきくけ@16,152 こさ@16,254", TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentHorizontalValues.Left, 0, 0, "あいうえおかきくけこさ@14,254 80")]
    [InlineData(XLAlignmentHorizontalValues.Left, 0, 1, "あいうえおかきくけこさ@151,254 68")]
    [InlineData(XLAlignmentHorizontalValues.Right, 0, 1, "あいうえおかきくけこさ@21,254 68")]
    [InlineData(XLAlignmentHorizontalValues.Left, 90, 0, "あいうえおかきくけこさ↑@87,272 21")]
    [InlineData(XLAlignmentHorizontalValues.Left, 90, 1, "あいうえおかきくけこさ↑@223,273 9")]
    [InlineData(XLAlignmentHorizontalValues.Right, -90, 1, "あいうえおかきくけこさ↓@689,174 9")]
    public void TextShrinkShouldReserveIndent(XLAlignmentHorizontalValues horizontal, int rotation, int indent, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいうえおかきくけこさ";
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.Indent = indent;
            cell.Style.Alignment.ShrinkToFit = true;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextShrinkShouldReserveIndent)}_{horizontal}_{rotation}_{indent}", stream);

        // Assert
        Assert.Equal(expected, $"{TestHelper.GetTextPositions(pdfBytes)} {TestHelper.GetLetters(pdfBytes, 1)[0].PointSize / 0.12d:0}");
    }

    [Theory]
    [InlineData(1234567.125d, "General", false, "1234567.125@27,254")]
    [InlineData(1234567.125d, "#,##0.00", false, "1,234,567.13@21,254")]
    [InlineData(1234567.125d, "#,##0.00", true, "1,23@64,50 4,56@64,152 7.13@64,254")]
    [InlineData(1234567.125d, "#,##0.00_)", false, "1,234,567.13@18,254")]
    [InlineData(45672d, "yyyy/m/d", false, "2025/1/15@26,254")]
    public void TextShrinkShouldFitValues(double value, string format, bool isWrapped, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = value;
                cell.Style.NumberFormat.Format = format;
                cell.Style.Alignment.ShrinkToFit = true;
                cell.Style.Alignment.WrapText = isWrapped;
            },
            columnWidth: 6d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextShrinkShouldFitValues)}_{format.Length}_{isWrapped}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(1234567.125d, "General", XLAlignmentHorizontalValues.General, 0, "123@42,50 456@42,152 7.12@18,254")]
    [InlineData(1234567.125d, "General", XLAlignmentHorizontalValues.Center, 0, "123@29,50 456@29,152 7.12@17,254")]
    [InlineData(1234567.125d, "General", XLAlignmentHorizontalValues.Fill, 0, "1234567.125@16,254")]
    [InlineData(1234567.125d, "General", XLAlignmentHorizontalValues.General, 90, "1234↑@93,263 567.↑@195,263")]
    [InlineData(1234567.125d, "General", XLAlignmentHorizontalValues.General, 255, "5@138,151 6@138,253 7@36,151 .@53,253")]
    [InlineData(1234d, "_ * #,##0_ ", XLAlignmentHorizontalValues.General, 0, "1,23@16,152 4@16,254")]
    [InlineData(1234d, "_ * #,##0_ ", XLAlignmentHorizontalValues.Right, 0, "1,23@18,152 4@158,254")]
    [InlineData(1234d, "*-General", XLAlignmentHorizontalValues.General, 0, "123@16,152 4@16,254")]
    [InlineData(-12d, "yyyy/m/d", XLAlignmentHorizontalValues.General, 255, "-@150.5,253 1@36,151 2@36,253")]
    [InlineData(true, "General", XLAlignmentHorizontalValues.General, 0, "TRU@24,152 E@88,254")]
    public void TextShrinkShouldWrapValues(object value, string format, XLAlignmentHorizontalValues horizontal, int rotation, string expected)
    {
        // Arrange: three digits fit in a line, and values are wrapped as text when the cell has both settings
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                cell.Style.NumberFormat.Format = format;
                cell.Style.Alignment.Horizontal = horizontal;
                cell.Style.Alignment.TextRotation = rotation;
                cell.Style.Alignment.ShrinkToFit = true;
                cell.Style.Alignment.WrapText = true;
            },
            columnWidth: 5d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextShrinkShouldWrapValues)}_{value}_{format.Length}_{horizontal}_{rotation}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Fact]
    public void TextShrinkShouldUnderlineEachLineOfWrappedValue()
    {
        // Arrange: three digits fit in a line
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = 12345d;
                cell.Style.Font.Underline = XLFontUnderlineValues.Single;
                cell.Style.Alignment.ShrinkToFit = true;
                cell.Style.Alignment.WrapText = true;
            },
            columnWidth: 5d);

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextShrinkShouldUnderlineEachLineOfWrappedValue), stream);

        // Assert
        Assert.Equal("42,163,174,5 100,265,116,5", TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Fact]
    public void TextShrinkShouldFillWrappedCellWithHashes()
    {
        // Arrange: a negative date has no text
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = -1d;
                cell.Style.NumberFormat.Format = "yyyy/m/d";
                cell.Style.Alignment.ShrinkToFit = true;
                cell.Style.Alignment.WrapText = true;
            },
            columnWidth: 5d,
            rowHeight: 13.5d);

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextShrinkShouldFillWrappedCellWithHashes), stream);

        // Assert
        Assert.Equal("###@29,84", TestHelper.GetTextPositions(pdfBytes));
    }
}
