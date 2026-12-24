namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Theory]
    [InlineData(XLAlignmentHorizontalValues.General, "　あいうえおか　き@16,152 くけこ@16,254")]
    [InlineData(XLAlignmentHorizontalValues.Center, "　あいうえおか　き@47,152 くけこ@323,254")]
    [InlineData(XLAlignmentHorizontalValues.Right, "　あいうえおか　き@78,152 くけこ@630,254")]
    [InlineData(XLAlignmentHorizontalValues.Fill, "　あいうえおか　きくけこ　@16,254")]
    public void TextWrapShouldAlignLines(XLAlignmentHorizontalValues horizontal, string expected)
    {
        // Arrange: the space at the end of a line does not count, and the one at its start does
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "　あいうえおか　きくけこ　";
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.WrapText = true;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextWrapShouldAlignLines)}_{horizontal}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(0, XLAlignmentVerticalValues.Top, "あ@88,691 い@88,1654")]
    [InlineData(0, XLAlignmentVerticalValues.Center, "あ@88,861 い@88,1824")]
    [InlineData(0, XLAlignmentVerticalValues.Bottom, "あ@88,998 い@88,1961")]
    [InlineData(255, XLAlignmentVerticalValues.Top, "あ@161.5,691 い@161.5,1654")]
    public void TextWrapShouldWidenSpaceBelowLinesOfLargeText(int rotation, XLAlignmentVerticalValues vertical, string expected)
    {
        // Arrange: a line is 963 dots high, and its baseline is 687 dots from the top
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = rotation == 0 ? "あ\nい" : "あい";
                cell.Style.Font.FontName = "游ゴシック";
                cell.Style.Font.FontSize = 72d;
                cell.Style.Alignment.TextRotation = rotation;
                cell.Style.Alignment.Vertical = vertical;
                cell.Style.Alignment.WrapText = true;
            },
            rowHeight: 300d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextWrapShouldWidenSpaceBelowLinesOfLargeText)}_{rotation}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(36d, "あ@16,119 い@16,221")]
    [InlineData(37.5d, "あ@16,124 い@16,226")]
    public void TextWrapShouldCenterLines(double rowHeight, string expected)
    {
        // Arrange: the lower half has the odd dot
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "あ\nい";
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                cell.Style.Alignment.WrapText = true;
            },
            rowHeight: rowHeight);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextWrapShouldCenterLines)}_{rowHeight}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(0.5d, "あ@16,281 い@16,383 う@16,485 え@16,587")]
    [InlineData(5d, "あい@16,485 うえ@16,587")]
    public void TextWrapShouldBreakTextInNarrowCell(double columnWidth, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "あい　うえ";
                cell.Style.Alignment.WrapText = true;
            },
            columnWidth: columnWidth,
            rowHeight: 80d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextWrapShouldBreakTextInNarrowCell)}_{columnWidth}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentHorizontalValues.Center, "あいう@61,152 えお@107,254")]
    [InlineData(XLAlignmentHorizontalValues.CenterContinuous, "あいうえ@18,152 お@156,254")]
    public void TextWrapShouldUseWiderLineWhenCenteredAcrossCells(XLAlignmentHorizontalValues horizontal, string expected)
    {
        // Arrange: a line is 366 dots wide, and text centered across cells has five more dots
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = "あいうえお";
                cell.Style.Alignment.Horizontal = horizontal;
                cell.Style.Alignment.WrapText = true;
            },
            columnWidth: 8.625d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextWrapShouldUseWiderLineWhenCenteredAcrossCells)}_{horizontal}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(false, false, "あい@16,254")]
    [InlineData(true, false, "あ@16,152 い@16,254")]
    [InlineData(false, true, "う@16,152 え@16,254")]
    public void TextWrapShouldFollowLineFeed(bool isWrapped, bool isAssigned, string expected)
    {
        // Arrange: a line feed in the template needs the wrap setting as in Excel, and assigned one does not
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あ\nい";
            cell.Style.Alignment.WrapText = isWrapped;
        });
        using var workbook = new TemplateWorkbook(stream);
        if (isAssigned)
        {
            workbook.Sheets[0].SetCellValue(1, 1, "う\nえ");
        }

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextWrapShouldFollowLineFeed)}_{isWrapped}_{isAssigned}", workbook, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLFontUnderlineValues.Single, false, "16,163,276,5 16,265,92,5")]
    [InlineData(XLFontUnderlineValues.Double, false, "16,154,276,5 16,256,92,5 16,165,276,5 16,267,92,5")]
    [InlineData(XLFontUnderlineValues.SingleAccounting, false, "16,251,896,5")]
    [InlineData(XLFontUnderlineValues.None, true, "16,110,276,7 16,212,92,7")]
    public void TextWrapShouldDecorateEachLine(XLFontUnderlineValues underline, bool isStrikethrough, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいう\nえ";
            cell.Style.Alignment.WrapText = true;
            cell.Style.Font.Underline = underline;
            cell.Style.Font.Strikethrough = isStrikethrough;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextWrapShouldDecorateEachLine)}_{underline}_{isStrikethrough}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Fact]
    public void TextWrapShouldIgnoreTab()
    {
        // Arrange
        using var stream = CreateTextWorkbook(static cell => cell.Value = "あ\tい");

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextWrapShouldIgnoreTab), stream);

        // Assert
        Assert.Equal("あい@16,254", TestHelper.GetTextPositions(pdfBytes));
    }
}
