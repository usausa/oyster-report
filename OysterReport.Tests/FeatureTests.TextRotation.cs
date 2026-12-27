namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Theory]
    [InlineData(90, XLAlignmentHorizontalValues.General, XLAlignmentVerticalValues.Bottom, "あい↑@885,263")]
    [InlineData(90, XLAlignmentHorizontalValues.Left, XLAlignmentVerticalValues.Top, "あい↑@97,200")]
    [InlineData(90, XLAlignmentHorizontalValues.Center, XLAlignmentVerticalValues.Center, "あい↑@491,231")]
    [InlineData(-90, XLAlignmentHorizontalValues.General, XLAlignmentVerticalValues.Bottom, "あい↓@27,79")]
    [InlineData(-90, XLAlignmentHorizontalValues.Right, XLAlignmentVerticalValues.Top, "あい↓@815,16")]
    [InlineData(-90, XLAlignmentHorizontalValues.Center, XLAlignmentVerticalValues.Center, "あい↓@421,47")]
    [InlineData(255, XLAlignmentHorizontalValues.General, XLAlignmentVerticalValues.Bottom, "あ@415,151 い@415,253")]
    [InlineData(255, XLAlignmentHorizontalValues.Left, XLAlignmentVerticalValues.Top, "あ@21,85 い@21,187")]
    [InlineData(255, XLAlignmentHorizontalValues.Right, XLAlignmentVerticalValues.Center, "あ@809,118 い@809,220")]
    [InlineData(-90, XLAlignmentHorizontalValues.Justify, XLAlignmentVerticalValues.Top, "あい↓@815,16")]
    [InlineData(255, XLAlignmentHorizontalValues.Justify, XLAlignmentVerticalValues.Top, "あ@809,85 い@809,187")]
    [InlineData(90, XLAlignmentHorizontalValues.CenterContinuous, XLAlignmentVerticalValues.Center, "あい↑@493,231")]
    [InlineData(-90, XLAlignmentHorizontalValues.CenterContinuous, XLAlignmentVerticalValues.Center, "あい↓@423,47")]
    [InlineData(255, XLAlignmentHorizontalValues.CenterContinuous, XLAlignmentVerticalValues.Top, "あ@417,85 い@417,187")]
    [InlineData(45, XLAlignmentHorizontalValues.General, XLAlignmentVerticalValues.Bottom, "あい@16,254")]
    public void TextRotationShouldPlaceText(int rotation, XLAlignmentHorizontalValues horizontal, XLAlignmentVerticalValues vertical, string expected)
    {
        // Arrange: angles other than 90 degrees are not supported
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あい";
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.Vertical = vertical;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldPlaceText)}_{rotation}_{horizontal}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, "あい↑@885,263 う↑@1805,263")]
    [InlineData(-90, "あい↓@27,79 う↓@947,171")]
    [InlineData(255, "あ@415,151 い@415,253 う@1335,253")]
    public void TextRotationShouldPlaceTextOfEachCell(int rotation, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あい";
            cell.CellRight().Value = "う";
            cell.Worksheet.Range("A1:B1").Style.Alignment.TextRotation = rotation;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldPlaceTextOfEachCell)}_{rotation}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, 6d, "あ", "あ↑@55,61")]
    [InlineData(90, 28d, "あ", "あ↑@238,267")]
    [InlineData(-90, 28d, "あ", "あ↓@63,34")]
    [InlineData(255, 28d, "(", "(↓@68,128")]
    [InlineData(255, 28d, "ー", "ー@35,173")]
    public void TextRotationShouldFollowFontSize(int rotation, double fontSize, string text, string expected)
    {
        // Arrange: the ascent of rotated letters is larger, and the difference depends on the size
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = text;
                cell.Style.Font.FontSize = fontSize;
                cell.Style.Alignment.TextRotation = rotation;
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            },
            rowHeight: 72d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldFollowFontSize)}_{rotation}_{fontSize}_{text}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, "あい", 37.5d, "あい↑@885,237")]
    [InlineData(-90, "あい", 37.5d, "あい↓@27,53")]
    [InlineData(255, "あい", 37.5d, "あ@415,124 い@415,226")]
    [InlineData(255, "あいう", 37.5d, "あ@415,73 い@415,175 う@415,277")]
    [InlineData(255, "あいう", 36d, "あ@415,68 い@415,170 う@415,272")]
    public void TextRotationShouldCenterText(int rotation, string text, double rowHeight, string expected)
    {
        // Arrange: three letters are higher than the cell
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = text;
                cell.Style.Alignment.TextRotation = rotation;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            },
            rowHeight: rowHeight);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldCenterText)}_{rotation}_{text.Length}_{rowHeight}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, 12d, "0\"円\"", "12↑@885,263 円↑@885,108")]
    [InlineData(-90, 12d, "0\"円\"", "12↓@27,16 円↓@27,171")]
    [InlineData(90, "あ", "@", "あ↑@885,185")]
    [InlineData(-90, "あ", "@", "あ↓@27,93")]
    public void TextRotationShouldDistributeText(int rotation, object value, string format, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
            cell.Style.NumberFormat.Format = format;
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Distributed;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldDistributeText)}_{rotation}_{value}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentVerticalValues.Bottom, "s@885,263 s@885,220.1  @885,177.1 s@885,151.9 s@885,108.9")]
    [InlineData(XLAlignmentVerticalValues.Distributed, "s@885,263 s@885,220 s@885,102 s@885,59")]
    public void TextRotationShouldPlaceLettersOfWords(XLAlignmentVerticalValues vertical, string expected)
    {
        // Arrange: the width of the letter is between 42 and 43 dots
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "ss ss";
            cell.Style.Alignment.TextRotation = 90;
            cell.Style.Alignment.Vertical = vertical;
            cell.Style.Alignment.WrapText = true;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldPlaceLettersOfWords)}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetLetterPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, XLAlignmentHorizontalValues.General, XLAlignmentVerticalValues.Bottom, "あい↑@783,263 うえ↑@885,263")]
    [InlineData(90, XLAlignmentHorizontalValues.Distributed, XLAlignmentVerticalValues.Distributed, "あ↑@97,263 い↑@97,108 う↑@885,263 え↑@885,108")]
    [InlineData(-90, XLAlignmentHorizontalValues.General, XLAlignmentVerticalValues.Center, "あい↓@129,47 うえ↓@27,47")]
    [InlineData(-90, XLAlignmentHorizontalValues.Justify, XLAlignmentVerticalValues.Justify, "あ↓@815,16 い↓@815,171 うえ↓@27,16")]
    [InlineData(255, XLAlignmentHorizontalValues.General, XLAlignmentVerticalValues.Bottom, "あ@466,151 い@466,253 う@364,151 え@364,253")]
    [InlineData(255, XLAlignmentHorizontalValues.Justify, XLAlignmentVerticalValues.Distributed, "あ@809,85 い@809,255 う@21,85 え@21,255")]
    [InlineData(255, XLAlignmentHorizontalValues.Right, XLAlignmentVerticalValues.Justify, "あ@809,85 い@809,255 う@707,85 え@707,187")]
    public void TextRotationShouldWrapText(int rotation, XLAlignmentHorizontalValues horizontal, XLAlignmentVerticalValues vertical, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいうえ";
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.Vertical = vertical;
            cell.Style.Alignment.WrapText = true;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldWrapText)}_{rotation}_{horizontal}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, XLAlignmentVerticalValues.Top, "あい　", "あい↑@885,200")]
    [InlineData(90, XLAlignmentVerticalValues.Bottom, "あい　", "あい↑@885,263")]
    [InlineData(90, XLAlignmentVerticalValues.Top, "あいうえ", "あいうえ↑@885,200")]
    [InlineData(90, XLAlignmentVerticalValues.Center, "あいうえ", "あいうえ↑@885,231")]
    [InlineData(-90, XLAlignmentVerticalValues.Center, "あいうえ", "あいうえ↓@27,47")]
    [InlineData(-90, XLAlignmentVerticalValues.Bottom, "あいうえ", "あいうえ↓@27,79")]
    [InlineData(255, XLAlignmentVerticalValues.Top, "あ\nい", "あ@415,85 い@415,289")]
    [InlineData(255, XLAlignmentVerticalValues.Bottom, "あいう", "あ@415,49 い@415,151 う@415,253")]
    public void TextRotationShouldPlaceVisibleLetters(int rotation, XLAlignmentVerticalValues vertical, string text, string expected)
    {
        // Arrange: two letters are visible in the cell
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = text;
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.Vertical = vertical;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldPlaceVisibleLetters)}_{rotation}_{vertical}_{text.Length}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, XLAlignmentHorizontalValues.Left, "あ↑@235,263")]
    [InlineData(90, XLAlignmentHorizontalValues.Right, "あ↑@747,263")]
    [InlineData(-90, XLAlignmentHorizontalValues.Left, "あ↓@165,171")]
    [InlineData(-90, XLAlignmentHorizontalValues.Right, "あ↓@677,171")]
    [InlineData(255, XLAlignmentHorizontalValues.Left, "あ@21,115")]
    [InlineData(255, XLAlignmentHorizontalValues.Right, "あ@809,115")]
    public void TextRotationShouldIndentText(int rotation, XLAlignmentHorizontalValues horizontal, string expected)
    {
        // Arrange: the indent moves letters in a column along the column
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あ";
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.Indent = 1;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldIndentText)}_{rotation}_{horizontal}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("あい", XLAlignmentVerticalValues.Top, "あ@21,223 い@21,325", "108,142,5,204")]
    [InlineData("あい", XLAlignmentVerticalValues.Center, "あ@21,254 い@21,356", "108,173,5,204")]
    [InlineData("あい", XLAlignmentVerticalValues.Bottom, "あ@21,285 い@21,387", "108,204,5,204")]
    [InlineData("あい", XLAlignmentVerticalValues.Distributed, "あ@21,223 い@21,389", "108,142,5,268")]
    [InlineData("あいうえ", XLAlignmentVerticalValues.Top, "あ@123,223 い@123,325 う@123,427 え@21,223", "210,142,5,306 108,142,5,102")]
    [InlineData("あいうえ", XLAlignmentVerticalValues.Center, "あ@123,254 い@123,356 う@21,254 え@21,356", "210,173,5,204 108,173,5,204")]
    [InlineData("あいうえ", XLAlignmentVerticalValues.Bottom, "あ@123,183 い@123,285 う@123,387 え@21,387", "210,102,5,306 108,306,5,102")]
    [InlineData("あいうえ", XLAlignmentVerticalValues.Justify, "あ@123,223 い@123,389 う@21,223 え@21,325", "210,142,5,268 108,142,5,204")]
    public void TextRotationShouldIndentLettersInColumn(string text, XLAlignmentVerticalValues vertical, string expected, string expectedUnderline)
    {
        // Arrange: five letters fit in the column without the indent
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = text;
                cell.Style.Alignment.TextRotation = 255;
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                cell.Style.Alignment.Vertical = vertical;
                cell.Style.Alignment.Indent = 1;
                cell.Style.Alignment.WrapText = true;
                cell.Style.Font.Underline = XLFontUnderlineValues.Single;
            },
            rowHeight: 72d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldIndentLettersInColumn)}_{text.Length}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
        Assert.Equal(expectedUnderline, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Theory]
    [InlineData(90, XLAlignmentVerticalValues.Top, "あい↑@1805,200")]
    [InlineData(90, XLAlignmentVerticalValues.Center, "あい↑@1805,227")]
    [InlineData(90, XLAlignmentVerticalValues.Bottom, "あい↑@1805,255")]
    [InlineData(-90, XLAlignmentVerticalValues.Center, "あい↓@27,43")]
    [InlineData(-90, XLAlignmentVerticalValues.Bottom, "あい↓@27,71")]
    [InlineData(255, XLAlignmentVerticalValues.Center, "あ@875,114 い@875,216")]
    [InlineData(255, XLAlignmentVerticalValues.Bottom, "あ@875,143 い@875,245")]
    public void TextRotationShouldPlaceTextInMergedCell(int rotation, XLAlignmentVerticalValues vertical, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あい";
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.Vertical = vertical;
            cell.Worksheet.Range("A1:B1").Merge();
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldPlaceTextInMergedCell)}_{rotation}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, 40.5d, false, "あいう↑@885,292")]
    [InlineData(90, 40.5d, true, "あい↑@1703,200 う↑@1805,108")]
    [InlineData(255, 27d, false, "あ@466,85 い@466,187 う@364,85")]
    [InlineData(255, 27d, true, "あ@977,85 い@875,85 う@773,85")]
    public void TextRotationShouldWrapTextInMergedCell(int rotation, double rowHeight, bool isMerged, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = "あいう";
                cell.Style.Alignment.TextRotation = rotation;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
                cell.Style.Alignment.WrapText = true;
                if (isMerged)
                {
                    cell.Worksheet.Range("A1:B1").Merge();
                }
            },
            rowHeight: rowHeight);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldWrapTextInMergedCell)}_{rotation}_{isMerged}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, 5d, "あ↑@93,263 い↑@195,263")]
    [InlineData(90, 5.125d, "あ↑@-3,263 い↑@99,263 う↑@201,263")]
    [InlineData(-90, 5d, "あ↓@129,171 い↓@27,171")]
    [InlineData(-90, 5.125d, "あ↓@231,171 い↓@129,171 う↓@27,171")]
    public void TextRotationShouldHideLinesOutsideCell(int rotation, double columnWidth, string expected)
    {
        // Arrange: the width without the padding is 200 or 206 dots, and the height of a line is 102 dots
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = "あ\nい\nう\nえ";
                cell.Style.Alignment.TextRotation = rotation;
                cell.Style.Alignment.WrapText = true;
            },
            columnWidth: columnWidth);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldHideLinesOutsideCell)}_{rotation}_{columnWidth}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, XLAlignmentHorizontalValues.Distributed, "あ↑@97,263 い↑@199,263 う↑@301,263")]
    [InlineData(-90, XLAlignmentHorizontalValues.Distributed, "あ↓@131,171 い↓@29,171 う↓@-73,171")]
    [InlineData(-90, XLAlignmentHorizontalValues.Justify, "あ↓@131,171 い↓@29,171 う↓@-73,171")]
    [InlineData(255, XLAlignmentHorizontalValues.Justify, "あ@125,253 い@23,253 う@-79,253")]
    public void TextRotationShouldStartFromFirstLineWhenLinesDoNotFit(int rotation, XLAlignmentHorizontalValues horizontal, string expected)
    {
        // Arrange: the three lines are wider than the cell
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = "あ\nい\nう";
                cell.Style.Alignment.TextRotation = rotation;
                cell.Style.Alignment.Horizontal = horizontal;
                cell.Style.Alignment.WrapText = true;
            },
            columnWidth: 5.125d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldStartFromFirstLineWhenLinesDoNotFit)}_{rotation}_{horizontal}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, XLAlignmentVerticalValues.Justify, "あ↑@93,263 い↑@93,108 うえ↑@195,263")]
    [InlineData(-90, XLAlignmentVerticalValues.Justify, "あ↓@129,16 い↓@129,171 うえ↓@27,16")]
    [InlineData(-90, XLAlignmentVerticalValues.Distributed, "あ↓@129,16 い↓@129,171 う↓@27,16 え↓@27,171")]
    public void TextRotationShouldNotJustifyLastVisibleLine(int rotation, XLAlignmentVerticalValues vertical, string expected)
    {
        // Arrange: two of the three lines are visible in the cell
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = "あいうえおか";
                cell.Style.Alignment.TextRotation = rotation;
                cell.Style.Alignment.Vertical = vertical;
                cell.Style.Alignment.WrapText = true;
            },
            columnWidth: 5d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldNotJustifyLastVisibleLine)}_{rotation}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentVerticalValues.Top, "あ@415,85 い@415,187")]
    [InlineData(XLAlignmentVerticalValues.Center, "あ@466,135 い@364,135")]
    [InlineData(XLAlignmentVerticalValues.Bottom, "あ@466,185 い@364,185")]
    public void TextRotationShouldReserveSpaceBelowColumn(XLAlignmentVerticalValues vertical, string expected)
    {
        // Arrange: two letters are as high as the cell
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = "あい";
                cell.Style.Alignment.TextRotation = 255;
                cell.Style.Alignment.Vertical = vertical;
                cell.Style.Alignment.WrapText = true;
            },
            rowHeight: 27d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldReserveSpaceBelowColumn)}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("あ", "@", false, "あ@415,306")]
    [InlineData("あい", "@", false, "あ@415,85 い@415,527")]
    [InlineData("あい", "@", true, "あ@415,198.3 い@415,413.7")]
    [InlineData("ABあ", "@", false, "A@431.5,85 B@430.5,187 あ@415,527")]
    [InlineData(12d, "0\"円\"", false, "1@432,85 2@432,187 円@415,527")]
    public void TextRotationShouldDistributeLettersInColumn(object value, string format, bool isLastLineJustified, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                cell.Style.NumberFormat.Format = format;
                cell.Style.Alignment.TextRotation = 255;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Distributed;
                cell.Style.Alignment.JustifyLastLine = isLastLineJustified;
            },
            rowHeight: 72d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldDistributeLettersInColumn)}_{value}_{isLastLineJustified}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("、", "、@413,72")]
    [InlineData("ー", "ー@413,72")]
    [InlineData("ッ", "ッ@413,72")]
    [InlineData("A", "A@431.5,85")]
    [InlineData("(", "(↓@426,54")]
    [InlineData("ｰ", "ｰ↓@426,39")]
    public void TextRotationShouldUseVerticalForms(string text, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = text;
            cell.Style.Alignment.TextRotation = 255;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldUseVerticalForms)}_{text}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(90, XLAlignmentVerticalValues.Top, XLFontUnderlineValues.Single, false, "894,16,5,184")]
    [InlineData(-90, XLAlignmentVerticalValues.Top, XLFontUnderlineValues.Double, false, "22,16,5,184 11,16,5,184")]
    [InlineData(90, XLAlignmentVerticalValues.Top, XLFontUnderlineValues.SingleAccounting, false, "886,16,5,184")]
    [InlineData(90, XLAlignmentVerticalValues.Top, XLFontUnderlineValues.None, true, "843,16,7,184")]
    [InlineData(-90, XLAlignmentVerticalValues.Top, XLFontUnderlineValues.None, true, "62,16,7,184")]
    [InlineData(255, XLAlignmentVerticalValues.Top, XLFontUnderlineValues.Single, false, "502,4,5,204")]
    [InlineData(255, XLAlignmentVerticalValues.Top, XLFontUnderlineValues.Double, false, "502,4,5,204 513,4,5,204")]
    [InlineData(255, XLAlignmentVerticalValues.Distributed, XLFontUnderlineValues.Single, false, "502,4,5,272")]
    [InlineData(255, XLAlignmentVerticalValues.Top, XLFontUnderlineValues.SingleAccounting, false, "")]
    [InlineData(255, XLAlignmentVerticalValues.Top, XLFontUnderlineValues.None, true, "415,43,92,7 415,145,92,7")]
    public void TextRotationShouldDecorateText(int rotation, XLAlignmentVerticalValues vertical, XLFontUnderlineValues underline, bool isStrikethrough, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あい";
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.Vertical = vertical;
            cell.Style.Font.Underline = underline;
            cell.Style.Font.Strikethrough = isStrikethrough;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldDecorateText)}_{rotation}_{vertical}_{underline}_{isStrikethrough}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Theory]
    [InlineData(XLFontUnderlineValues.Single, false, "896,25,4.2,240")]
    [InlineData(XLFontUnderlineValues.None, true, "853,28,6,237")]
    public void TextRotationShouldDecorateLettersOfMonospacedFont(XLFontUnderlineValues underline, bool isStrikethrough, string expected)
    {
        // Arrange: the text takes 240 dots, and the letters are drawn in 237 dots
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいう";
            cell.Style.Font.FontSize = 9.5d;
            cell.Style.Font.Underline = underline;
            cell.Style.Font.Strikethrough = isStrikethrough;
            cell.Style.Alignment.TextRotation = 90;
        });
        var font = File.ReadAllBytes(TestHelper.IpaExGothicFontPath);
        TestHelper.FindFontTable(font, "OS/2")[35] = 9;

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextRotationShouldDecorateLettersOfMonospacedFont)}_{underline}", stream, new TestFontResolver(font));

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Theory]
    [InlineData(28d, false, "562,4,13,486 589,4,13,486")]
    [InlineData(11d, true, "502,4,5,544 513,4,5,544")]
    public void TextRotationShouldPlaceUnderlineOfColumn(double fontSize, bool isLastLineJustified, string expected)
    {
        // Arrange: the underline is as long as the column when the letters are distributed
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = "あい";
                cell.Style.Font.FontSize = fontSize;
                cell.Style.Font.Underline = XLFontUnderlineValues.Double;
                cell.Style.Alignment.TextRotation = 255;
                cell.Style.Alignment.Vertical = isLastLineJustified ? XLAlignmentVerticalValues.Distributed : XLAlignmentVerticalValues.Top;
                cell.Style.Alignment.JustifyLastLine = isLastLineJustified;
            },
            rowHeight: 72d);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldPlaceUnderlineOfColumn)}_{fontSize}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Theory]
    [InlineData(90, false, 48, "あいうえお↑@890,269")]
    [InlineData(-90, false, 48, "あいうえお↓@22,29")]
    [InlineData(255, false, 43, "あ@439,48 い@439,101 う@439,154 え@439,207 お@439,260")]
    [InlineData(255, true, 43, "あ@899,40 い@899,93 う@899,146 え@899,199 お@899,252")]
    public void TextRotationShouldShrinkText(int rotation, bool isMerged, int size, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいうえお";
            cell.Style.Alignment.TextRotation = rotation;
            cell.Style.Alignment.ShrinkToFit = true;
            if (isMerged)
            {
                cell.Worksheet.Range("A1:B1").Merge();
            }
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldShrinkText)}_{rotation}_{isMerged}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
        Assert.Equal(size * 0.12d, TestHelper.GetLetters(pdfBytes, 1)[0].PointSize, 2);
    }

    [Theory]
    [InlineData("12345", 43)]
    [InlineData(12345d, 44)]
    [InlineData(true, 58)]
    public void TextRotationShouldSkipFirstStepOfNumbers(object value, int expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
            cell.Style.Alignment.TextRotation = 255;
            cell.Style.Alignment.ShrinkToFit = true;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldSkipFirstStepOfNumbers)}_{value.GetType().Name}", stream);

        // Assert
        Assert.Equal(expected * 0.12d, TestHelper.GetLetters(pdfBytes, 1)[0].PointSize, 2);
    }

    [Theory]
    [InlineData(90, 1234.5678d, "General", "1235↑@885,263")]
    [InlineData(-90, 1234.5678d, "General", "1235↓@27,31")]
    [InlineData(255, 1234.5678d, "General", "2@432,49 3@432,151 5@432,253")]
    [InlineData(90, 45672d, "yyyy/m/d", "####↑@491,255")]
    [InlineData(90, true, "General", "TRUE↑@491,263")]
    [InlineData(-90, XLError.DivisionByZero, "General", "####↓@421,23")]
    [InlineData(255, -12d, "yyyy/m/d", "-@444.5,49 1@432,151 2@432,253")]
    public void TextRotationShouldFitValues(int rotation, object value, string format, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
            cell.Style.NumberFormat.Format = format;
            cell.Style.Alignment.TextRotation = rotation;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextRotationShouldFitValues)}_{rotation}_{value}_{format}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }
}
