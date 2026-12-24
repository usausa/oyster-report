namespace OysterReport.Tests;

using DocumentFormat.OpenXml.Packaging;

public sealed partial class FeatureTests
{
    [Theory]
    [InlineData("<r><rPr><sz val=\"24\"/><color rgb=\"FF0000FF\"/><rFont val=\"ＭＳ ゴシック\"/></rPr><t>あい</t></r>", "あい@16,178", 200, "0,0,1")]
    [InlineData("<r><rPr><sz val=\"24\"/></rPr><t>あ</t></r><r><rPr><sz val=\"24\"/></rPr><t>い</t></r>", "あい@16,178", 200, "0,0,0")]
    [InlineData("<r><rPr><sz val=\"24\"/></rPr><t>あ</t></r><r><rPr><sz val=\"9\"/></rPr><t>い</t></r>", "あい@16,85", 92, "1,0,0")]
    [InlineData("<r><t>あい</t></r>", "あい@16,85", 92, "1,0,0")]
    [InlineData("<r><rPr/><t>あい</t></r>", "あい@16,85", 92, "1,0,0")]
    [InlineData("<t>あい</t>", "あい@16,85", 92, "1,0,0")]
    public void RichTextShouldFollowFontOfWholeText(string item, string expected, int expectedSize, string expectedColor)
    {
        // Arrange: the font of the cell is red
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "Text";
                cell.Style.Font.FontColor = XLColor.Red;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            },
            document => SetSharedString(document, item));

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(RichTextShouldFollowFontOfWholeText)}_{item.Length}", stream);

        // Assert
        var letter = TestHelper.GetLetters(pdfBytes, 1)[0];
        var (r, g, b) = letter.Color.ToRGBValues();
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
        Assert.Equal(expectedSize * 0.12d, letter.PointSize, 2);
        Assert.Equal(expectedColor, $"{r},{g},{b}");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RichTextShouldFollowFontOfCellAfterValueIsSet(bool isReplaced)
    {
        // Arrange: the format belongs to the text of the template, and the font of the cell is red
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "Text";
                cell.Style.Font.FontColor = XLColor.Red;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            },
            static document => SetSharedString(document, "<r><rPr><sz val=\"24\"/><color rgb=\"FF0000FF\"/></rPr><t>{{Text}}</t></r>"));
        using var workbook = new TemplateWorkbook(stream);
        if (isReplaced)
        {
            workbook.Sheets[0].ReplacePlaceholder("Text", "うえ");
        }
        else
        {
            workbook.Sheets[0].SetCellValue(1, 1, "うえ");
        }

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(RichTextShouldFollowFontOfCellAfterValueIsSet)}_{isReplaced}", workbook, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        var letter = TestHelper.GetLetters(pdfBytes, 1)[0];
        Assert.Equal("うえ@16,85", TestHelper.GetTextPositions(pdfBytes));
        Assert.Equal(92 * 0.12d, letter.PointSize, 2);
        Assert.Equal((1d, 0d, 0d), letter.Color.ToRGBValues());
    }

    [Theory]
    [InlineData("<r><rPr><sz val=\"24\"/></rPr><t>あい</t></r>", "あい@504,233", 200)]
    [InlineData("<r><rPr><sz val=\"11\"/></rPr><t xml:space=\"preserve\">あい　</t></r>", "あい@720,254", 92)]
    [InlineData("<r><t xml:space=\"preserve\">あい　</t></r>", "あい　@628,254", 92)]
    [InlineData("<t xml:space=\"preserve\">あい　</t>", "あい　@628,254", 92)]
    public void RichTextShouldBeReadFromCell(string content, string expected, int expectedSize)
    {
        // Arrange: the spaces at the end do not count only when the text has a run with a format
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "Text";
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
            },
            document => SetInlineString(document, content));

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(RichTextShouldBeReadFromCell)}_{content.Length}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
        Assert.Equal(expectedSize * 0.12d, TestHelper.GetLetters(pdfBytes, 1)[0].PointSize, 2);
    }

    [Theory]
    [InlineData("<r><rPr><sz val=\"11\"/></rPr><t xml:space=\"preserve\">あい　</t></r>", "あい@720,254")]
    [InlineData("<r><rPr><b val=\"0\"/></rPr><t>あ</t></r><r><t xml:space=\"preserve\">い　</t></r>", "あい@720,254")]
    [InlineData("<r><rPr/><t xml:space=\"preserve\">あい　</t></r>", "あい　@628,254")]
    [InlineData("<r><t xml:space=\"preserve\">あい　</t></r>", "あい　@628,254")]
    [InlineData("<t xml:space=\"preserve\">あい　</t>", "あい　@628,254")]
    public void RichTextShouldIgnoreSpaceAtEnd(string item, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "Text";
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
            },
            document => SetSharedString(document, item));

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(RichTextShouldIgnoreSpaceAtEnd)}_{item.Length}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("<r><rPr><sz val=\"24\"/></rPr><t>あ</t></r>", false, "あ@29,504")]
    [InlineData("<r><rPr><sz val=\"11\"/></rPr><t>あ</t></r>", false, "あ@29,512")]
    [InlineData("<r><rPr><sz val=\"11\"/></rPr><t>あ</t></r>", true, "あ@29,519")]
    [InlineData("<r><t>あ</t></r>", false, "あ@29,512")]
    [InlineData("<t>あ</t>", false, "あ@29,512")]
    public void RichTextShouldBePlacedAtBottomOfMergedCell(string item, bool isWrapped, string expected)
    {
        // Arrange: the font of the cell is larger than the font of the row
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = "Text";
                cell.Style.Font.FontSize = 24d;
                cell.Style.Alignment.WrapText = isWrapped;
                cell.Worksheet.Row(2).Height = 36d;
                cell.Worksheet.Range("A1:A2").Merge();
            },
            document => SetSharedString(document, item));

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(RichTextShouldBePlacedAtBottomOfMergedCell)}_{item.Length}_{item.Contains("24", StringComparison.Ordinal)}_{isWrapped}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("<r><rPr><sz val=\"11\"/></rPr><t>あいうえおかきくけこさ</t></r>", "あいうえおかきくけこさ@14,170")]
    [InlineData("<r><t>あいうえおかきくけこさ</t></r>", "あいうえおかきくけこさ@14,166")]
    [InlineData("<t>あいうえおかきくけこさ</t>", "あいうえおかきくけこさ@14,166")]
    public void RichTextShouldKeepBaselineWhenShrunk(string item, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "Text";
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                cell.Style.Alignment.ShrinkToFit = true;
            },
            document => SetSharedString(document, item));

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(RichTextShouldKeepBaselineWhenShrunk)}_{item.Length}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Fact]
    public void RichTextShouldUsePaddingOfCell()
    {
        // Arrange: the font of the cell needs a wider padding than the font of the text
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "Text";
                cell.Style.Font.FontName = "メイリオ";
            },
            static document => SetSharedString(document, "<r><rPr><sz val=\"11\"/><rFont val=\"ＭＳ ゴシック\"/></rPr><t>あ</t></r>"));

        // Act
        var pdfBytes = GenerateTextPdf(nameof(RichTextShouldUsePaddingOfCell), stream);

        // Assert
        Assert.Equal("あ@19,212", TestHelper.GetTextPositions(pdfBytes));
    }

    [Fact]
    public void RichTextShouldMoveBaselineOfRow()
    {
        // Arrange: B1 has a large text
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = 1d;
                cell.CellRight().Value = "Text";
            },
            static document => SetSharedString(document, "<r><rPr><sz val=\"48\"/></rPr><t>あ</t></r>"));

        // Act
        var pdfBytes = GenerateTextPdf(nameof(RichTextShouldMoveBaselineOfRow), stream);

        // Assert
        Assert.Equal("1@846,205 あ@936,205", TestHelper.GetTextPositions(pdfBytes));
    }

    [Fact]
    public void RichTextShouldKeepUnderlineOfWholeText()
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            static cell => cell.Value = "Text",
            static document => SetSharedString(document, "<r><rPr><u/><sz val=\"11\"/></rPr><t>あい</t></r>"));

        // Act
        var pdfBytes = GenerateTextPdf(nameof(RichTextShouldKeepUnderlineOfWholeText), stream);

        // Assert
        Assert.Equal("16,265,184,5", TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    private static void SetSharedString(SpreadsheetDocument document, string content)
    {
        var table = document.WorkbookPart!.SharedStringTablePart!.SharedStringTable!;
        table.ReplaceChild(new SharedStringItem($"<si xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">{content}</si>"), table.Elements<SharedStringItem>().Single());
    }

    private static void SetInlineString(SpreadsheetDocument document, string content)
    {
        var cell = TestWorkbookFactory.GetWorksheet(document).Descendants<Cell>().First();
        cell.RemoveAllChildren();
        cell.DataType = CellValues.InlineString;
        cell.InlineString = new InlineString($"<is xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">{content}</is>");
    }
}
