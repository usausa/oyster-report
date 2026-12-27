namespace OysterReport.Tests;

using System.Buffers.Binary;

public sealed partial class FeatureTests
{
    [Fact]
    public void FontStyleShouldRenderBoldText()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = "BoldText";
            cell.Style.Font.Bold = true;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(FontStyleShouldRenderBoldText), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("BoldText", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void FontStyleShouldRenderItalicText()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = "ItalicText";
            cell.Style.Font.Italic = true;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(FontStyleShouldRenderItalicText), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("ItalicText", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void FontStyleShouldRenderBoldItalicText()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = "BoldItalic";
            cell.Style.Font.Bold = true;
            cell.Style.Font.Italic = true;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(FontStyleShouldRenderBoldItalicText), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("BoldItalic", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void FontStyleShouldRenderMixedStylesOnSamePage()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Normal";
            var boldCell = sheet.Cell("A2");
            boldCell.Value = "Bold";
            boldCell.Style.Font.Bold = true;
            var italicCell = sheet.Cell("A3");
            italicCell.Value = "Italic";
            italicCell.Style.Font.Italic = true;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(FontStyleShouldRenderMixedStylesOnSamePage),
            stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("Normal", text, StringComparison.Ordinal);
        Assert.Contains("Bold", text, StringComparison.Ordinal);
        Assert.Contains("Italic", text, StringComparison.Ordinal);
    }

    [Fact]
    public void FontStyleShouldRenderUnderlinedText()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = "UnderlinedText";
            cell.Style.Font.Underline = XLFontUnderlineValues.Single;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(FontStyleShouldRenderUnderlinedText), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("UnderlinedText", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void FontStyleShouldRenderStrikethroughText()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = "StrikethroughText";
            cell.Style.Font.Strikethrough = true;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(FontStyleShouldRenderStrikethroughText), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("StrikethroughText", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void FontStyleShouldRenderAllDecorationsOnSameCell()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = "AllDecorations";
            cell.Style.Font.Bold = true;
            cell.Style.Font.Italic = true;
            cell.Style.Font.Underline = XLFontUnderlineValues.Single;
            cell.Style.Font.Strikethrough = true;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(FontStyleShouldRenderAllDecorationsOnSameCell), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("AllDecorations", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("あい", "@", XLFontUnderlineValues.Single, 20d, "16,265,184,5")]
    [InlineData("あい", "@", XLFontUnderlineValues.Double, 20d, "16,256,184,5 16,267,184,5")]
    [InlineData("あい", "@", XLFontUnderlineValues.SingleAccounting, 20d, "16,251,896,5")]
    [InlineData("あい", "@", XLFontUnderlineValues.DoubleAccounting, 20d, "16,251,896,5 16,262,896,5")]
    [InlineData(12d, "0_)", XLFontUnderlineValues.Single, 20d, "757,265,116,5")]
    [InlineData(12d, "0_)", XLFontUnderlineValues.SingleAccounting, 20d, "757,251,116,5")]
    [InlineData(12d, "* 0", XLFontUnderlineValues.Single, 20d, "16,265,888,5")]
    [InlineData(12d, "0* ", XLFontUnderlineValues.Single, 20d, "16,265,888,5")]
    [InlineData(12d, "\" \"0\" \"", XLFontUnderlineValues.Single, 20d, "763,265,116,5")]
    [InlineData(1234567d, "0_)", XLFontUnderlineValues.Single, 3d, "44,265,58,5")]
    [InlineData(1234567d, "0_)", XLFontUnderlineValues.SingleAccounting, 3d, "")]
    public void FontStyleShouldPlaceUnderline(object value, string format, XLFontUnderlineValues underline, double columnWidth, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
                cell.Style.NumberFormat.Format = format;
                cell.Style.Font.Underline = underline;
            },
            columnWidth: columnWidth);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(FontStyleShouldPlaceUnderline)}_{value}_{format.Length}_{underline}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Fact]
    public void FontStyleShouldPlaceUnderlineOfEachCell()
    {
        // Arrange
        using var stream = CreateTextWorkbook(static cell =>
        {
            cell.Value = "あ";
            cell.CellRight().Value = "いう";
            cell.Worksheet.Range("A1:B1").Style.Font.Underline = XLFontUnderlineValues.Single;
        });

        // Act
        var pdfBytes = GenerateTextPdf(nameof(FontStyleShouldPlaceUnderlineOfEachCell), stream);

        // Assert
        Assert.Equal("16,265,92,5 936,265,184,5", TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Theory]
    [InlineData(0, "あ@16,254 い@108,254 あ@18.9,254 い@110.9,254")]
    [InlineData(90, "あ@885,263 い@885,170 あ@887.9,263 い@887.9,170")]
    public void FontStyleShouldDrawSimulatedBoldTwice(int rotation, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あい";
            cell.Style.Font.Bold = true;
            cell.Style.Alignment.TextRotation = rotation;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(FontStyleShouldDrawSimulatedBoldTwice)}_{rotation}", stream);

        // Assert: each letter is one dot wider, and 92 dots are shrunk by one dot unless the text is rotated
        Assert.Equal(expected, TestHelper.GetLetterPositions(pdfBytes));
    }

    [Theory]
    [InlineData("あ", XLFontUnderlineValues.Single, "29,528,200,10")]
    [InlineData("あ", XLFontUnderlineValues.SingleAccounting, "29,521,870,10")]
    [InlineData(1d, XLFontUnderlineValues.Single, "767,528,126,10")]
    [InlineData(1d, XLFontUnderlineValues.SingleAccounting, "767,521,126,10")]
    public void FontStyleShouldPlaceUnderlineInMergedCell(object value, XLFontUnderlineValues underline, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
            cell.Style.Font.FontSize = 24d;
            cell.Style.Font.Underline = underline;
            cell.Style.Alignment.WrapText = true;
            cell.Worksheet.Row(2).Height = 36d;
            cell.Worksheet.Range("A1:A2").Merge();
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(FontStyleShouldPlaceUnderlineInMergedCell)}_{value}_{underline}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Theory]
    [InlineData(XLFontUnderlineValues.Single, XLAlignmentVerticalValues.Center, "あ@16,170")]
    [InlineData(XLFontUnderlineValues.SingleAccounting, XLAlignmentVerticalValues.Top, "あ@16,85")]
    [InlineData(XLFontUnderlineValues.SingleAccounting, XLAlignmentVerticalValues.Center, "あ@16,162")]
    [InlineData(XLFontUnderlineValues.SingleAccounting, XLAlignmentVerticalValues.Bottom, "あ@16,233")]
    [InlineData(XLFontUnderlineValues.DoubleAccounting, XLAlignmentVerticalValues.Center, "あ@16,162")]
    public void FontStyleShouldReserveSpaceForAccountingUnderline(XLFontUnderlineValues underline, XLAlignmentVerticalValues vertical, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あ";
            cell.Style.Font.Underline = underline;
            cell.Style.Alignment.Vertical = vertical;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(FontStyleShouldReserveSpaceForAccountingUnderline)}_{underline}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(11d, XLFontUnderlineValues.Single, "あ@16,254")]
    [InlineData(11d, XLFontUnderlineValues.SingleAccounting, "あ@16,233")]
    [InlineData(11d, XLFontUnderlineValues.DoubleAccounting, "あ@16,233")]
    [InlineData(6d, XLFontUnderlineValues.Single, "あ@16,254")]
    [InlineData(6d, XLFontUnderlineValues.SingleAccounting, "あ@16,233")]
    [InlineData(36d, XLFontUnderlineValues.SingleAccounting, "あ@16,135")]
    [InlineData(36d, XLFontUnderlineValues.DoubleAccounting, "あ@16,198")]
    public void FontStyleShouldMoveBaselineOfRowForAccountingUnderline(double fontSize, XLFontUnderlineValues underline, string expected)
    {
        // Arrange: B1 is empty
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あ";
            cell.CellRight().Style.Font.FontSize = fontSize;
            cell.CellRight().Style.Font.Underline = underline;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(FontStyleShouldMoveBaselineOfRowForAccountingUnderline)}_{fontSize}_{underline}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(-100, 100, XLFontUnderlineValues.Single, "16,258,92,4.2")]
    [InlineData(-100, 100, XLFontUnderlineValues.Double, "16,258,92,4 16,266,92,4")]
    [InlineData(-300, 100, XLFontUnderlineValues.Single, "16,267,92,4.2")]
    [InlineData(-400, 200, XLFontUnderlineValues.Single, "16,267,92,4.2")]
    [InlineData(-300, 100, XLFontUnderlineValues.Double, "16,256,92,5 16,267,92,5")]
    [InlineData(-300, 100, XLFontUnderlineValues.SingleAccounting, "16,251,896,4.2")]
    public void FontStyleShouldKeepUnderlineInsideLine(int position, int thickness, XLFontUnderlineValues underline, string expected)
    {
        // Arrange: the font defines the position and the thickness of its underline
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あ";
            cell.Style.Font.Underline = underline;
        });
        var font = File.ReadAllBytes(TestHelper.IpaExGothicFontPath);
        BinaryPrimitives.WriteInt16BigEndian(TestHelper.FindFontTable(font, "post")[8..], (short)position);
        BinaryPrimitives.WriteInt16BigEndian(TestHelper.FindFontTable(font, "post")[10..], (short)thickness);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(FontStyleShouldKeepUnderlineInsideLine)}_{position}_{underline}", stream, new TestFontResolver(font));

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }
}
