namespace OysterReport.Tests;

using DocumentFormat.OpenXml.Packaging;

public sealed partial class FeatureTests
{
    [Theory]
    [InlineData(XLAlignmentHorizontalValues.Left, "LeftAligned")]
    [InlineData(XLAlignmentHorizontalValues.Center, "CenterAligned")]
    [InlineData(XLAlignmentHorizontalValues.Right, "RightAligned")]
    public void TextAlignmentShouldRenderHorizontalAlignment(XLAlignmentHorizontalValues alignment, string cellValue)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = cellValue;
            cell.Style.Alignment.Horizontal = alignment;
            sheet.Column(1).Width = 30d;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            $"{nameof(TextAlignmentShouldRenderHorizontalAlignment)}_{alignment}",
            stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains(cellValue, TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(XLAlignmentVerticalValues.Top, "TopAligned")]
    [InlineData(XLAlignmentVerticalValues.Center, "MiddleAligned")]
    [InlineData(XLAlignmentVerticalValues.Bottom, "BottomAligned")]
    public void TextAlignmentShouldRenderVerticalAlignment(XLAlignmentVerticalValues alignment, string cellValue)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = cellValue;
            cell.Style.Alignment.Vertical = alignment;
            sheet.Row(1).Height = 40d;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            $"{nameof(TextAlignmentShouldRenderVerticalAlignment)}_{alignment}",
            stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains(cellValue, TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void TextAlignmentShouldRenderWrappedText()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = "This is a long text that should wrap inside the cell boundaries";
            cell.Style.Alignment.WrapText = true;
            sheet.Column(1).Width = 20d;
            sheet.Row(1).Height = 50d;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(TextAlignmentShouldRenderWrappedText), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentHorizontalValues.General, XLAlignmentVerticalValues.Bottom, "あいう@16,254")]
    [InlineData(XLAlignmentHorizontalValues.Left, XLAlignmentVerticalValues.Top, "あいう@16,85")]
    [InlineData(XLAlignmentHorizontalValues.Center, XLAlignmentVerticalValues.Center, "あいう@326,170")]
    [InlineData(XLAlignmentHorizontalValues.Right, XLAlignmentVerticalValues.Bottom, "あいう@628,254")]
    [InlineData(XLAlignmentHorizontalValues.CenterContinuous, XLAlignmentVerticalValues.Top, "あいう@326,85")]
    [InlineData(XLAlignmentHorizontalValues.Fill, XLAlignmentVerticalValues.Center, "あいうあいうあいう@16,170")]
    [InlineData(XLAlignmentHorizontalValues.Justify, XLAlignmentVerticalValues.Bottom, "あいう@16,254")]
    [InlineData(XLAlignmentHorizontalValues.Distributed, XLAlignmentVerticalValues.Center, "あ@16,170 い@415,170 う@814,170")]
    [InlineData(XLAlignmentHorizontalValues.Center, XLAlignmentVerticalValues.Justify, "あいう@323,85")]
    [InlineData(XLAlignmentHorizontalValues.Right, XLAlignmentVerticalValues.Distributed, "あいう@630,170")]
    public void TextAlignmentShouldPlaceText(XLAlignmentHorizontalValues horizontal, XLAlignmentVerticalValues vertical, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいう";
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.Vertical = vertical;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldPlaceText)}_{horizontal}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("1", "General", "1@16,254")]
    [InlineData(1d, "General", "1@846,254")]
    [InlineData(1d, "@", "1@16,254")]
    [InlineData(1d, "yyyy/m/d", "1900/1/1@464,254")]
    [InlineData(true, "General", "TRUE@344,254")]
    [InlineData(true, "@", "TRUE@344,254")]
    [InlineData(XLError.NoValueAvailable, "General", "#N/A@347,254")]
    public void TextAlignmentShouldFollowValueKind(object value, string format, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
            cell.Style.NumberFormat.Format = format;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldFollowValueKind)}_{value}_{format}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("あ", 8.375d, false, "あああ@16,254")]
    [InlineData("あ", 8.5d, false, "ああああ@16,254")]
    [InlineData("あ", 8.625d, true, "あああ@16,254")]
    [InlineData("あ", 8.75d, true, "ああああ@16,254")]
    [InlineData("1", 14.25d, false, "1111111111@16,254")]
    public void TextAlignmentShouldRepeatTextUntilEndOfCell(string text, double columnWidth, bool isItalic, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = text;
                cell.Style.Font.Italic = isItalic;
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Fill;
            },
            columnWidth: columnWidth);

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldRepeatTextUntilEndOfCell)}_{columnWidth}", stream);

        // Assert: the text is written at once
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
        Assert.Single(TestHelper.GetOperators(pdfBytes, 1), "Tj");
    }

    [Theory]
    [InlineData(XLAlignmentHorizontalValues.General, 1, false, "あいう@154,85")]
    [InlineData(XLAlignmentHorizontalValues.Left, 2, false, "あいう@292,85")]
    [InlineData(XLAlignmentHorizontalValues.Right, 1, false, "あいう@490,85")]
    [InlineData(XLAlignmentHorizontalValues.Center, 1, false, "あいう@188,85")]
    [InlineData(XLAlignmentHorizontalValues.Left, 1, true, "あいうえおかきく@154,85 け@154,187")]
    [InlineData(XLAlignmentHorizontalValues.Center, 1, true, "あいうえおか@185,85 きくけ@323,187")]
    [InlineData(XLAlignmentHorizontalValues.Right, 1, true, "あいうえおかきく@32,85 け@676,187")]
    [InlineData(XLAlignmentHorizontalValues.Justify, 1, true, "あ@154,85 い@258.4,85 う@362.8,85 え@467.2,85 お@571.6,85 か@676,85 きくけ@154,187")]
    [InlineData(XLAlignmentHorizontalValues.Distributed, 1, false, "あ@154,85 い@415,85 う@676,85")]
    public void TextAlignmentShouldIndentText(XLAlignmentHorizontalValues horizontal, int indent, bool isWrapped, string expected)
    {
        // Arrange: nine letters fit in the cell without an indent
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = isWrapped ? "あいうえおかきくけ" : "あいう";
                cell.Style.Alignment.Horizontal = horizontal;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
                cell.Style.Alignment.WrapText = isWrapped;
            },
            document =>
            {
                foreach (var alignment in document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Descendants<Alignment>())
                {
                    alignment.Indent = (uint)indent;
                }
            });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldIndentText)}_{horizontal}_{indent}_{isWrapped}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(0, "あああああああああ@16,254")]
    [InlineData(1, "あああ@154,254")]
    [InlineData(2, "あ@292,254")]
    [InlineData(6, "あ@844,254")]
    public void TextAlignmentShouldRepeatTextAfterIndent(int indent, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "あ";
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Fill;
            },
            document =>
            {
                foreach (var alignment in document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Descendants<Alignment>())
                {
                    alignment.Indent = (uint)indent;
                }
            });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldRepeatTextAfterIndent)}_{indent}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("あい", XLAlignmentHorizontalValues.Fill, false, "あいあいあいあい@16,85")]
    [InlineData("あ", XLAlignmentHorizontalValues.Distributed, false, "あ@415,85")]
    [InlineData("あいう", XLAlignmentHorizontalValues.Distributed, true, "あ@169.5,85 い@415,85 う@660.5,85")]
    [InlineData("ABC", XLAlignmentHorizontalValues.Distributed, false, "ABC@367,85")]
    [InlineData("ABC ", XLAlignmentHorizontalValues.Distributed, false, "ABC@367,85")]
    [InlineData("AB CD", XLAlignmentHorizontalValues.Distributed, false, "AB@16,85 CD@769,85")]
    [InlineData("AあB", XLAlignmentHorizontalValues.Distributed, false, "A@16,85 あ@414,85 B@845,85")]
    [InlineData("あいうえおかきく、けこ", XLAlignmentHorizontalValues.Distributed, false, "あ@16,85 い@115.8,85 う@215.5,85 え@315.2,85 お@415,85 か@514.8,85 き@614.5,85 く@714.2,85 、@814,85 け@16,187 こ@814,187")]
    [InlineData("あいうえおかきく、けこ", XLAlignmentHorizontalValues.Justify, false, "あ@16,85 い@115.8,85 う@215.5,85 え@315.2,85 お@415,85 か@514.8,85 き@614.5,85 く@714.2,85 、@814,85 けこ@16,187")]
    [InlineData("あい\nうえ", XLAlignmentHorizontalValues.Justify, false, "あい@16,85 うえ@16,187")]
    public void TextAlignmentShouldStretchLines(string text, XLAlignmentHorizontalValues horizontal, bool isLastLineJustified, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = text;
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            cell.Style.Alignment.JustifyLastLine = isLastLineJustified;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldStretchLines)}_{text}_{horizontal}_{isLastLineJustified}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("あいうえ", XLAlignmentHorizontalValues.Distributed, 0, false, false, false, "あ@16,170 い@282,170 う@548,170 え@814,170", "q rg BT Tf Tc Tm Tj ET Q")]
    [InlineData("あいうえ", XLAlignmentHorizontalValues.Distributed, 0, false, true, false, "あ@16,170 い@282,170 う@548,170 え@814,170", "q rg BT Tf Tm Tj Td Tj Td Tj Td Tj ET re f re f re f re f Q")]
    [InlineData("あいうえ", XLAlignmentHorizontalValues.Distributed, 0, false, false, true, "あ@16,170 い@282,170 う@548,170 え@814,170", "q rg BT Tf Tm Tj Td Tj Td Tj Td Tj ET re f re f re f re f Q")]
    [InlineData("あいうえ", XLAlignmentHorizontalValues.Distributed, 0, true, false, false, "あ@16,170 い@281.7,170 う@547.3,170 え@813,170 あ@18.9,170 い@284.6,170 う@550.2,170 え@815.9,170", "q rg BT Tf Tc Tm Tj Tm Tj ET Q")]
    [InlineData("あいAうえ", XLAlignmentHorizontalValues.Distributed, 0, false, false, false, "あ@16,170 い@223.8,170 A@431.5,170 う@606.2,170 え@814,170", "q rg BT Tf Tc Tm Tj Td Tj Td Tj ET Q")]
    [InlineData("あ　い、う", XLAlignmentHorizontalValues.Distributed, 0, false, false, false, "あ@16,170 い@343.3,170 、@578.7,170 う@814,170", "q rg BT Tf Tm Tj Tc Td Tj ET Q")]
    [InlineData("AB CD", XLAlignmentHorizontalValues.Distributed, 0, false, false, false, "A@16,170 B@74.6,170 C@769,170 D@835.7,170", "q rg BT Tf Tm Tj Td Tj ET Q")]
    [InlineData("あいうえAかきくけこさし", XLAlignmentHorizontalValues.Justify, 0, false, false, false, "あ@16,85 い@108.3,85 う@200.7,85 え@293,85 A@385.3,85 か@444.7,85 き@537,85 く@629.3,85 け@721.7,85 こ@814,85 さ@16,255 し@108,255", "q rg BT Tf Tc Tm Tj Td Tj Td Tj Tc Tm Tj ET Q")]
    [InlineData("あいう", XLAlignmentHorizontalValues.Distributed, 90, false, false, false, "あ@97,263 い@97,108 う@885,185", "q rg BT Tf Tm Tj Tm Tj Tm Tj ET Q")]
    [InlineData("あい", XLAlignmentHorizontalValues.General, 255, false, false, false, "あ@415,85 い@415,255", "q rg Tf q re W n BT Tm Tj Td Tj ET Q Q")]
    [InlineData("あｰ", XLAlignmentHorizontalValues.General, 255, false, false, false, "あ@415,85 ｰ@426,209", "q rg BT Tf Tm Tj Tm Tj ET Q")]
    public void TextAlignmentShouldWriteStretchedLettersTogether(string text, XLAlignmentHorizontalValues horizontal, int rotation, bool isBold, bool isUnderlined, bool isStrikethrough, string expected, string expectedOperators)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = text;
            cell.Style.Font.Bold = isBold;
            cell.Style.Font.Underline = isUnderlined ? XLFontUnderlineValues.Single : XLFontUnderlineValues.None;
            cell.Style.Font.Strikethrough = isStrikethrough;
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Distributed;
            cell.Style.Alignment.TextRotation = rotation;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldWriteStretchedLettersTogether)}_{text}_{horizontal}_{rotation}_{isBold}_{isUnderlined}_{isStrikethrough}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetLetterPositions(pdfBytes));
        Assert.Equal(expectedOperators, GetContentOperators(pdfBytes));
    }

    [Theory]
    [InlineData(" ", "@", false, "")]
    [InlineData("　", "@", true, "q rg q re W n re f Q Q")]
    [InlineData("あ\n \nい", "@", false, "q rg Tf q re W n BT Tm Tj Tm Tj ET Q Q")]
    [InlineData(1d, "_(_)", false, "")]
    [InlineData(1d, "_(\"$\"* #,##0_)", false, "q rg BT Tf Tm Tj Tm Tj ET Q")]
    [InlineData(1d, "\"$\"* #,##0", true, "q rg Tf q re W n BT Tm Tj Tm Tj ET re f Q Q")]
    [InlineData(1d, "\"あ\"*-0", false, "q rg BT Tf Tm Tj Tc Tm Tj Tm Tj ET Q")]
    public void TextAlignmentShouldWriteOnlyVisibleLetters(object value, string format, bool isUnderlined, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
            cell.Style.NumberFormat.Format = format;
            cell.Style.Font.Underline = isUnderlined ? XLFontUnderlineValues.Single : XLFontUnderlineValues.None;
            cell.Style.Alignment.WrapText = value is string { Length: > 1 };
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldWriteOnlyVisibleLetters)}_{format.Length}_{isUnderlined}", stream);

        // Assert
        Assert.Equal(expected, GetContentOperators(pdfBytes));
    }

    // The first five operators fill the page
    private static string GetContentOperators(byte[] pdfBytes) =>
        String.Join(' ', TestHelper.GetOperators(pdfBytes, 1).Skip(5));

    [Theory]
    [InlineData(false, false, false, "あいう@326,254")]
    [InlineData(true, false, false, "あいう@786,254")]
    [InlineData(true, true, false, "あいう@326,254 え@1338,254")]
    [InlineData(true, false, true, "あいう@326,254")]
    public void TextAlignmentShouldCenterAcrossCells(bool isContinued, bool hasValue, bool isMerged, string expected)
    {
        // Arrange: the text is centered in A1:B1 when B1 is empty and has the same alignment
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいう";
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
            var next = cell.CellRight();
            next.Style.Alignment.Horizontal = isContinued ? XLAlignmentHorizontalValues.CenterContinuous : XLAlignmentHorizontalValues.Center;
            if (hasValue)
            {
                next.Value = "え";
            }

            if (isMerged)
            {
                cell.Worksheet.Range("B1:C1").Merge();
            }
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldCenterAcrossCells)}_{isContinued}_{hasValue}_{isMerged}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Fact]
    public void TextAlignmentShouldNotCenterAcrossCellsFromMergedCell()
    {
        // Arrange
        using var stream = CreateTextWorkbook(static cell =>
        {
            cell.Value = "あいう";
            cell.Worksheet.Range("A1:B1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            cell.Worksheet.Range("A1:A2").Merge();
        });

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextAlignmentShouldNotCenterAcrossCellsFromMergedCell), stream);

        // Assert
        Assert.Equal("あいう@326,85", TestHelper.GetTextPositions(pdfBytes));
    }

    [Fact]
    public void TextAlignmentShouldNotCenterAcrossUndefinedCell()
    {
        // Arrange: B1 is not in the sheet
        using var stream = CreateTextWorkbook(static cell =>
        {
            cell.Value = "あいう";
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
            cell.CellRight(2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
        });

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextAlignmentShouldNotCenterAcrossUndefinedCell), stream);

        // Assert
        Assert.Equal("あいう@326,254", TestHelper.GetTextPositions(pdfBytes));
    }

    [Fact]
    public void TextAlignmentShouldNotCenterAcrossEmptyText()
    {
        // Arrange: the text of B1 is empty
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "あいう";
                cell.Worksheet.Range("A1:B1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.CenterContinuous;
            },
            static document =>
            {
                var cell = TestWorkbookFactory.GetWorksheet(document).Descendants<Cell>().Single(static x => x.CellReference == "B1");
                cell.DataType = CellValues.String;
                cell.CellValue = new CellValue(string.Empty);
            });

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextAlignmentShouldNotCenterAcrossEmptyText), stream);

        // Assert
        Assert.Equal("あいう@326,254", TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentVerticalValues.Top, "1@846,85")]
    [InlineData(XLAlignmentVerticalValues.Center, "1@846,170")]
    [InlineData(XLAlignmentVerticalValues.Justify, "1@848,85")]
    [InlineData(XLAlignmentVerticalValues.Distributed, "1@848,170")]
    public void TextAlignmentShouldPlaceValue(XLAlignmentVerticalValues vertical, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = 1d;
            cell.Style.Alignment.Vertical = vertical;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldPlaceValue)}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentHorizontalValues.Left, XLAlignmentVerticalValues.Top, "あいう@16,85")]
    [InlineData(XLAlignmentHorizontalValues.Center, XLAlignmentVerticalValues.Center, "あいう@786,302")]
    [InlineData(XLAlignmentHorizontalValues.Right, XLAlignmentVerticalValues.Bottom, "あいう@1548,526")]
    [InlineData(XLAlignmentHorizontalValues.Distributed, XLAlignmentVerticalValues.Distributed, "あ@16,302 い@875,302 う@1734,302")]
    public void TextAlignmentShouldPlaceTextInMergedCell(XLAlignmentHorizontalValues horizontal, XLAlignmentVerticalValues vertical, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいう";
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.Vertical = vertical;
            cell.Worksheet.Row(2).Height = 36d;
            cell.Worksheet.Range("A1:B2").Merge();
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldPlaceTextInMergedCell)}_{horizontal}_{vertical}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("あ", false, "あ@29,512")]
    [InlineData("あ", true, "あ@29,504")]
    [InlineData(1d, false, "1@765,512")]
    [InlineData(1d, true, "1@767,504")]
    public void TextAlignmentShouldPlaceLargeTextAtBottomOfMergedCell(object value, bool isWrapped, string expected)
    {
        // Arrange: a vertically merged cell does not move the baseline of the row
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture);
            cell.Style.Font.FontSize = 24d;
            cell.Style.Alignment.WrapText = isWrapped;
            cell.Worksheet.Row(2).Height = 36d;
            cell.Worksheet.Range("A1:A2").Merge();
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldPlaceLargeTextAtBottomOfMergedCell)}_{value}_{isWrapped}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentVerticalValues.Top, 2, "あ@16,85 い@16,187")]
    [InlineData(XLAlignmentVerticalValues.Center, 2, "あ@16,119 い@16,221")]
    [InlineData(XLAlignmentVerticalValues.Bottom, 2, "あ@16,152 い@16,254")]
    [InlineData(XLAlignmentVerticalValues.Justify, 2, "あ@16,85 い@16,255")]
    [InlineData(XLAlignmentVerticalValues.Distributed, 2, "あ@16,85 い@16,255")]
    [InlineData(XLAlignmentVerticalValues.Justify, 1, "あ@16,85")]
    [InlineData(XLAlignmentVerticalValues.Distributed, 1, "あ@16,170")]
    [InlineData(XLAlignmentVerticalValues.Top, 4, "あ@16,85 い@16,187 う@16,289")]
    [InlineData(XLAlignmentVerticalValues.Center, 4, "あ@16,68 い@16,170 う@16,272")]
    [InlineData(XLAlignmentVerticalValues.Bottom, 4, "あ@16,50 い@16,152 う@16,254")]
    [InlineData(XLAlignmentVerticalValues.Distributed, 4, "あ@16,85 い@16,187 う@16,289")]
    public void TextAlignmentShouldPlaceLines(XLAlignmentVerticalValues vertical, int lineCount, string expected)
    {
        // Arrange: three lines are visible in the cell
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = String.Join('\n', "あいうえ".Take(lineCount));
            cell.Style.Alignment.Vertical = vertical;
            cell.Style.Alignment.WrapText = true;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldPlaceLines)}_{vertical}_{lineCount}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(null, XLAlignmentVerticalValues.Bottom, 0, "あ@16,254")]
    [InlineData("B1", XLAlignmentVerticalValues.Bottom, 0, "あ@16,205")]
    [InlineData("B1", XLAlignmentVerticalValues.Bottom, 90, "あ@16,254")]
    [InlineData("B1", XLAlignmentVerticalValues.Center, 0, "あ@16,254")]
    [InlineData("B1:C1", XLAlignmentVerticalValues.Bottom, 0, "あ@16,205")]
    [InlineData("B1:B2", XLAlignmentVerticalValues.Bottom, 0, "あ@16,254")]
    public void TextAlignmentShouldShareBaselineInRow(string? address, XLAlignmentVerticalValues vertical, int rotation, string expected)
    {
        // Arrange: a large font moves up the baseline of the row even if the cell is empty
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あ";
            if (address is not null)
            {
                var range = cell.Worksheet.Range(address);
                range.Merge();
                range.Style.Font.FontSize = 48d;
                range.Style.Alignment.Vertical = vertical;
                range.Style.Alignment.TextRotation = rotation;
            }
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldShareBaselineInRow)}_{address}_{vertical}_{rotation}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Fact]
    public void TextAlignmentShouldKeepSpaceBelowSmallText()
    {
        // Arrange: the other cells of the row are not aligned to the bottom
        using var stream = CreateTextWorkbook(
            static cell =>
            {
                cell.Value = "あ";
                cell.Style.Font.FontSize = 2d;
            },
            static document =>
            {
                var format = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<CellFormat>().First();
                format.ApplyAlignment = true;
                format.Alignment = new Alignment { Vertical = VerticalAlignmentValues.Center };
            });

        // Act
        var pdfBytes = GenerateTextPdf(nameof(TextAlignmentShouldKeepSpaceBelowSmallText), stream);

        // Assert
        Assert.Equal("あ@7,254", TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(true, false, false, "あ@16,205")]
    [InlineData(false, true, false, "あ@16,205")]
    [InlineData(false, true, true, "あ@16,254")]
    public void TextAlignmentShouldUseStyleOfUndefinedCells(bool hasRowStyle, bool hasColumnStyle, bool isDefined, string expected)
    {
        // Arrange: the row or column B has the large font of A9
        using var stream = CreateTextWorkbook(
            cell =>
            {
                cell.Value = "あ";
                cell.Worksheet.Cell("A9").Style.Font.FontSize = 48d;
                if (isDefined)
                {
                    cell.CellRight().Style.Alignment.WrapText = true;
                }
            },
            document =>
            {
                var worksheet = TestWorkbookFactory.GetWorksheet(document);
                var style = worksheet.Descendants<Cell>().Single(static x => x.CellReference == "A9").StyleIndex;
                if (hasRowStyle)
                {
                    var row = worksheet.Descendants<Row>().First();
                    row.StyleIndex = style;
                    row.CustomFormat = true;
                }

                if (hasColumnStyle)
                {
                    TestWorkbookFactory.SetSheetFormat(
                        document,
                        new SheetFormatProperties { DefaultRowHeight = 13.5d },
                        new Column { Min = 1, Max = 1, Width = 20d, CustomWidth = true },
                        new Column { Min = 2, Max = 2, Width = 20d, CustomWidth = true, Style = style });
                }
            });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldUseStyleOfUndefinedCells)}_{hasRowStyle}_{hasColumnStyle}_{isDefined}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData(false, 1, "あ@16,205 あ@16,477")]
    [InlineData(true, 2, "あ@16,205")]
    public void TextAlignmentShouldKeepStyleOfCopiedRow(bool isSheetCopied, int pageNumber, string expected)
    {
        // Arrange: the font of the row is larger than the font of A1
        using var stream = CreateTextWorkbook(static cell =>
        {
            cell.Value = "あ";
            cell.WorksheetRow().Style.Font.FontSize = 48d;
            cell.Style.Font.FontSize = 11d;
        });
        using var workbook = new TemplateWorkbook(stream);
        if (isSheetCopied)
        {
            workbook.CopySheet("Report", "Copy");
        }
        else
        {
            workbook.Sheets[0].GetRow(1).InsertCopyBelow();
        }

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextAlignmentShouldKeepStyleOfCopiedRow)}_{isSheetCopied}", workbook, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes, pageNumber));
    }

    [Theory]
    [InlineData(66, 60, "あいう@214,57 え@274,124 1.5@1110,169")]
    [InlineData(75, 69, "あいう@242,65 え@311,142 1.5@1263,191")]
    [InlineData(130, 119, "あいう@420,110 え@539,243 1.5@2192,329")]
    public void TextAlignmentShouldFollowScaleOfPage(int scale, int size, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいう\nえ";
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            cell.Style.Alignment.WrapText = true;
            cell.CellRight().Value = 1.5d;
            cell.Worksheet.PageSetup.Scale = scale;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldFollowScaleOfPage)}_{scale}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
        Assert.Equal(size * 0.12d, TestHelper.GetLetters(pdfBytes, 1)[0].PointSize, 2);
    }

    [Theory]
    [InlineData(false, "あ@16,254")]
    [InlineData(true, "あ@17,254 あ@19.9,254")]
    public void TextAlignmentShouldWidenPaddingOfBoldText(bool isBold, string expected)
    {
        // Arrange: the padding is a quarter of the width of a digit, and a digit is 48 dots wide
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あ";
            cell.Style.Font.FontSize = 11.5d;
            cell.Style.Font.Bold = isBold;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldWidenPaddingOfBoldText)}_{isBold}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    [Theory]
    [InlineData("11111", 0, "1@16,254 1@73.9,254 1@131.7,254 1@189.6,254 1@247.5,254")]
    [InlineData("11111", 90, "1@885,263 1@885,205.1 1@885,147.3 1@885,89.4 1@885,31.5")]
    [InlineData("あ1い", 0, "あ@16,254 1@108,254 い@165.9,254")]
    [InlineData("ssss", 0, "s@16,254 s@57.9,254 s@99.8,254 s@141.7,254")]
    [InlineData("ssss", 90, "s@885,263 s@885,220.1 s@885,177.2 s@885,134.3")]
    public void TextAlignmentShouldPlaceLettersOnDots(string text, int rotation, string expected)
    {
        // Arrange: a digit is 58 dots wide, and the width of the letter is between 42 and 43 dots
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = text;
            cell.Style.Alignment.TextRotation = rotation;
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldPlaceLettersOnDots)}_{text}_{rotation}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetLetterPositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLAlignmentHorizontalValues.General, 0, "あ@14,254 い@94,254 う@174,254")]
    [InlineData(XLAlignmentHorizontalValues.General, 90, "あ@889,265 い@889,186 う@889,107")]
    [InlineData(XLAlignmentHorizontalValues.General, -90, "あ@23,25 い@23,104 う@23,183")]
    [InlineData(XLAlignmentHorizontalValues.Distributed, 0, "あ@14,254 い@421,254 う@828,254")]
    public void TextAlignmentShouldWidenLettersOfMonospacedFont(XLAlignmentHorizontalValues horizontal, int rotation, string expected)
    {
        // Arrange: the size is 79 dots, and full-width letters of a monospaced font have an even width unless they are rotated
        using var stream = CreateTextWorkbook(cell =>
        {
            cell.Value = "あいう";
            cell.Style.Font.FontSize = 9.5d;
            cell.Style.Alignment.Horizontal = horizontal;
            cell.Style.Alignment.TextRotation = rotation;
        });
        var font = File.ReadAllBytes(TestHelper.IpaExGothicFontPath);
        TestHelper.FindFontTable(font, "OS/2")[35] = 9;

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(TextAlignmentShouldWidenLettersOfMonospacedFont)}_{horizontal}_{rotation}", stream, new TestFontResolver(font));

        // Assert
        Assert.Equal(expected, TestHelper.GetLetterPositions(pdfBytes));
    }

    [Theory]
    [InlineData("ＭＳ Ｐゴシック", 9d, "あ@14,70 あ@934,163 あ@1854,254")]
    [InlineData("ＭＳ Ｐゴシック", 24d, "あ@29,178 あ@949,209 あ@1869,233")]
    [InlineData("メイリオ", 11d, "あ@19,102 あ@939,162 あ@1859,212")]
    [InlineData("游ゴシック", 11d, "あ@17,109 あ@937,168 あ@1857,219")]
    [InlineData("游ゴシック Medium", 14d, "あ@21,138 あ@941,177 あ@1861,205")]
    public void TextAlignmentShouldFollowFontMetrics(string fontName, double fontSize, string expected)
    {
        // Arrange
        using var stream = CreateTextWorkbook(cell =>
        {
            foreach (var (address, vertical) in new[] { ("A1", XLAlignmentVerticalValues.Top), ("B1", XLAlignmentVerticalValues.Center), ("C1", XLAlignmentVerticalValues.Bottom) })
            {
                var target = cell.Worksheet.Cell(address);
                target.Value = "あ";
                target.Style.Font.FontName = fontName;
                target.Style.Font.FontSize = fontSize;
                target.Style.Alignment.Vertical = vertical;
            }
        });

        // Act
        var pdfBytes = GenerateTextPdf($"{nameof(TextAlignmentShouldFollowFontMetrics)}_{fontName}_{fontSize}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdfBytes));
    }

    // A1 is 920 dots wide and 272 dots high, and full-width letters are 92 dots wide
    private static MemoryStream CreateTextWorkbook(Action<IXLCell> configure, Action<SpreadsheetDocument>? postProcess = null, double columnWidth = 20d, double rowHeight = 36d) =>
        TestWorkbookFactory.CreateWorkbook(
            workbook =>
            {
                workbook.Style.Font.FontName = "ＭＳ ゴシック";
                var sheet = workbook.AddWorksheet("Report");
                sheet.PageSetup.PaperSize = XLPaperSize.A4Paper;
                sheet.PageSetup.Margins.Left = 0.5d;
                sheet.PageSetup.Margins.Top = 0.5d;
                sheet.PageSetup.Margins.Right = 0.5d;
                sheet.PageSetup.Margins.Bottom = 0.5d;
                sheet.Row(1).Height = rowHeight;
                configure(sheet.Cell("A1"));
            },
            document =>
            {
                TestWorkbookFactory.SetStandardFont(document, "ＭＳ ゴシック", 11d);
                TestWorkbookFactory.SetSheetFormat(document, new SheetFormatProperties { DefaultRowHeight = 13.5d }, new Column { Min = 1, Max = 5, Width = columnWidth, CustomWidth = true });
                postProcess?.Invoke(document);
            });

    private static byte[] GenerateTextPdf(string testName, MemoryStream stream) =>
        TestHelper.GeneratePdfAndSave(testName, stream, new TestFontResolver(TestHelper.IpaExGothicFontPath));
}
