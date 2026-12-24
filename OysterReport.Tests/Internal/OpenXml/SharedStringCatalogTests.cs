namespace OysterReport.Tests.Internal.OpenXml;

using DocumentFormat.OpenXml.Packaging;

public sealed class SharedStringCatalogTests
{
    [Fact]
    public void LoadShouldReturnEmptyArrayWhenPartIsNull()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook => workbook.AddWorksheet("Report"));
        using var document = SpreadsheetDocument.Open(stream, isEditable: false);

        // Act
        var result = SharedStringCatalog.Load(null, StyleCatalog.Load(document.WorkbookPart!, CultureInfo.InvariantCulture));

        // Assert
        Assert.Empty(result);
    }

    [Fact]
    public void LoadShouldReturnEmptyArrayWhenWorkbookHasNoSharedStrings()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").SetValue(123);
        });

        // Act
        var catalog = LoadCatalog(stream);

        // Assert
        Assert.Empty(catalog);
    }

    [Fact]
    public void LoadShouldExtractTextFromSimpleSharedStrings()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Alpha";
            sheet.Cell("A2").Value = "Beta";
            sheet.Cell("A3").Value = "Gamma";
        });

        // Act
        var catalog = LoadCatalog(stream);

        // Assert
        Assert.Equal(3, catalog.Length);
        Assert.Contains("Alpha", catalog);
        Assert.Contains("Beta", catalog);
        Assert.Contains("Gamma", catalog);
    }

    [Fact]
    public void LoadShouldConcatenateRichTextRunsIntoSingleString()
    {
        // Arrange — ClosedXML emits rich-text runs when fragments have different formatting.
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var richText = sheet.Cell("A1").GetRichText();
            richText.AddText("Hello").SetBold();
            richText.AddText(" ");
            richText.AddText("World").SetItalic();
        });

        // Act
        var catalog = LoadCatalog(stream);

        // Assert
        Assert.Single(catalog);
        Assert.Equal("Hello World", catalog[0]);
    }

    [Fact]
    public void LoadShouldDeduplicateSharedStringsAcrossSheet()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Repeat";
            sheet.Cell("A2").Value = "Repeat";
            sheet.Cell("A3").Value = "Unique";
        });

        // Act
        var catalog = LoadCatalog(stream);

        // Assert
        Assert.Equal(2, catalog.Length);
    }

    [Theory]
    [InlineData("A_x000D_B", "AB")]
    [InlineData("A_x000D_\nB", "A\nB")]
    [InlineData("A\r\nB", "A\nB")]
    [InlineData("A_x000a_B", "A\nB")]
    [InlineData("A_x3042_B", "AあB")]
    [InlineData("A_xD83D__xDE00_B", "A😀B")]
    [InlineData("_x005F_x000D_", "_x000D_")]
    [InlineData("_x005F__x005F_", "__")]
    [InlineData("_x_x0041_", "_xA")]
    [InlineData("_X0041_", "_X0041_")]
    [InlineData("_x041_", "_x041_")]
    [InlineData("_x00zz_", "_x00zz_")]
    [InlineData("_x 041_", "_x 041_")]
    [InlineData("A_x0041", "A_x0041")]
    [InlineData("A_x0041BC", "A_x0041BC")]
    [InlineData("A_x", "A_x")]
    public void LoadShouldDecodeEscapedCharacters(string text, string expected)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook => workbook.AddWorksheet("Report").Cell("A1").Value = "placeholder",
            document =>
            {
                var item = document.WorkbookPart!.SharedStringTablePart!.SharedStringTable!.Elements<SharedStringItem>().Single();
                item.Text = new Text(text);
            });

        // Act
        var catalog = LoadCatalog(stream);

        // Assert
        Assert.Equal(expected, Assert.Single(catalog));
    }

    [Fact]
    public void LoadShouldReadFontOfWholeText()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Plain";
            sheet.Cell("A2").GetRichText().AddText("Whole").SetFontName("Arial").SetFontSize(20d).SetBold();
            var richText = sheet.Cell("A3").GetRichText();
            richText.AddText("Bold").SetBold();
            richText.AddText("Italic").SetItalic();
        });

        // Act
        var strings = LoadStrings(stream);

        // Assert
        Assert.Equal(["Plain", "Whole", "BoldItalic"], strings.Select(static x => x.Text));
        Assert.Equal([false, true, true], strings.Select(static x => x.IsRichText));
        Assert.Null(strings[0].Font);
        Assert.True(strings[1].Font is { Name: "Arial", Size: 20d, Bold: true });
        Assert.Null(strings[2].Font);
    }

    private static string[] LoadCatalog(Stream stream) => Array.ConvertAll(LoadStrings(stream), static x => x.Text);

    private static SharedString[] LoadStrings(Stream stream)
    {
        stream.Position = 0;
        using var doc = SpreadsheetDocument.Open(stream, isEditable: false);
        return SharedStringCatalog.Load(doc.WorkbookPart!.SharedStringTablePart, StyleCatalog.Load(doc.WorkbookPart, CultureInfo.InvariantCulture));
    }
}
