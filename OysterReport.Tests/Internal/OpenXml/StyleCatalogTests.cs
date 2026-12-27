namespace OysterReport.Tests.Internal.OpenXml;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

public sealed class StyleCatalogTests
{
    //--------------------------------------------------------------------------------
    // Defaults when no stylesheet exists
    //--------------------------------------------------------------------------------

    [Fact]
    public void LoadShouldReturnDefaultsWhenStylesheetPartMissing()
    {
        // Arrange — build a minimal workbook without a WorkbookStylesPart.
        using var stream = new MemoryStream();
        using (var doc = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new Workbook();
            var wsPart = wbPart.AddNewPart<WorksheetPart>();
            wsPart.Worksheet = [with(new SheetData())];
            var sheets = wbPart.Workbook.AppendChild(new Sheets());
            sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1u, Name = "Report" });
        }

        // Act
        var styles = LoadStyles(stream);

        // Assert
        Assert.Single(styles.Fonts);
        Assert.Equal("Calibri", styles.Fonts[0].Name);
        Assert.Equal(11d, styles.Fonts[0].Size);
        Assert.Equal("#FF000000", styles.Fonts[0].ColorHex);
        Assert.Single(styles.Fills);
        Assert.Equal(FillPattern.None, styles.Fills[0].Pattern);
        Assert.Single(styles.Borders);
        Assert.Equal(BorderLineStyle.None, styles.Borders[0].LeftStyle);
        Assert.Single(styles.CellXfs);
        Assert.Empty(styles.CustomNumberFormats);
        Assert.Equal("Calibri", styles.DefaultFontName);
        Assert.Equal(11d, styles.DefaultFontSize);
    }

    //--------------------------------------------------------------------------------
    // Font properties
    //--------------------------------------------------------------------------------

    [Fact]
    public void LoadShouldReadBoldItalicUnderlineStrikeFromFontEntry()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = "Styled";
            cell.Style.Font.Bold = true;
            cell.Style.Font.Italic = true;
            cell.Style.Font.Underline = XLFontUnderlineValues.Single;
            cell.Style.Font.Strikethrough = true;
            cell.Style.Font.FontSize = 14d;
            cell.Style.Font.FontName = "Arial";
        });

        // Act
        var styles = LoadStyles(stream);

        // Assert
        Assert.Contains(styles.Fonts, f =>
            f is { Name: "Arial", Size: 14d, Bold: true, Italic: true, Underline: UnderlineStyle.Single, Strike: true });
    }

    [Fact]
    public void LoadShouldReadUnderlineByValue()
    {
        // Arrange
        string[] names = ["None", "Default", "Single", "Double", "SingleAccounting", "DoubleAccounting"];
        using var stream = TestWorkbookFactory.CreateWorkbook(
            workbook =>
            {
                var sheet = workbook.AddWorksheet("Report");
                for (var i = 0; i < names.Length; i++)
                {
                    var cell = sheet.Cell(i + 1, 1);
                    cell.Value = names[i];
                    cell.Style.Font.FontName = names[i];
                    cell.Style.Font.Underline = XLFontUnderlineValues.Single;
                }
            },
            document =>
            {
                var fonts = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!.Elements<Font>().ToDictionary(static x => x.FontName!.Val!.Value!);
                fonts["None"].Underline = new Underline { Val = UnderlineValues.None };
                fonts["Default"].Underline = new Underline();
                fonts["Double"].Underline = new Underline { Val = UnderlineValues.Double };
                fonts["SingleAccounting"].Underline = new Underline { Val = UnderlineValues.SingleAccounting };
                fonts["DoubleAccounting"].Underline = new Underline { Val = UnderlineValues.DoubleAccounting };
            });

        // Act
        var styles = LoadStyles(stream);

        // Assert
        Assert.Equal(UnderlineStyle.None, Assert.Single(styles.Fonts, static x => x.Name == "None").Underline);
        Assert.Equal(UnderlineStyle.Single, Assert.Single(styles.Fonts, static x => x.Name == "Default").Underline);
        Assert.Equal(UnderlineStyle.Single, Assert.Single(styles.Fonts, static x => x.Name == "Single").Underline);
        Assert.Equal(UnderlineStyle.Double, Assert.Single(styles.Fonts, static x => x.Name == "Double").Underline);
        Assert.Equal(UnderlineStyle.SingleAccounting, Assert.Single(styles.Fonts, static x => x.Name == "SingleAccounting").Underline);
        Assert.Equal(UnderlineStyle.DoubleAccounting, Assert.Single(styles.Fonts, static x => x.Name == "DoubleAccounting").Underline);
    }

    [Fact]
    public void LoadShouldUseFirstFontAsDefault()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            workbook.AddWorksheet("Report").Cell("A1").Value = "Hello";
        });

        // Act
        var styles = LoadStyles(stream);

        // Assert
        Assert.NotEmpty(styles.Fonts);
        Assert.Equal(styles.Fonts[0].Name, styles.DefaultFontName);
        Assert.Equal(styles.Fonts[0].Size, styles.DefaultFontSize);
    }

    [Fact]
    public void LoadShouldUseFontOfNormalStyleAsDefault()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook => workbook.AddWorksheet("Report").Cell("A1").Value = "Hello",
            static document =>
            {
                var stylesheet = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                var fontId = (uint)stylesheet.Fonts!.Elements<Font>().Count();
                stylesheet.Fonts.Append(new Font(new FontSize { Val = 10d }, new FontName { Val = "Meiryo UI" }));
                var formatId = (uint)stylesheet.CellStyleFormats!.Elements<CellFormat>().Count();
                stylesheet.CellStyleFormats.Append(new CellFormat { FontId = fontId });
                stylesheet.CellStyles!.PrependChild(new CellStyle { Name = "Comma", FormatId = 0u, BuiltinId = 3u });
                stylesheet.CellStyles.Elements<CellStyle>().First(static x => x.BuiltinId?.Value == 0u).FormatId = formatId;
            });

        // Act
        var styles = LoadStyles(stream);

        // Assert
        Assert.Equal("Meiryo UI", styles.DefaultFontName);
        Assert.Equal(10d, styles.DefaultFontSize);
    }

    [Theory]
    [InlineData("en-US", "<a:latin typeface=\"Body\"/><a:ea typeface=\"East\"/><a:font script=\"Jpan\" typeface=\"Japanese\"/>", "Body")]
    [InlineData("ja-JP", "<a:latin typeface=\"Body\"/><a:ea typeface=\"East\"/><a:font script=\"Jpan\" typeface=\"Japanese\"/>", "Japanese")]
    [InlineData("ja-JP", "<a:latin typeface=\"Body\"/><a:ea typeface=\"East\"/>", "East")]
    [InlineData("ja-JP", "<a:latin typeface=\"Body\"/><a:ea typeface=\"\"/>", null)]
    public void LoadShouldReadThemeFonts(string culture, string fonts, string? expected)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook => workbook.AddWorksheet("Report").Cell("A1").Value = "Hello",
            document =>
            {
                using var theme = new MemoryStream(Encoding.UTF8.GetBytes($"""
                    <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test"><a:themeElements><a:fontScheme name="Test">
                    <a:majorFont><a:latin typeface="Heading"/><a:ea typeface="Heading"/></a:majorFont><a:minorFont>{fonts}</a:minorFont>
                    </a:fontScheme></a:themeElements></a:theme>
                    """));
                document.WorkbookPart!.ThemePart!.FeedData(theme);
            });

        // Act
        var styles = LoadStyles(stream, culture);

        // Assert
        Assert.Equal(expected, styles.BodyFontName);
        Assert.Equal("Heading", styles.HeadingFontName);
    }

    [Theory]
    [InlineData("ja-JP", "游ゴシック", "游ゴシック Light")]
    [InlineData("en-US", null, null)]
    public void LoadShouldUseFontsOfCultureWithoutTheme(string culture, string? expectedBody, string? expectedHeading)
    {
        // Act
        var styles = LoadEmptyStyles(culture);

        // Assert
        Assert.Equal(expectedBody, styles.BodyFontName);
        Assert.Equal(expectedHeading, styles.HeadingFontName);
    }

    [Fact]
    public void LoadShouldUseFirstFontForHeaderAndFooter()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook => workbook.AddWorksheet("Report").Cell("A1").Value = "Hello",
            static document => document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!.ReplaceChild(
                new Font(new Bold(), new Italic(), new Strike(), new Underline(), new FontSize { Val = 12d }, new Color { Rgb = "FF00FF00" }, new FontName { Val = "Arial" }),
                document.WorkbookPart.WorkbookStylesPart.Stylesheet.Fonts.Elements<Font>().First()));

        // Act
        var styles = LoadStyles(stream);

        // Assert
        Assert.Equal(new ReportFont { Name = "Arial", Size = 12d, Bold = true, Italic = true, Strikeout = true, Underline = UnderlineStyle.Single, ColorHex = "#FF00FF00" }, styles.HeaderFooterFont);
    }

    //--------------------------------------------------------------------------------
    // Fills / borders / cell formats
    //--------------------------------------------------------------------------------

    [Fact]
    public void LoadShouldReadSolidFillEntry()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = "Filled";
            cell.Style.Fill.BackgroundColor = XLColor.FromArgb(255, 255, 0, 0);
        });

        // Act
        var styles = LoadStyles(stream);

        // Assert — at least one fill entry must be a solid pattern when a cell has background colour.
        Assert.Contains(styles.Fills, f => f.Pattern == FillPattern.Solid);
    }

    [Fact]
    public void LoadShouldReadBorderLineStyles()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = "Bordered";
            cell.Style.Border.LeftBorder = XLBorderStyleValues.Thin;
            cell.Style.Border.RightBorder = XLBorderStyleValues.Medium;
            cell.Style.Border.TopBorder = XLBorderStyleValues.Thick;
            cell.Style.Border.BottomBorder = XLBorderStyleValues.Dashed;
        });

        // Act
        var styles = LoadStyles(stream);

        // Assert
        Assert.Contains(styles.Borders, b =>
            b is { LeftStyle: BorderLineStyle.Thin, RightStyle: BorderLineStyle.Medium, TopStyle: BorderLineStyle.Thick, BottomStyle: BorderLineStyle.Dashed });
    }

    [Fact]
    public void LoadShouldReadCellAlignmentAndWrapText()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = "Aligned";
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            cell.Style.Alignment.WrapText = true;
        });

        // Act
        var styles = LoadStyles(stream);

        // Assert
        Assert.Contains(styles.CellXfs, x =>
            x is { Horizontal: HorizontalAlignment.Center, Vertical: VerticalAlignment.Top, WrapText: true });
    }

    [Fact]
    public void LoadShouldReadTextLayoutOfAlignment()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var alignment = workbook.AddWorksheet("Report").Cell("A1").Style.Alignment;
            alignment.Horizontal = XLAlignmentHorizontalValues.Distributed;
            alignment.Indent = 3;
            alignment.TextRotation = 255;
            alignment.ShrinkToFit = true;
            alignment.JustifyLastLine = true;
        });

        // Act
        var styles = LoadStyles(stream);

        // Assert
        Assert.Contains(styles.CellXfs, static x =>
            x is { Horizontal: HorizontalAlignment.Distributed, Indent: 3, Direction: TextDirection.Stacked, ShrinkToFit: true, JustifiesLastLine: true });
        Assert.Contains(styles.CellXfs, static x =>
            x is { Horizontal: HorizontalAlignment.General, Indent: 0, Direction: TextDirection.Horizontal, ShrinkToFit: false, JustifiesLastLine: false });
    }

    //--------------------------------------------------------------------------------
    // Rich text
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("<t>あ</t>", null)]
    [InlineData("<r><t>あ</t></r>", null)]
    [InlineData("<r><rPr/><t>あ</t></r>", null)]
    [InlineData("<r><rPr><b/></rPr><t>あ</t></r>", "Meiryo UI 10 True False None False #FF000000")]
    [InlineData("<r><rPr><rFont val=\"Arial\"/></rPr><t>あ</t></r>", "Arial 10 False False None False #FF000000")]
    [InlineData("<r><rPr><sz val=\"20\"/><i/><strike/><color rgb=\"FFFF0000\"/></rPr><t>あ</t></r>", "Meiryo UI 20 False True None True #FFFF0000")]
    [InlineData("<r><rPr><b val=\"0\"/><u val=\"double\"/></rPr><t>あ</t></r>", "Meiryo UI 10 False False Double False #FF000000")]
    [InlineData("<r><rPr><b/></rPr><t>あ</t></r><r><rPr><b/></rPr><t>い</t></r>", "Meiryo UI 10 True False None False #FF000000")]
    [InlineData("<r><rPr><b/></rPr><t>あ</t></r><r><rPr><i/></rPr><t></t></r>", "Meiryo UI 10 True False None False #FF000000")]
    [InlineData("<r><rPr><b/></rPr><t>あ</t></r><r><rPr><i/></rPr><t>い</t></r>", null)]
    [InlineData("<r><t>あ</t></r><r><rPr><b/></rPr><t>い</t></r>", null)]
    public void ResolveRunFontShouldReturnFontOfWholeText(string content, string? expected)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook => workbook.AddWorksheet("Report").Cell("A1").Value = "placeholder",
            static document => TestWorkbookFactory.SetStandardFont(document, "Meiryo UI", 10d));
        var styles = LoadStyles(stream);
        var item = new SharedStringItem($"<si xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">{content}</si>");

        // Act
        var result = styles.ResolveRunFont(item);

        // Assert
        Assert.Equal(expected, result is null ? null : $"{result.Name} {result.Size} {result.Bold} {result.Italic} {result.Underline} {result.Strikeout} {result.ColorHex}");
    }

    //--------------------------------------------------------------------------------
    // Number formats
    //--------------------------------------------------------------------------------

    [Fact]
    public void LoadShouldReadCustomNumberFormat()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = 123.456;
            cell.Style.NumberFormat.Format = "0.000";
        });

        // Act
        var styles = LoadStyles(stream);

        // Assert
        Assert.Contains("0.000", styles.CustomNumberFormats.Values);
    }

    [Theory]
    [InlineData(0, "General")]
    [InlineData(1, "0")]
    [InlineData(2, "0.00")]
    [InlineData(3, "#,##0")]
    [InlineData(4, "#,##0.00")]
    [InlineData(9, "0%")]
    [InlineData(10, "0.00%")]
    [InlineData(14, "mm-dd-yy")]
    [InlineData(22, "m/d/yy h:mm")]
    [InlineData(47, "mm:ss.0")]
    [InlineData(49, "@")]
    [InlineData(9999, "General")]
    public void ResolveNumberFormatShouldReturnBuiltInCode(int numFmtId, string expected)
    {
        // Arrange
        var styles = LoadEmptyStyles();

        // Act
        var result = styles.ResolveNumberFormat(numFmtId);

        // Assert
        Assert.Equal(expected, result);
    }

    [Fact]
    public void ResolveNumberFormatShouldPreferCustomFormatOverBuiltIn()
    {
        // Arrange — register a custom code for an arbitrary id (>= 164 is convention for custom).
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("A1");
            cell.Value = 1d;
            cell.Style.NumberFormat.Format = "[Red]0.0";
        });

        var styles = LoadStyles(stream);
        var customId = styles.CustomNumberFormats.First(kv => kv.Value == "[Red]0.0").Key;

        // Act
        var result = styles.ResolveNumberFormat(customId);

        // Assert
        Assert.Equal("[Red]0.0", result);
    }

    [Theory]
    [InlineData(5, -1234.5d, "¥-1,235")]
    [InlineData(6, -1234.5d, "¥-1,235")]
    [InlineData(7, -1234.5d, "¥-1,234.50")]
    [InlineData(8, -1234.5d, "¥-1,234.50")]
    [InlineData(14, 45672.54524305555d, "2025/1/15")]
    [InlineData(22, 45672.54524305555d, "2025/1/15 13:05")]
    [InlineData(27, 45672.54524305555d, "R7.1.15")]
    [InlineData(28, 45672.54524305555d, "令和7年1月15日")]
    [InlineData(29, 45672.54524305555d, "令和7年1月15日")]
    [InlineData(30, 45672.54524305555d, "1/15/25")]
    [InlineData(31, 45672.54524305555d, "2025年1月15日")]
    [InlineData(32, 45672.54524305555d, "13時05分")]
    [InlineData(33, 45672.54524305555d, "13時05分09秒")]
    [InlineData(34, 45672.54524305555d, "2025年1月")]
    [InlineData(35, 45672.54524305555d, "1月15日")]
    [InlineData(36, 45672.54524305555d, "R7.1.15")]
    [InlineData(37, -1234.5d, "-1,235")]
    [InlineData(38, -1234.5d, "-1,235")]
    [InlineData(39, -1234.5d, "-1,234.50")]
    [InlineData(40, -1234.5d, "-1,234.50")]
    [InlineData(50, 45672.54524305555d, "R7.1.15")]
    [InlineData(51, 45672.54524305555d, "令和7年1月15日")]
    [InlineData(52, 45672.54524305555d, "2025年1月")]
    [InlineData(53, 45672.54524305555d, "1月15日")]
    [InlineData(54, 45672.54524305555d, "令和7年1月15日")]
    [InlineData(55, 45672.54524305555d, "2025年1月")]
    [InlineData(56, 45672.54524305555d, "1月15日")]
    [InlineData(57, 45672.54524305555d, "R7.1.15")]
    [InlineData(58, 45672.54524305555d, "令和7年1月15日")]
    public void GetFormatCodeShouldRenderJapaneseBuiltInFormat(int numFmtId, double value, string expected)
    {
        // Arrange
        var styles = LoadEmptyStyles("ja-JP");

        // Act
        var result = styles.GetFormatCode(numFmtId).Format(value).Text;

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", "ja-JP", "2025年1月15日")]
    [InlineData("[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", "en-US", "Wednesday, January 15, 2025")]
    [InlineData("[$-F400]h:mm:ss\\ AM/PM", "ja-JP", "13:05:09")]
    [InlineData("[$-F400]h:mm:ss\\ AM/PM", "en-US", "1:05:09 PM")]
    public void GetFormatCodeShouldRenderSystemDateAndTime(string code, string culture, string expected)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            workbook.AddWorksheet("Report").Cell("A1").Style.NumberFormat.Format = code;
        });

        var styles = LoadStyles(stream, culture);
        var customId = styles.CustomNumberFormats.First(kv => kv.Value == code).Key;

        // Act
        var result = styles.GetFormatCode(customId).Format(45672.54524305555).Text;

        // Assert
        Assert.Equal(expected, result);
    }

    [Fact]
    public void LoadShouldPreferFormatCode16()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            workbook =>
            {
                workbook.AddWorksheet("Report").Cell("A1").Style.NumberFormat.Format = "[$]ggge\"年\";@";
            },
            document =>
            {
                var numberingFormat = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Descendants<NumberingFormat>().First(static x => x.FormatCode == "[$]ggge\"年\";@");
                numberingFormat.SetAttribute(new OpenXmlAttribute("x16r2", "formatCode16", "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main", "[$-ja-JP-x-gannen]ggge\"年\";@"));
            });

        // Act
        var styles = LoadStyles(stream);

        // Assert
        var customId = styles.CustomNumberFormats.First(static kv => kv.Value == "[$-ja-JP-x-gannen]ggge\"年\";@").Key;
        Assert.Equal("令和元年", styles.GetFormatCode(customId).Format(43586).Text);
    }

    [Theory]
    [InlineData(14)]
    [InlineData(15)]
    [InlineData(16)]
    [InlineData(17)]
    [InlineData(18)]
    [InlineData(19)]
    [InlineData(20)]
    [InlineData(21)]
    [InlineData(22)]
    [InlineData(45)]
    [InlineData(46)]
    [InlineData(47)]
    public void IsDateTimeFormatShouldReturnTrueForDateTimeBuiltIns(int numFmtId)
    {
        // Arrange
        var styles = LoadEmptyStyles();

        // Act
        var result = styles.GetFormatCode(numFmtId).IsDateTime;

        // Assert
        Assert.True(result);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(9)]
    [InlineData(49)]
    public void IsDateTimeFormatShouldReturnFalseForNonDateTimeBuiltIns(int numFmtId)
    {
        // Arrange
        var styles = LoadEmptyStyles();

        // Act
        var result = styles.GetFormatCode(numFmtId).IsDateTime;

        // Assert
        Assert.False(result);
    }

    //--------------------------------------------------------------------------------
    // Helpers
    //--------------------------------------------------------------------------------

    private static StyleCatalog LoadStyles(Stream stream, string culture = "")
    {
        stream.Position = 0;
        using var doc = SpreadsheetDocument.Open(stream, isEditable: false);
        return StyleCatalog.Load(doc.WorkbookPart!, CultureInfo.GetCultureInfo(culture));
    }

    private static StyleCatalog LoadEmptyStyles(string culture = "")
    {
        // Build a minimal workbook without a WorkbookStylesPart so the catalog has
        // no custom number-format entries that could shadow built-in ids during lookup.
        var stream = new MemoryStream();
        using (var doc = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new Workbook();
            var wsPart = wbPart.AddNewPart<WorksheetPart>();
            wsPart.Worksheet = [with(new SheetData())];
            var sheets = wbPart.Workbook.AppendChild(new Sheets());
            sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1u, Name = "Report" });
        }
        return LoadStyles(stream, culture);
    }
}
