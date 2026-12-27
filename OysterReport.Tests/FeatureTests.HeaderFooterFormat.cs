namespace OysterReport.Tests;

using OysterReport.Tests.Helpers;

using UglyToad.PdfPig.Content;

public sealed partial class FeatureTests
{
    //--------------------------------------------------------------------------------
    // Font
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("&LA", "A@8,89:MS-PGothic:92")]
    [InlineData("&RA", "A@4295,89:MS-PGothic:92")]
    [InlineData("&LABCDEFGH", "A@8,89:MS-PGothic:92 B@66.4,89:MS-PGothic:92 C@125.1,89:MS-PGothic:92 D@186.3,89:MS-PGothic:92 E@246.1,89:MS-PGothic:92 F@298.4,89:MS-PGothic:92 G@349.2,89:MS-PGothic:92 H@411.9,89:MS-PGothic:92")]
    [InlineData("&L&\"Arial,標準\"&14A&\"Times New Roman,太字\"B&\"Arial\"C", "A@0,112:ArialMT:117 B@78,112:TimesNewRomanPS-BoldMT:117 C@156,112:Arial-BoldMT:117")]
    [InlineData("&L&\"Arial,斜体\"&14A&\",標準\"B&\"ＭＳ 明朝,Regular\"C", "A@0,109:Arial-ItalicMT:117 B@99,109:ArialMT:117 C@177,109:MS-Mincho:117")]
    [InlineData("&LA&BB&IC&B&\"ＭＳ 明朝,斜体\"D&IE", "A@0,81:MS-PGothic:92 B@58,81:MS-PGothic:92 B@60.9,81:MS-PGothic:92 C@118,81:MS-PGothic:97 C@120.9,81:MS-PGothic:97 D@195,81:MS-Mincho:97 E@256,81:MS-Mincho:92")]
    [InlineData("&LA&8B&20C_x000A_&14D", "A@0,146:MS-PGothic:92 B@58,146:MS-PGothic:67 C@101,146:MS-PGothic:167 D@0,280:MS-PGothic:117")]
    [InlineData("&L&20A&8B_x000A_C", "A@0,146:MS-PGothic:167 B@106,146:MS-PGothic:67 C@0,237:MS-PGothic:67")]
    [InlineData("&L&20 &8 _x000A_B", "B@0,237:MS-PGothic:67")]
    [InlineData("&L&XA_x000A_B", "A@0,54:MS-PGothic:61 B@0,175:MS-PGothic:61")]
    [InlineData("&LA&XB&X&YC&YD", "A@0,100:MS-PGothic:92 B@58,54:MS-PGothic:61 C@97,118:MS-PGothic:61 D@138,100:MS-PGothic:92")]
    [InlineData("&L&\"游ゴシック,標準\"&YA&Y&XB", "A@0,138:YuGothic-Regular:61 B@40,74:YuGothic-Regular:61")]
    [InlineData("&L&\"游ゴシック,標準\"&YA&Y_x000A_B", "A@0,125:YuGothic-Regular:61 B@0,263:YuGothic-Regular:92")]
    public void HeaderFooterShouldDrawTextInFontOfFormatCodes(string header, string expected)
    {
        // Arrange
        using var stream = CreatePagingHeaderFooter(header, string.Empty);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(HeaderFooterShouldDrawTextInFontOfFormatCodes)}_{header}", stream);

        // Assert
        Assert.Equal(expected, GetHeaderLetters(pdfBytes));
    }

    [Theory]
    [InlineData("&LA&8B&20C_x000A_&14D", "A@0,106:MS-PGothic:67 B@42,106:MS-PGothic:49 C@73,106:MS-PGothic:122 D@0,204:MS-PGothic:85")]
    [InlineData("&L&BA&BB", "A@0,59:MS-PGothic:67 A@2.1,59:MS-PGothic:67 B@43,59:MS-PGothic:67")]
    [InlineData("&LA&XB&X&YC&YD", "A@0,73:MS-PGothic:67 B@42,40:MS-PGothic:45 C@71,86:MS-PGothic:45 D@101,73:MS-PGothic:67")]
    public void HeaderFooterShouldScaleHeightOfFormattedLines(string header, string expected)
    {
        // Arrange
        using var stream = CreatePagingHeaderFooter(header, string.Empty, static document => GetPageSetup(document).Scale = 73u);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(HeaderFooterShouldScaleHeightOfFormattedLines)}_{header}", stream);

        // Assert
        Assert.Equal(expected, GetHeaderLetters(pdfBytes));
    }

    [Fact]
    public void HeaderFooterShouldUseFirstFontOfWorkbook()
    {
        // Arrange
        using var stream = CreatePagingHeaderFooter(
            "&LA&BB",
            string.Empty,
            static document => document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!.Elements<Font>().First().InsertAt(new Bold(), 0));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldUseFirstFontOfWorkbook), stream);

        // Assert
        Assert.Equal("A@0,81:MS-PGothic:92 A@2.9,81:MS-PGothic:92 B@59,81:MS-PGothic:92", GetHeaderLetters(pdfBytes));
    }

    //--------------------------------------------------------------------------------
    // Spaces
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("&RA  ", "A@4239,89:MS-PGothic:92")]
    [InlineData("&R&8A&20  ", "A@4319,60:MS-PGothic:67")]
    [InlineData("&R&20A&8 _x000A_B", "A@4255,146:MS-PGothic:167 B@4318,237:MS-PGothic:67")]
    public void HeaderFooterShouldIgnoreTrailingSpacesOfFormattedLines(string header, string expected)
    {
        // Arrange
        using var stream = CreatePagingHeaderFooter(header, string.Empty);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(HeaderFooterShouldIgnoreTrailingSpacesOfFormattedLines)}_{header}", stream);

        // Assert
        Assert.Equal(expected, GetHeaderLetters(pdfBytes));
    }

    //--------------------------------------------------------------------------------
    // Color
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("&LA&KFF0000", "A#000000")]
    [InlineData("&LA&KFF0000B&K00ff00C", "A#000000 B#FF0000 C#00FF00")]
    [InlineData("&L&K04+000A&K04-050B&K04+050C&K04+150D", "A#4F81BD B#254061 C#A7C0DE D#4F81BD")]
    [InlineData("&L&K0000G0A&K04+100B&K04-100C", "A#000000 B#FFFFFF C#000000")]
    [InlineData("&L&K99+000A&KG0000GB&KZZZZZZC&K04 000", "A#FFFFFF B#000010 C#333333 0#333333 4#333333 0#333333 0#333333 0#333333")]
    public void HeaderFooterShouldDrawTextInColor(string header, string expected)
    {
        // Arrange
        using var stream = CreatePagingHeaderFooter(header, string.Empty);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(HeaderFooterShouldDrawTextInColor)}_{header}", stream);

        // Assert
        Assert.Equal(expected, String.Join(' ', GetHeaderText(pdfBytes).Select(static x => $"{x.Value}{FormatColor(x.Color.ToRGBValues())}")));
    }

    private static string FormatColor((double R, double G, double B) color) =>
        $"#{(int)Math.Round(color.R * 255d):X2}{(int)Math.Round(color.G * 255d):X2}{(int)Math.Round(color.B * 255d):X2}";

    //--------------------------------------------------------------------------------
    // Rule
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("&L&20&UA&UB&EC&ED&SE", "0,157,106,12 212,150,111,6 212,163,111,6 431,99,95,8")]
    [InlineData("&L&20&UAA  &UB", "0,157,314,12")]
    [InlineData("&L&20&UA  ", "8,165,208,12")]
    [InlineData("&L&20&U&XA", "8,199,70,12")]
    [InlineData("&L&20&U  ", "8,165,102,12")]
    [InlineData("&L&20&S  ", "8,107,102,8")]
    [InlineData("&L&20&U&IA", "8,165,106,12")]
    public void HeaderFooterShouldDrawRules(string header, string expected)
    {
        // Arrange
        using var stream = CreatePagingHeaderFooter(header, string.Empty);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(HeaderFooterShouldDrawRules)}_{header}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    //--------------------------------------------------------------------------------
    // Helper
    //--------------------------------------------------------------------------------

    // The body text is below the first 100 points of the page
    private static IEnumerable<Letter> GetHeaderText(byte[] pdfBytes)
    {
        var height = TestHelper.GetPageSize(pdfBytes, 1).Height;
        return TestHelper.GetLetters(pdfBytes, 1).Where(x => (height - x.StartBaseLine.Y < 100d) && !String.IsNullOrWhiteSpace(x.Value));
    }

    // Letters with the position from the margins and the size in dots (e.g. "A@8,87:Arial-BoldMT:117"). Simulated bold letters appear twice
    private static string GetHeaderLetters(byte[] pdfBytes)
    {
        var height = TestHelper.GetPageSize(pdfBytes, 1).Height;
        return String.Join(' ', GetHeaderText(pdfBytes).Select(x => String.Create(
            CultureInfo.InvariantCulture,
            $"{x.Value}@{Math.Round((x.StartBaseLine.X - 36d) / 0.12d, 1):0.#},{Math.Round((height - x.StartBaseLine.Y - 36d) / 0.12d, 1):0.#}:{x.FontName![7..]}:{x.PointSize / 0.12d:0}")));
    }
}
