namespace OysterReport.Tests.Internal;

using OysterReport.Internal.Pdf;

public sealed class TextBreakerTests
{
    //--------------------------------------------------------------------------------
    // Break
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("", 3, "$")]
    [InlineData("あいうえお", 5, "あいうえお$")]
    [InlineData("あいうえお", 2, "あい|うえ|お$")]
    [InlineData("ab cd ef", 5, "ab cd|ef$")]
    [InlineData("ab-cd", 4, "ab-|cd$")]
    [InlineData("あab", 2, "あ|ab$")]
    [InlineData("abあ", 2, "ab|あ$")]
    [InlineData("😀😀😀", 2, "😀😀|😀$")]
    public void BreakShouldFillLines(string text, int availableWidth, string expected)
    {
        Assert.Equal(expected, BreakText(text, availableWidth));
    }

    [Theory]
    [InlineData("あいう。え", 3, "あい|う。え$")]
    [InlineData("あいきゃく", 3, "あい|きゃく$")]
    [InlineData("あいう。」え", 4, "あい|う。」え$")]
    [InlineData("あい「うえ", 3, "あい|「うえ$")]
    [InlineData("金額は￥100", 4, "金額は|￥100$")]
    [InlineData("。。。", 2, "。。|。$")]
    [InlineData("😀😀。", 2, "😀|😀。$")]
    public void BreakShouldKeepForbiddenCharacters(string text, int availableWidth, string expected)
    {
        Assert.Equal(expected, BreakText(text, availableWidth));
    }

    [Theory]
    [InlineData("あい   う", 2, "あい|う$")]
    [InlineData("あい　　う", 2, "あい|う$")]
    [InlineData("あい  ", 2, "あい$")]
    [InlineData("  あい", 3, "  あ|い$")]
    [InlineData("   ", 2, "$")]
    public void BreakShouldHangSpaces(string text, int availableWidth, string expected)
    {
        Assert.Equal(expected, BreakText(text, availableWidth));
    }

    [Theory]
    [InlineData("abcdef", 4, "abcd|ef$")]
    [InlineData("あいう", 0, "あ|い|う$")]
    [InlineData("あ い ", 0, "あ|い$")]
    [InlineData("😀😀", 0, "😀|😀$")]
    public void BreakShouldSplitTextWithoutOpportunity(string text, int availableWidth, string expected)
    {
        Assert.Equal(expected, BreakText(text, availableWidth));
    }

    [Theory]
    [InlineData("あい\nうえ", 3, "あい$うえ$")]
    [InlineData("あいうえ\nお", 3, "あいう|え$お$")]
    [InlineData("\nあ\n\nい\n", 3, "$あ$$い$$")]
    [InlineData("あ \n い", 3, "あ$ い$")]
    public void BreakShouldFollowLineFeed(string text, int availableWidth, string expected)
    {
        Assert.Equal(expected, BreakText(text, availableWidth));
    }

    [Theory]
    [InlineData("あ\tいう", 2, "あ\tい|う$")]
    [InlineData("ab\tcd", 3, "ab\tc|d$")]
    public void BreakShouldIgnoreInvisibleCharacters(string text, int availableWidth, string expected)
    {
        Assert.Equal(expected, BreakText(text, availableWidth));
    }

    [Fact]
    public void BreakShouldReplaceLines()
    {
        // Arrange
        using var lines = new PooledList<TextLine>();
        lines.Add(new TextLine(0, 1, false));

        // Act
        TextBreaker.Break("あい", 5, null, lines);

        // Assert
        Assert.Equal([new TextLine(0, 2, true)], lines.Items.ToArray());
    }

    [Theory]
    [InlineData("あいうえお", 250, false, "あい|うえ|お$")]
    [InlineData("あいうえお", 199, false, "あ|い|う|え|お$")]
    [InlineData("あい   う  ", 200, false, "あい|う$")]
    [InlineData("ab cd ef", 300, false, "ab cd|ef$")]
    [InlineData("yyyyyyyyyy", 350, false, "yyyyyyy|yyy$")]
    [InlineData("AVA。\tあ\n\nA", 200, false, "AVA|。\tあ$$A$")]
    [InlineData("あ😀い", 200, true, "あ😀|い$")]
    [InlineData("あい\n😀", 200, true, "あい$😀$")]
    [InlineData("😀\nあい", 200, true, "😀$あい$")]
    [InlineData("あ", 0, false, "あ$")]
    public void BreakShouldMeasureLines(string text, int availableWidth, bool expectedMissingGlyph, string expected)
    {
        // Arrange: full-width letters are 100 dots wide, and the width of "y" is rounded down
        var face = TrueTypeFont.Load(File.ReadAllBytes(TestHelper.IpaExGothicFontPath));
        var font = new CellFont(new ReportFont(), new PdfFont(face, PrintUnits.ToPoint(100), false, false), null, PrintUnits.FullScalePercent);
        using var lines = new PooledList<TextLine>();

        // Act
        var hasMissingGlyph = TextBreaker.Break(text, availableWidth, font, lines);

        // Assert
        Assert.Equal(expected, FormatLines(text, lines));
        Assert.Equal(expectedMissingGlyph, hasMissingGlyph);
        Assert.All(lines.Items.ToArray(), x => Assert.Equal(font.Measure(text.AsSpan(x.Start, x.Length)) with { HasMissingGlyph = false }, x.Extent with { HasMissingGlyph = false }));
    }

    //--------------------------------------------------------------------------------
    // CanStretch
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("あい", true)]
    [InlineData("aあ", true)]
    [InlineData("あa", true)]
    [InlineData(" a", true)]
    [InlineData("　あ", true)]
    [InlineData("ab", false)]
    [InlineData("-a", false)]
    [InlineData("a ", false)]
    [InlineData("あ　", false)]
    [InlineData("😀", false)]
    public void CanStretchShouldFollowNeighbors(string pair, bool expected)
    {
        Assert.Equal(expected, TextBreaker.CanStretch(pair[0], pair[1]));
    }

    // Every character is one dot wide
    private static string BreakText(string text, int availableWidth)
    {
        using var lines = new PooledList<TextLine>();
        TextBreaker.Break(text, availableWidth, null, lines);
        return FormatLines(text, lines);
    }

    // A line ends with "|", or "$" at the end of a paragraph
    private static string FormatLines(string text, PooledList<TextLine> lines) =>
        String.Concat(lines.Items.ToArray().Select(x => $"{text[x.Start..x.End]}{(x.EndsParagraph ? '$' : '|')}"));
}
