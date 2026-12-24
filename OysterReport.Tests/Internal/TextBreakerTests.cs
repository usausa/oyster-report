namespace OysterReport.Tests.Internal;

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
        var lines = new List<TextLine> { new(0, 1, false) };

        // Act
        TextBreaker.Break("あい", 5, null, lines);

        // Assert
        Assert.Equal([new TextLine(0, 2, true)], lines);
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

    // Every character is one dot wide, and a line ends with "|", or "$" at the end of a paragraph
    private static string BreakText(string text, int availableWidth)
    {
        var lines = new List<TextLine>();
        TextBreaker.Break(text, availableWidth, null, lines);
        return String.Concat(lines.Select(x => $"{text[x.Start..x.End]}{(x.EndsParagraph ? '$' : '|')}"));
    }
}
