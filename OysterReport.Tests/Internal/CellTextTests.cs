namespace OysterReport.Tests.Internal;

using OysterReport.Internal.Pdf;

public sealed class CellTextTests : IDisposable
{
    private const int PixelSize = 100;

    private static readonly Lazy<TrueTypeFont> IpaExGothic = new(static () => TrueTypeFont.Load(File.ReadAllBytes(TestHelper.IpaExGothicFontPath)));

    private static readonly Lazy<TrueTypeFont> CompactFont = new(static () => TrueTypeFont.Load(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Assets", "OysterTestCompactFont.otf"))));

    private readonly PooledList<CellTextRun> runs = new();
    private readonly PooledList<TextBox> rules = new();

    public void Dispose()
    {
        runs.Dispose();
        rules.Dispose();
    }

    //--------------------------------------------------------------------------------
    // Bounds
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(nameof(TextDirection.Horizontal), 0d, -88d, 200d, 20d)]
    [InlineData(nameof(TextDirection.Up), -88d, -200d, 20d, 0d)]
    [InlineData(nameof(TextDirection.Down), -20d, 0d, 88d, 200d)]
    [InlineData(nameof(TextDirection.Stacked), 0d, -88d, 200d, 20d)]
    public void BoundsShouldFollowDirection(string direction, double left, double top, double right, double bottom)
    {
        // Act
        var text = CreateText(IpaExGothic.Value, "あい", direction);

        // Assert
        Assert.Equal(new TextBox(left, top, right, bottom), text.GetBounds());
    }

    [Fact]
    public void BoundsShouldIncludeSlantOfItalic()
    {
        // Act
        var text = CreateText(IpaExGothic.Value, "あい", nameof(TextDirection.Horizontal), isItalic: true);

        // Assert
        Assert.Equal(200d + (88d * PdfFont.ItalicSkew), text.GetBounds().Right);
    }

    //--------------------------------------------------------------------------------
    // FitsInk
    //--------------------------------------------------------------------------------

    // The ink of the letters is (10.4, -78.9)-(89.1, 3.3), (13.9, -67.4)-(91.9, -1.9), and (5.5, -54.1)-(51.6, 19.6)
    [Theory]
    [InlineData("あ", 10d, -79d, 90d, 4d, true)]
    [InlineData("あ", 11d, -79d, 90d, 4d, false)]
    [InlineData("あ", 10d, -78d, 90d, 4d, false)]
    [InlineData("あ", 10d, -79d, 89d, 4d, false)]
    [InlineData("あ", 10d, -79d, 90d, 3d, false)]
    [InlineData("いあ", 0d, -79d, 200d, 4d, true)]
    [InlineData("いあ", 0d, -79d, 200d, 3d, false)]
    [InlineData("いあ", 0d, -79d, 190d, 4d, false)]
    [InlineData("い", 0d, -68d, 200d, -1d, true)]
    [InlineData("い", 0d, -68d, 200d, -2d, false)]
    [InlineData("い　\t ", 0d, -68d, 400d, -1d, true)]
    [InlineData("g", 5d, -55d, 53d, 20d, true)]
    [InlineData("g", 5d, -55d, 51d, 20d, false)]
    public void FitsInkShouldFollowOutline(string value, double left, double top, double right, double bottom, bool expected)
    {
        // Arrange
        var text = CreateText(IpaExGothic.Value, value, nameof(TextDirection.Horizontal));

        // Act
        var result = text.FitsInk(new TextBox(left, top, right, bottom));

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData(-11d, false)]
    [InlineData(-10d, true)]
    [InlineData(5d, true)]
    [InlineData(6d, false)]
    public void FitsInkShouldFollowPlaceOfText(double x, bool expected)
    {
        // Arrange: the ink of the letter is from 10.4 to 89.1
        var text = CreateText(IpaExGothic.Value, "あ", nameof(TextDirection.Horizontal), x: x);

        // Act
        var result = text.FitsInk(new TextBox(0d, -100d, 95d, 100d));

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData(5d, true)]
    [InlineData(6d, false)]
    public void FitsInkShouldFollowRules(double bottom, bool expected)
    {
        // Arrange
        var text = CreateText(IpaExGothic.Value, "あ", nameof(TextDirection.Horizontal), rule: new TextBox(0d, 3d, 100d, bottom));

        // Act
        var result = text.FitsInk(new TextBox(0d, -80d, 100d, 5d));

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData(nameof(TextDirection.Horizontal), false, false, false, true)]
    [InlineData(nameof(TextDirection.Horizontal), true, false, false, false)]
    [InlineData(nameof(TextDirection.Horizontal), false, true, false, false)]
    [InlineData(nameof(TextDirection.Horizontal), false, false, true, false)]
    [InlineData(nameof(TextDirection.Up), false, false, false, false)]
    [InlineData(nameof(TextDirection.Down), false, false, false, false)]
    [InlineData(nameof(TextDirection.Stacked), false, false, false, false)]
    public void FitsInkShouldReadOnlyOutlineOfUprightLetters(string direction, bool isBold, bool isItalic, bool isCompact, bool expected)
    {
        // Arrange
        var text = CreateText(isCompact ? CompactFont.Value : IpaExGothic.Value, "A", direction, isBold, isItalic);

        // Act
        var result = text.FitsInk(new TextBox(-1000d, -1000d, 1000d, 1000d));

        // Assert
        Assert.Equal(expected, result);
    }

    //--------------------------------------------------------------------------------
    // HasHiddenInk
    //--------------------------------------------------------------------------------

    // The ink may be hidden by five dots, and the ink of the first letter is (10.4, -78.9)-(89.1, 3.3)
    [Theory]
    [InlineData("あ", nameof(TextDirection.Horizontal), 15d, -74d, 85d, -1d, false)]
    [InlineData("あ", nameof(TextDirection.Horizontal), 16d, -74d, 85d, -1d, true)]
    [InlineData("あ", nameof(TextDirection.Horizontal), 15d, -73d, 85d, -1d, true)]
    [InlineData("あ", nameof(TextDirection.Horizontal), 15d, -74d, 84d, -1d, true)]
    [InlineData("あ", nameof(TextDirection.Horizontal), 15d, -74d, 85d, -2d, true)]
    [InlineData("いあ", nameof(TextDirection.Horizontal), 0d, -100d, 185d, 100d, false)]
    [InlineData("いあ", nameof(TextDirection.Horizontal), 0d, -100d, 184d, 100d, true)]
    [InlineData("あ", nameof(TextDirection.Up), -74d, -85d, -1d, -15d, false)]
    [InlineData("あ", nameof(TextDirection.Up), -73d, -85d, -1d, -15d, true)]
    [InlineData("あ", nameof(TextDirection.Up), -74d, -84d, -1d, -15d, true)]
    [InlineData("あ", nameof(TextDirection.Up), -74d, -85d, -2d, -15d, true)]
    [InlineData("あ", nameof(TextDirection.Up), -74d, -85d, -1d, -16d, true)]
    [InlineData("いあ", nameof(TextDirection.Up), -100d, -185d, 100d, 0d, false)]
    [InlineData("いあ", nameof(TextDirection.Up), -100d, -184d, 100d, 0d, true)]
    [InlineData("あ", nameof(TextDirection.Down), 1d, 15d, 74d, 85d, false)]
    [InlineData("あ", nameof(TextDirection.Down), 2d, 15d, 74d, 85d, true)]
    [InlineData("あ", nameof(TextDirection.Down), 1d, 16d, 74d, 85d, true)]
    [InlineData("あ", nameof(TextDirection.Down), 1d, 15d, 73d, 85d, true)]
    [InlineData("あ", nameof(TextDirection.Down), 1d, 15d, 74d, 84d, true)]
    [InlineData("（", nameof(TextDirection.Stacked), 10d, -18d, 90d, 0d, false)]
    [InlineData("（", nameof(TextDirection.Stacked), 10d, -17d, 90d, 0d, true)]
    [InlineData("(", nameof(TextDirection.Stacked), -14d, 12d, 72d, 26d, false)]
    [InlineData("(", nameof(TextDirection.Stacked), -14d, 12d, 71d, 26d, true)]
    public void HasHiddenInkShouldFollowOutline(string value, string direction, double left, double top, double right, double bottom, bool expected)
    {
        // Arrange
        var text = CreateText(IpaExGothic.Value, value, direction);

        // Act
        var result = text.HasHiddenInk(new TextBox(left, top, right, bottom));

        // Assert
        Assert.Equal(expected, result);
    }

    // The ink of the second letter ends at 189.1
    [Theory]
    [InlineData(0d, 185d, false)]
    [InlineData(0d, 184d, true)]
    [InlineData(50d, 235d, false)]
    [InlineData(50d, 234d, true)]
    public void HasHiddenInkShouldFollowGapOfLetters(double gap, double right, bool expected)
    {
        // Arrange
        var text = CreateText(IpaExGothic.Value, "ああ", nameof(TextDirection.Horizontal), gap: gap);

        // Act
        var result = text.HasHiddenInk(new TextBox(0d, -100d, right, 100d));

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData(" ", false)]
    [InlineData("\t", false)]
    [InlineData("A", true)]
    public void HasHiddenInkShouldIgnoreCharacterWithoutOutline(string value, bool expected)
    {
        // Arrange
        var text = CreateText(IpaExGothic.Value, value, nameof(TextDirection.Horizontal));
        var compactText = CreateText(CompactFont.Value, value, nameof(TextDirection.Horizontal));

        // Act
        var result = text.HasHiddenInk(default);
        var compactResult = compactText.HasHiddenInk(default);

        // Assert
        Assert.Equal((expected, expected), (result, compactResult));
    }

    // The ink of a compact font is not read, and is assumed to be 5 dots inside the letter
    [Theory]
    [InlineData(9d, -79d, -9d, 3d, false)]
    [InlineData(11d, -79d, -9d, 3d, true)]
    [InlineData(9d, -77d, -9d, 3d, true)]
    [InlineData(9d, -79d, -11d, 3d, true)]
    [InlineData(9d, -79d, -9d, 1d, true)]
    public void HasHiddenInkShouldEstimateInkOfCompactFont(double left, double top, double rightMargin, double bottom, bool expected)
    {
        // Arrange
        var text = CreateText(CompactFont.Value, "A", nameof(TextDirection.Horizontal));

        // Act
        var result = text.HasHiddenInk(new TextBox(left, top, text.GetBounds().Right + rightMargin, bottom));

        // Assert
        Assert.Equal(expected, result);
    }

    private CellText CreateText(TrueTypeFont face, string text, string direction, bool isBold = false, bool isItalic = false, double x = 0d, double gap = 0d, TextBox? rule = null)
    {
        var font = new CellFont(new ReportFont(), new PdfFont(face, PrintUnits.ToPoint(PixelSize), isBold, isItalic), null, PrintUnits.FullScalePercent);
        var start = runs.Count;
        var ruleStart = rules.Count;
        runs.Add(new CellTextRun(0, text.Length, x, 0d, font.Measure(text).Width + (gap * (text.Length - 1))));
        if (rule is { } value)
        {
            rules.Add(value);
        }

        return new CellText(font, text, Enum.Parse<TextDirection>(direction), runs.GetRange(start), rules.GetRange(ruleStart));
    }
}
