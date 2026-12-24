namespace OysterReport.Tests.Internal;

using OysterReport.Internal.Pdf;

public sealed class CellTextTests
{
    private const int PixelSize = 100;

    private static readonly Lazy<TrueTypeFont> IpaExGothic = new(static () => TrueTypeFont.Load(File.ReadAllBytes(TestHelper.IpaExGothicFontPath)));

    private static readonly Lazy<TrueTypeFont> CompactFont = new(static () => TrueTypeFont.Load(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Assets", "OysterTestCompactFont.otf"))));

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

    private static CellText CreateText(TrueTypeFont face, string text, string direction, bool isItalic = false)
    {
        var font = new CellFont(new ReportFont(), new PdfFont(face, PrintUnits.ToPoint(PixelSize), false, isItalic), null, PrintUnits.FullScalePercent);
        return new CellText(font, text, Enum.Parse<TextDirection>(direction), [new CellTextRun(0, text.Length, 0d, 0d, font.Measure(text).Width)]);
    }
}
