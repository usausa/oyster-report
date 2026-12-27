namespace OysterReport.Tests.Internal;

using System.Buffers.Binary;

using OysterReport.Internal.Pdf;

public sealed class CellFontTests
{
    private const int GlyphCount = 12239;

    //--------------------------------------------------------------------------------
    // Width
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(91, false, "あ=91 s=42 1=57 90=91")]
    [InlineData(92, false, "あ=70 s=40 1=40 90=92")]
    [InlineData(92, true, "あ=71 s=41 1=41 90=93")]
    [InlineData(93, false, "あ=80 s=40 1=40 90=93")]
    [InlineData(94, false, "あ=94 s=43 1=59 90=94")]
    public void WidthShouldFollowDeviceMetrics(int pixelSize, bool isBold, string expected)
    {
        // Arrange
        var data = TestHelper.AddFontTables(ReadFont(), ("hdmx", CreateDeviceWidths((92, 70), (93, 80))));

        // Act
        var result = MeasureWidths(data, pixelSize, isBold);

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData(0x03, 0)]
    [InlineData(0x0F, 9)]
    public void WidthShouldFollowDeviceMetricsOfLinearFont(byte flags, byte proportion)
    {
        // Arrange
        var data = TestHelper.AddFontTables(ReadFont(), ("hdmx", CreateDeviceWidths((92, 70))));
        TestHelper.FindFontTable(data, "head")[17] = flags;
        TestHelper.FindFontTable(data, "OS/2")[35] = proportion;

        // Act
        var result = MeasureWidths(data, 92, false);

        // Assert
        Assert.Equal("あ=70 s=40 1=40 90=92", result);
    }

    [Theory]
    [InlineData(false, 65)]
    [InlineData(true, 68)]
    public void WidthShouldIgnoreDeviceMetricsOfOtherWeight(bool isBold, int expected)
    {
        // Arrange
        var font = File.ReadAllBytes(TestHelper.VariableFontPath);
        int glyphCount = BinaryPrimitives.ReadUInt16BigEndian(TestHelper.FindFontTable(font, "maxp")[4..]);
        var widths = Enumerable.Repeat((byte)70, 12 + glyphCount).ToArray();
        new byte[] { 0, 0, 0, 1, 0, 0, 0, (byte)(glyphCount + 2), 100 }.CopyTo(widths, 0);
        var face = TrueTypeFont.Load(TestHelper.AddFontTables(font, ("hdmx", widths))).SelectWeight(isBold);

        // Act
        var result = new CellFont(new ReportFont(), new PdfFont(face, PrintUnits.ToPoint(100), false, false), null, PrintUnits.FullScalePercent).MeasureCharacter('A');

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData(2, 1, 0x01, 92, "あ=92 s=43 1=58 90=92")]
    [InlineData(3, 1, 0x00, 91, "あ=91 s=42 1=57 90=91")]
    [InlineData(4, 1, 0xFF, 91, "あ=91 s=42 1=57 90=91")]
    [InlineData(4, 4, 0x00, 91, "あ=91 s=42 1=57 90=91")]
    [InlineData(6, 1, 0x00, 91, "あ=91 s=42 1=57 90=91")]
    public void WidthShouldIgnoreBrokenDeviceMetrics(int offset, int length, byte value, int pixelSize, string expected)
    {
        // Arrange
        var data = TestHelper.AddFontTables(ReadFont(), ("hdmx", CreateDeviceWidths((91, 70))));
        TestHelper.FindFontTable(data, "hdmx").Slice(offset, length).Fill(value);

        // Act
        var result = MeasureWidths(data, pixelSize, false);

        // Assert
        Assert.Equal(expected, result);
    }

    [Fact]
    public void WidthShouldIgnoreShortDeviceMetrics()
    {
        // Arrange
        var data = TestHelper.AddFontTables(ReadFont(), ("hdmx", CreateDeviceWidths((91, 70))[..7]));

        // Act
        var result = MeasureWidths(data, 91, false);

        // Assert
        Assert.Equal("あ=91 s=42 1=57 90=91", result);
    }

    [Theory]
    [InlineData(0x03, 0, false, "あ=92 s=42 1=58 90=92")]
    [InlineData(0x0B, 0, true, "あ=93 s=43 1=59 90=93")]
    [InlineData(0x04, 0, false, "あ=92 s=43 1=58 90=92")]
    [InlineData(0x10, 0, true, "あ=92 s=43 1=58 90=93")]
    [InlineData(0x1F, 9, false, "あ=92 s=42 1=58 90=92")]
    [InlineData(0x1F, 9, true, "あ=93 s=43 1=59 90=93")]
    public void WidthShouldBeLinearUnlessFontIsInstructed(byte flags, byte proportion, bool isBold, string expected)
    {
        // Arrange: the width of "s" is 42.495 dots
        var data = ReadFont();
        TestHelper.FindFontTable(data, "head")[17] = flags;
        TestHelper.FindFontTable(data, "OS/2")[35] = proportion;

        // Act
        var result = MeasureWidths(data, 92, isBold);

        // Assert
        Assert.Equal(expected, result);
    }

    [Fact]
    public void WidthOfSimulatedBoldShouldNotShrinkInOtherWeight()
    {
        // Arrange: the width of the letter is 65 dots
        var data = File.ReadAllBytes(TestHelper.VariableFontPath);
        TestHelper.FindFontTable(data, "head")[17] = 0x0F;
        var face = TrueTypeFont.Load(data).SelectWeight(false);

        // Act
        var result = new CellFont(new ReportFont(), new PdfFont(face, PrintUnits.ToPoint(100), true, false), null, PrintUnits.FullScalePercent).MeasureCharacter('A');

        // Assert
        Assert.Equal(66, result);
    }

    [Theory]
    [InlineData(50, "あ=51")]
    [InlineData(51, "あ=51")]
    [InlineData(100, "あ=100")]
    [InlineData(101, "あ=100")]
    [InlineData(151, "あ=149")]
    [InlineData(600, "あ=590")]
    public void WidthOfSimulatedBoldShouldShrink(int pixelSize, string expected)
    {
        // Act
        var result = MeasureWidths(ReadFont(), pixelSize, true);

        // Assert
        Assert.StartsWith(expected + " ", result, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(91, false, "あ=91 s=42 1=57 90=91")]
    [InlineData(91, true, "あ=91 s=43 1=58 90=92")]
    [InlineData(92, false, "あ=92 s=42 1=58 90=92")]
    [InlineData(92, true, "あ=93 s=43 1=59 90=93")]
    public void WidthShouldBeLinearFromThreshold(int pixelSize, bool isBold, string expected)
    {
        // Arrange
        var data = TestHelper.AddFontTables(ReadFont(), ("LTSH", CreateLinearThresholds(92)));

        // Act
        var result = MeasureWidths(data, pixelSize, isBold);

        // Assert
        Assert.Equal(expected, result);
    }

    [Fact]
    public void WidthShouldIgnoreShortThresholds()
    {
        // Arrange
        var data = TestHelper.AddFontTables(ReadFont(), ("LTSH", CreateLinearThresholds(1)[..^1]));

        // Act
        var result = MeasureWidths(data, 92, true);

        // Assert
        Assert.StartsWith("あ=92 ", result, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(0x0F, 1007, 0)]
    [InlineData(0x0F, 1008, 1)]
    [InlineData(0x03, 1023, 0)]
    [InlineData(0x03, 1024, 1)]
    public void WidthShouldBeRoundedInTwoSteps(byte flags, int advance, int expected)
    {
        // Arrange: the size is one dot
        var data = ReadFont();
        var glyphId = TrueTypeFont.Load(data).GetGlyphId('s');
        BinaryPrimitives.WriteUInt16BigEndian(TestHelper.FindFontTable(data, "hmtx")[(glyphId * 4)..], (ushort)advance);
        TestHelper.FindFontTable(data, "head")[17] = flags;

        // Act
        var result = CreateFont(data, 1, false).MeasureCharacter('s');

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData('0')]
    [InlineData('7')]
    [InlineData('9')]
    public void DigitWidthShouldBeWidthOfWidestDigit(char digit)
    {
        // Arrange
        var data = TestHelper.AddFontTables(ReadFont(), ("hdmx", CreateDeviceWidths((92, 70))));
        TestHelper.FindFontTable(data, "hdmx")[10 + TrueTypeFont.Load(data).GetGlyphId(digit)] = 45;

        // Act
        var result = CreateFont(data, 92, false).DigitWidth;

        // Assert
        Assert.Equal(45, result);
    }

    [Fact]
    public void DigitWidthShouldNotBeZero()
    {
        // Arrange
        var data = TestHelper.AddFontTables(ReadFont(), ("hdmx", CreateDeviceWidths((92, 70))));
        TestHelper.FindFontTable(data, "hdmx")[10..].Clear();

        // Act
        var result = CreateFont(data, 92, false).DigitWidth;

        // Assert
        Assert.Equal(1, result);
    }

    private static byte[] ReadFont() => File.ReadAllBytes(TestHelper.IpaExGothicFontPath);

    private static CellFont CreateFont(byte[] data, int pixelSize, bool isBold) =>
        new(new ReportFont(), new PdfFont(TrueTypeFont.Load(data), PrintUnits.ToPoint(pixelSize), isBold, false), null, PrintUnits.FullScalePercent);

    private static string MeasureWidths(byte[] data, int pixelSize, bool isBold)
    {
        var font = CreateFont(data, pixelSize, isBold);
        Assert.Equal(font.MeasureCharacter('あ') + font.MeasureCharacter('s'), font.Measure("あs").Width);
        Assert.Equal(font.MeasureCharacter('あ') + font.MeasureCharacter('s'), font.MeasureLine("あs", 9999, out _).Width);
        return $"あ={font.MeasureCharacter('あ')} s={font.MeasureCharacter('s')} 1={font.MeasureCharacter('1')} 90={font.MeasureRotatedCharacter('あ')}";
    }

    private static byte[] CreateDeviceWidths(params (int PixelSize, int FullWidth)[] widths)
    {
        var fullWidthGlyphId = TrueTypeFont.Load(ReadFont()).GetGlyphId('あ');
        var recordSize = (GlyphCount + 2 + 3) / 4 * 4;
        var table = new byte[8 + (widths.Length * recordSize)];
        BinaryPrimitives.WriteUInt16BigEndian(table.AsSpan(2), (ushort)widths.Length);
        BinaryPrimitives.WriteUInt32BigEndian(table.AsSpan(4), (uint)recordSize);
        for (var i = 0; i < widths.Length; i++)
        {
            var record = table.AsSpan(8 + (i * recordSize), recordSize);
            record.Fill(40);
            record[0] = (byte)widths[i].PixelSize;
            record[2 + fullWidthGlyphId] = (byte)widths[i].FullWidth;
        }

        return table;
    }

    private static byte[] CreateLinearThresholds(byte pixelSize)
    {
        var face = TrueTypeFont.Load(ReadFont());
        var table = new byte[4 + GlyphCount];
        BinaryPrimitives.WriteUInt16BigEndian(table.AsSpan(2), GlyphCount);
        table.AsSpan(4).Fill(200);
        foreach (var ch in "あs1")
        {
            table[4 + face.GetGlyphId(ch)] = pixelSize;
        }

        return table;
    }
}
