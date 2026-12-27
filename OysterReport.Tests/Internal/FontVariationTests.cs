namespace OysterReport.Tests.Internal;

using System.Buffers.Binary;

using OysterReport.Internal.Pdf;

public sealed class FontVariationTests
{
    private static readonly Lazy<byte[]> VariableFont = new(static () => File.ReadAllBytes(TestHelper.VariableFontPath));

    //--------------------------------------------------------------------------------
    // Weight
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(false, "OysterTestVariable-Regular")]
    [InlineData(true, "OysterTestVariable-Bold")]
    public void SelectWeightShouldReturnFontOfWeight(bool isBold, string expected)
    {
        // Arrange
        var font = TrueTypeFont.Load(VariableFont.Value);

        // Act
        var selected = font.SelectWeight(isBold);

        // Assert
        Assert.Equal(expected, selected.PostScriptName);
        Assert.Same(selected, font.SelectWeight(isBold));
        Assert.Same(selected, selected.SelectWeight(!isBold));
    }

    [Theory]
    [InlineData("fvar")]
    [InlineData("HVAR")]
    public void SelectWeightShouldReturnSameFontWithoutVariation(string tag)
    {
        // Arrange
        var font = TrueTypeFont.Load(RemoveTable(tag));

        // Act / Assert
        Assert.Same(font, font.SelectWeight(false));
        Assert.Same(font, font.SelectWeight(true));
    }

    [Fact]
    public void SelectWeightShouldReturnSameFontForStandardWeight()
    {
        // Arrange
        var font = TrueTypeFont.Load(SetWeights(100, 400, 900));

        // Act / Assert
        Assert.Same(font, font.SelectWeight(false));
        Assert.NotSame(font, font.SelectWeight(true));
    }

    [Theory]
    [InlineData(100, 900, 400, 700)]
    [InlineData(500, 600, 500, 600)]
    [InlineData(100, 300, 300, 300)]
    public void TryReadWeightsShouldLimitWeightsToRange(int minimum, int maximum, int regular, int bold)
    {
        // Act
        var result = FontVariation.TryReadWeights(TestHelper.FindFontTable(SetWeights(minimum, minimum, maximum), "fvar"), out var regularWeight, out var boldWeight);

        // Assert
        Assert.True(result);
        Assert.Equal((regular, bold), (regularWeight, boldWeight));
    }

    [Fact]
    public void TryReadWeightsShouldFailWithoutAxisOfWeight()
    {
        // Arrange
        var data = VariableFont.Value.ToArray();
        var table = TestHelper.FindFontTable(data, "fvar");
        "wdth"u8.CopyTo(table[16..]);

        // Act / Assert
        Assert.False(FontVariation.TryReadWeights(table, out _, out _));
        Assert.Equal("A600 B620 C700 D600 250", GetWidths(data, true));
    }

    //--------------------------------------------------------------------------------
    // Width
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(false, "A645 B674 C754 D600 250")]
    [InlineData(true, "A680 B716 C796 D600 250")]
    public void SelectWeightShouldChangeWidths(bool isBold, string expected)
    {
        Assert.Equal(expected, GetWidths(VariableFont.Value, isBold));
    }

    [Theory]
    [InlineData(100, 100, 600, "A700 B740 C820 D600 250")]
    [InlineData(100, 900, 900, "A600 B620 C700 D600 250")]
    [InlineData(800, 800, 900, "A600 B620 C700 D600 250")]
    public void SelectWeightShouldLimitWeightToRange(int minimum, int standard, int maximum, string expected)
    {
        Assert.Equal(expected, GetWidths(SetWeights(minimum, standard, maximum), true));
    }

    [Fact]
    public void SelectWeightShouldChangeWidthsBelowStandardWeight()
    {
        // Arrange: the first range of the widths is between the minimum weight and the standard weight
        var data = SetWeights(100, 900, 900);
        TestHelper.FindFontTable(data, "HVAR").Slice(36, 6).Clear();
        BinaryPrimitives.WriteInt16BigEndian(TestHelper.FindFontTable(data, "HVAR")[36..], -16384);
        BinaryPrimitives.WriteInt16BigEndian(TestHelper.FindFontTable(data, "HVAR")[38..], -16384);

        // Act / Assert
        Assert.Equal("A663 B695 C775 D600 250", GetWidths(data, false));
    }

    [Fact]
    public void SelectWeightShouldUseLinearScaleWithoutMap()
    {
        Assert.Equal("A638 B665 C745 D600 250", GetWidths(RemoveTable("avar"), false));
    }

    // A delta of a byte is negative, and the parts of an entry of the map are one bit for the row and the others for the group
    [Theory]
    [InlineData(63, 0x9C, "A680 B694 C796 D600 250")]
    [InlineData(71, 0x00, "A680 B716 C700 D600 250")]
    public void SelectWeightShouldReadTableOfWidths(int offset, byte value, string expected)
    {
        // Arrange
        var data = VariableFont.Value.ToArray();
        TestHelper.FindFontTable(data, "HVAR")[offset] = value;

        // Act / Assert
        Assert.Equal(expected, GetWidths(data, true));
    }

    [Fact]
    public void SelectWeightShouldUseGlyphNumberWithoutWidthMap()
    {
        // Arrange: the offset to the map of the widths
        var data = VariableFont.Value.ToArray();
        TestHelper.FindFontTable(data, "HVAR").Slice(8, 4).Clear();

        // Act / Assert
        Assert.Equal("A696 B716 C700 D600 250", GetWidths(data, true));
    }

    //--------------------------------------------------------------------------------
    // Glyph
    //--------------------------------------------------------------------------------

    // A has points without deltas, C has two ranges of weights and control points, and D has no deltas and repeated flags
    [Theory]
    [InlineData(false, 'A', "82 [82,0 527,736] 82,0 82,700 305,700 527,736 527,0")]
    [InlineData(true, 'A', "68 [68,0 548,764] 68,0 68,700 308,700 548,764 548,0")]
    [InlineData(false, 'C', "36 [36,0 799,927] 46,0 36,609 355,927~ 799,609 799,0 223,111 513,111 368,402")]
    [InlineData(true, 'C', "40 [40,0 900,934] 56,0 40,602 358,934~ 900,602 900,0 212,106 496,106 354,390")]
    [InlineData(false, 'D', "0 [0,-100 600,500] 0,-100 100,100 200,300 300,500 600,-100")]
    [InlineData(true, 'D', "0 [0,-100 600,500] 0,-100 100,100 200,300 300,500 600,-100")]
    public void SelectWeightShouldMovePointsOfGlyph(bool isBold, char value, string expected)
    {
        // Arrange
        var font = TrueTypeFont.Load(VariableFont.Value).SelectWeight(isBold);

        // Act
        var glyph = font.GetGlyphData(font.GetGlyphId(value));

        // Assert
        var outline = GlyphOutline.ReadContours(glyph);
        var flags = glyph.Slice(12 + (TrueTypeFont.S16(glyph, 0) * 2), outline.Points.Length).ToArray();
        Assert.Equal(expected, $"{GetBounds(font, value)} {String.Join(' ', outline.Points.Zip(flags, static (x, y) => $"{x.X},{x.Y}{((y & 1) != 0 ? String.Empty : "~")}"))}");
    }

    [Theory]
    [InlineData(false, "27 [27,3 637,741] FFFF001B0003027D02E5-00230001006E0005-000B0001FFF200032000")]
    [InlineData(true, "10 [10,2 728,766] FFFF000A000202D802FE-0023000100B40002-000B0001FFE800142000")]
    public void SelectWeightShouldMovePartsOfComposite(bool isBold, string expected)
    {
        // Arrange
        var font = TrueTypeFont.Load(VariableFont.Value).SelectWeight(isBold);

        // Act: the header and two parts
        var glyph = font.GetGlyphData(font.GetGlyphId('B'));

        // Assert
        Assert.Equal(expected, $"{GetBounds(font, 'B')} {Convert.ToHexString(glyph[..10])}-{Convert.ToHexString(glyph[10..18])}-{Convert.ToHexString(glyph[18..])}");
    }

    [Fact]
    public void SelectWeightShouldNotUseRangeBelowWeight()
    {
        // Arrange: the maximum weight is out of the first range of "C"
        var font = TrueTypeFont.Load(SetWeights(100, 100, 600)).SelectWeight(true);

        // Act
        var outline = GlyphOutline.ReadContours(font.GetGlyphData(font.GetGlyphId('C')));

        // Assert
        Assert.Equal("60,0 40,600 360,940 960,600 960,0 210,105 490,105 350,385", String.Join(' ', outline.Points.Select(static x => $"{x.X},{x.Y}")));
    }

    [Fact]
    public void SelectWeightShouldKeepGlyphWithoutOutline()
    {
        // Arrange
        var font = TrueTypeFont.Load(VariableFont.Value).SelectWeight(true);

        // Act / Assert
        Assert.True(font.GetGlyphData(font.GetGlyphId(' ')).IsEmpty);
        Assert.Equal(0, font.GetLeftSideBearing(font.GetGlyphId(' ')));
    }

    [Fact]
    public void SelectWeightShouldKeepGlyphsWithoutDeltas()
    {
        // Arrange
        var font = TrueTypeFont.Load(RemoveTable("gvar"));

        // Act
        var outline = GlyphOutline.ReadContours(font.SelectWeight(true).GetGlyphData(font.GetGlyphId('A')));

        // Assert
        Assert.Equal(GlyphOutline.ReadContours(font.GetGlyphData(font.GetGlyphId('A'))).Points, outline.Points);
    }

    //--------------------------------------------------------------------------------
    // Broken font
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("fvar", 4)]
    [InlineData("avar", 8)]
    [InlineData("HVAR", 4)]
    [InlineData("HVAR", 8)]
    public void SelectWeightShouldRejectBrokenTable(string tag, int offset)
    {
        // Arrange
        var data = VariableFont.Value.ToArray();
        TestHelper.FindFontTable(data, tag).Slice(offset, 2).Fill(0x7F);
        var font = TrueTypeFont.Load(data);

        // Act
        var ex = Assert.Throws<InvalidDataException>(() => font.SelectWeight(true));

        // Assert
        Assert.Equal("Invalid font data. name=[OysterTestVariable-Thin]", ex.Message);
    }

    [Theory]
    [InlineData(8)]
    [InlineData(16)]
    [InlineData(36)]
    public void SelectWeightShouldRejectBrokenDeltas(int offset)
    {
        // Arrange: the offsets to the shared ranges and the glyphs, and the ranges and the number of points of "A"
        var data = VariableFont.Value.ToArray();
        TestHelper.FindFontTable(data, "gvar").Slice(offset, 2).Fill(0x7F);
        var font = TrueTypeFont.Load(data).SelectWeight(true);

        // Act
        var ex = Assert.Throws<InvalidDataException>(() => _ = font.GetGlyphData(font.GetGlyphId('A')).Length);

        // Assert
        Assert.Equal("Invalid font data. name=[OysterTestVariable-Thin]", ex.Message);
    }

    [Fact]
    public void SelectWeightShouldRejectCompositeOfItself()
    {
        // Arrange: the first part of "B" is "B"
        var data = VariableFont.Value.ToArray();
        var glyphId = TrueTypeFont.Load(data).GetGlyphId('B');
        var location = (int)TrueTypeFont.U32(TestHelper.FindFontTable(data, "loca"), glyphId * 4);
        BinaryPrimitives.WriteUInt16BigEndian(TestHelper.FindFontTable(data, "glyf")[(location + 12)..], glyphId);
        var font = TrueTypeFont.Load(data).SelectWeight(true);

        // Act
        var ex = Assert.Throws<InvalidDataException>(() => _ = font.GetGlyphData(glyphId).Length);

        // Assert
        Assert.Equal($"Corrupted font data. glyph=[{glyphId}]", ex.Message);
    }

    //--------------------------------------------------------------------------------
    // Subset
    //--------------------------------------------------------------------------------

    [Fact]
    public void TrueTypeSubsetShouldContainGlyphsOfWeight()
    {
        // Arrange
        var font = TrueTypeFont.Load(VariableFont.Value).SelectWeight(true);
        var subset = new TrueTypeSubset(font);
        var glyphId = subset.IncludeGlyph(font.GetGlyphId('A'));
        var compositeId = subset.IncludeGlyph(font.GetGlyphId('B'));

        // Act
        var result = TrueTypeFont.Load(subset.Encode());

        // Assert
        Assert.Equal(font.GetGlyphData(font.GetGlyphId('A')).ToArray(), result.GetGlyphData(glyphId)[..font.GetGlyphData(font.GetGlyphId('A')).Length].ToArray());
        Assert.Equal((680, 68), (result.GetAdvanceWidth(glyphId), result.GetLeftSideBearing(glyphId)));
        Assert.Equal((716, 10), (result.GetAdvanceWidth(compositeId), result.GetLeftSideBearing(compositeId)));
    }

    [Theory]
    [InlineData("cvt ")]
    [InlineData("prep")]
    [InlineData("fpgm")]
    public void TrueTypeSubsetShouldNotContainInstructionsOfWeight(string tag)
    {
        // Arrange
        var font = TrueTypeFont.Load(VariableFont.Value);

        // Act
        var original = new TrueTypeSubset(font).Encode();
        var bold = new TrueTypeSubset(font.SelectWeight(true)).Encode();

        // Assert
        Assert.False(TrueTypeFont.Load(original).GetTable(tag).IsEmpty);
        Assert.True(TrueTypeFont.Load(bold).GetTable(tag).IsEmpty);
    }

    //--------------------------------------------------------------------------------
    // Catalog
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(900, false, false, "A645 B674 C754 D600 250")]
    [InlineData(900, true, false, "A680 B716 C796 D600 250")]
    [InlineData(599, false, false, "A668 B702 C782 D600 250")]
    [InlineData(599, true, true, "A668 B702 C782 D600 250")]
    [InlineData(600, true, false, "A700 B740 C820 D600 250")]
    public void SystemFontCatalogShouldContainWeightsOfVariableFont(int maximum, bool isBold, bool isSimulated, string expected)
    {
        // Act
        var (widths, simulateBold) = ResolveFace(SetWeights(100, 100, maximum), isBold);

        // Assert
        Assert.Equal(expected, widths);
        Assert.Equal(isSimulated, simulateBold);
    }

    [Fact]
    public void SystemFontCatalogShouldSimulateBoldOfFontWithoutDeltas()
    {
        // Act
        var (_, simulateBold) = ResolveFace(RemoveTable("gvar"), true);

        // Assert
        Assert.True(simulateBold);
    }

    private static (string Widths, bool SimulateBold) ResolveFace(byte[] font, bool isBold)
    {
        var directory = Directory.CreateTempSubdirectory("oyster-fonts-");
        try
        {
            File.WriteAllBytes(Path.Combine(directory.FullName, "variable.ttf"), font);
            var catalog = new SystemFontCatalog([directory.FullName]);
            Assert.True(catalog.TryResolve("Oyster Test Variable", isBold, false, out var face, out var simulateBold, out _));
            return (GetWidths(SystemFontCatalog.LoadMetrics(face)), simulateBold);
        }
        finally
        {
            directory.Delete(true);
        }
    }

    //--------------------------------------------------------------------------------
    // Helper
    //--------------------------------------------------------------------------------

    private static string GetWidths(byte[] data, bool isBold) => GetWidths(TrueTypeFont.Load(data).SelectWeight(isBold));

    private static string GetWidths(TrueTypeFont font) =>
        String.Join(' ', "ABCD ".Select(x => $"{x}{font.GetAdvanceWidth(font.GetGlyphId(x))}".Trim()));

    private static string GetBounds(TrueTypeFont font, char value)
    {
        var glyph = font.GetGlyphData(font.GetGlyphId(value));
        return $"{font.GetLeftSideBearing(font.GetGlyphId(value))} [{TrueTypeFont.S16(glyph, 2)},{TrueTypeFont.S16(glyph, 4)} {TrueTypeFont.S16(glyph, 6)},{TrueTypeFont.S16(glyph, 8)}]";
    }

    private static byte[] RemoveTable(string tag)
    {
        var data = VariableFont.Value.ToArray();
        data[12 + data.AsSpan(12).IndexOf(Encoding.ASCII.GetBytes(tag))] = (byte)'x';
        return data;
    }

    private static byte[] SetWeights(int minimum, int standard, int maximum)
    {
        var data = VariableFont.Value.ToArray();
        var axis = TestHelper.FindFontTable(data, "fvar")[16..];
        BinaryPrimitives.WriteInt32BigEndian(axis[4..], minimum << 16);
        BinaryPrimitives.WriteInt32BigEndian(axis[8..], standard << 16);
        BinaryPrimitives.WriteInt32BigEndian(axis[12..], maximum << 16);
        return data;
    }
}
