// ReSharper disable UseUtf8StringLiteral
namespace OysterReport.Tests;

using System.Buffers.Binary;
using System.IO.Compression;

using OysterReport.Internal.Pdf;

using SkiaSharp;

using UglyToad.PdfPig;

public sealed class PdfInfrastructureTests
{
    private static readonly Lazy<byte[]> IpaExGothic = new(static () => File.ReadAllBytes(TestHelper.IpaExGothicFontPath));

    private static readonly Dictionary<string, byte[]> CharStringOperators = new(StringComparer.Ordinal)
    {
        ["vmoveto"] = [4],
        ["rlineto"] = [5],
        ["hlineto"] = [6],
        ["vlineto"] = [7],
        ["rrcurveto"] = [8],
        ["return"] = [11],
        ["endchar"] = [14],
        ["hstemhm"] = [18],
        ["hintmask"] = [19],
        ["rmoveto"] = [21],
        ["hmoveto"] = [22],
        ["rcurveline"] = [24],
        ["rlinecurve"] = [25],
        ["vvcurveto"] = [26],
        ["hhcurveto"] = [27],
        ["callgsubr"] = [29],
        ["vhcurveto"] = [30],
        ["hvcurveto"] = [31],
        ["add"] = [12, 10],
        ["hflex"] = [12, 34],
        ["flex"] = [12, 35],
        ["hflex1"] = [12, 36],
        ["flex1"] = [12, 37]
    };

    //--------------------------------------------------------------------------------
    // TrueType
    //--------------------------------------------------------------------------------

    [Fact]
    public void TrueTypeFontShouldLoadMetrics()
    {
        // Act
        var font = TrueTypeFont.Load(IpaExGothic.Value);

        // Assert
        Assert.False(font.IsCompactFont);
        Assert.Equal(2048, font.UnitsPerEm);
        Assert.NotEqual(0, font.GetGlyphId('日'));
    }

    [Fact]
    public void TrueTypeFontShouldSelectFaceFromCollection()
    {
        // Arrange
        var ttc = BuildCollection(IpaExGothic.Value, 2);
        var standalone = TrueTypeFont.Load(IpaExGothic.Value);

        // Act
        var face = TrueTypeFont.Load(ttc, 1);

        // Assert
        Assert.Equal(standalone.GetGlyphId('本'), face.GetGlyphId('本'));
        Assert.Equal(standalone.GetAdvanceWidth(standalone.GetGlyphId('本')), face.GetAdvanceWidth(face.GetGlyphId('本')));
    }

    [Fact]
    public void TrueTypeFontShouldNotFindFaceInBrokenCollection()
    {
        // Arrange: the offset of the first face is outside the file
        var ttc = BuildCollection(IpaExGothic.Value, 2);
        var index = TrueTypeFont.FindFaceIndex(ttc, "IPAexGothic");
        BinaryPrimitives.WriteInt32BigEndian(ttc.AsSpan(12), Int32.MaxValue);

        // Act
        var brokenIndex = TrueTypeFont.FindFaceIndex(ttc, "IPAexGothic");

        // Assert
        Assert.Equal(0, index);
        Assert.Null(brokenIndex);
    }

    [Fact]
    public void TrueTypeFontShouldThrowWhenFaceIndexIsOutOfRange()
    {
        // Arrange
        var ttc = BuildCollection(IpaExGothic.Value, 1);

        // Act / Assert
        Assert.Throws<InvalidDataException>(() => TrueTypeFont.Load(ttc, 1));
    }

    [Theory]
    [InlineData('。', true)]
    [InlineData('ー', true)]
    [InlineData('「', true)]
    [InlineData('ぁ', true)]
    [InlineData('あ', false)]
    [InlineData('→', true)]
    [InlineData('A', false)]
    [InlineData('：', false)]
    public void TrueTypeFontShouldSelectVerticalForm(char value, bool expected)
    {
        // Arrange
        var font = TrueTypeFont.Load(IpaExGothic.Value);

        // Act
        var result = font.GetVerticalGlyphId(value);

        // Assert
        Assert.NotEqual(0, result);
        Assert.Equal(expected, result != font.GetGlyphId(value));
    }

    [Theory]
    [InlineData("vert", new[] { 1, 0, 1, 8, 1, 6, 10, 1, 3, 36, 400, 401 }, "36 410 411")]
    [InlineData("vert", new[] { 1, 0, 1, 8, 2, 10, 2, 500, 600, 2, 1, 400, 401, 0 }, "36 500 600")]
    [InlineData("vert", new[] { 7, 0, 1, 8, 1, 1, 0, 8, 1, 6, 10, 1, 1, 401 }, "36 400 411")]
    [InlineData("vert", new[] { 1, 0, 2, 10, 22, 1, 6, 10, 1, 1, 400, 1, 6, 20, 1, 2, 400, 401 }, "36 410 421")]
    [InlineData("vert", new[] { 1, 0, 2, 10, 60000, 1, 6, 10, 1, 1, 400 }, "36 400 401")]
    [InlineData("vert", new[] { 1, 0, 1, 8, 1, 6, 12000, 1, 1, 400 }, "36 400 401")]
    [InlineData("aalt", new[] { 1, 0, 1, 8, 1, 6, 10, 1, 1, 400 }, "36 400 401")]
    public void TrueTypeFontShouldReadVerticalSubstitution(string feature, int[] lookup, string expected)
    {
        // Arrange: the feature has one lookup, and the glyphs of the letters are 36, 400, and 401
        var data = IpaExGothic.Value.ToArray();
        int[] table = [1, 0, 0, 10, 24, 1, (feature[0] << 8) | feature[1], (feature[2] << 8) | feature[3], 8, 0, 1, 0, 1, 4, .. lookup];
        for (var i = 0; i < table.Length; i++)
        {
            BinaryPrimitives.WriteUInt16BigEndian(TestHelper.FindFontTable(data, "GSUB")[(i * 2)..], (ushort)table[i]);
        }

        // Act
        var font = TrueTypeFont.Load(data);

        // Assert
        Assert.Equal(expected, String.Join(' ', "A、。".Select(x => font.GetVerticalGlyphId(x))));
    }

    [Fact]
    public void TrueTypeFontShouldIgnoreBrokenVerticalForm()
    {
        // Arrange
        var data = IpaExGothic.Value.ToArray();
        TestHelper.FindFontTable(data, "GSUB").Clear();

        // Act
        var font = TrueTypeFont.Load(data);

        // Assert
        Assert.Equal(font.GetGlyphId('。'), font.GetVerticalGlyphId('。'));
    }

    [Fact]
    public void TrueTypeFontShouldReadAdvanceHeight()
    {
        // Arrange: glyphs after the second one share its height
        var data = IpaExGothic.Value.ToArray();
        BinaryPrimitives.WriteUInt16BigEndian(TestHelper.FindFontTable(data, "vhea")[34..], 2);
        BinaryPrimitives.WriteUInt16BigEndian(TestHelper.FindFontTable(data, "vmtx"), 1000);
        BinaryPrimitives.WriteUInt16BigEndian(TestHelper.FindFontTable(data, "vmtx")[4..], 1500);

        // Act
        var font = TrueTypeFont.Load(data);

        // Assert
        Assert.Equal((1000, 1500, 1500), (font.GetAdvanceHeight(0), font.GetAdvanceHeight(1), font.GetAdvanceHeight(100)));
    }

    [Fact]
    public void TrueTypeFontShouldUseEmAsDefaultAdvanceHeight()
    {
        // Arrange
        var data = IpaExGothic.Value.ToArray();
        TestHelper.FindFontTable(data, "vhea").Clear();
        TestHelper.FindFontTable(data, "vmtx").Clear();

        // Act
        var font = TrueTypeFont.Load(data);

        // Assert
        Assert.Equal(2048, font.GetAdvanceHeight(100));
    }

    [Fact]
    public void TrueTypeFontShouldReadGlyphBounds()
    {
        // Arrange
        var font = TrueTypeFont.Load(IpaExGothic.Value);

        // Act
        var hasOutline = font.TryGetGlyphBounds(font.GetGlyphId('あ'), out var bounds);
        var hasSpaceOutline = font.TryGetGlyphBounds(font.GetGlyphId(' '), out _);

        // Assert
        Assert.True(hasOutline);
        Assert.Equal(new TextBox(213d, -1616d, 1825d, 68d), bounds);
        Assert.False(hasSpaceOutline);
    }

    [Theory]
    [InlineData('A', 0x41)]
    [InlineData('ÿ', 0xFF)]
    [InlineData('€', 0x80)]
    [InlineData('”', 0x94)]
    [InlineData('Ÿ', 0x9F)]
    [InlineData((char)0xF041, 0x41)]
    [InlineData('α', 0)]
    [InlineData('あ', 0)]
    public void TrueTypeFontShouldMapSymbols(char value, int expected)
    {
        // Arrange: the only map is for symbols, from U+F020 to U+F0FF
        var data = IpaExGothic.Value.ToArray();
        WriteWords(TestHelper.FindFontTable(data, "cmap"), 0, 1, 3, 0, 0, 12, 4, 32, 0, 4, 4, 1, 0, 0xF0FF, 0xFFFF, 0, 0xF020, 0xFFFF, 0x1000, 1, 0, 0);

        // Act
        var font = TrueTypeFont.Load(data);

        // Assert
        Assert.Equal(expected, font.GetGlyphId(value));
        Assert.Equal(expected != 0, font.HasGlyph(value));
    }

    [Fact]
    public void TrueTypeFontShouldKeepLettersOfSymbolMap()
    {
        // Arrange: U+0041 and U+F041 are different glyphs
        var data = IpaExGothic.Value.ToArray();
        WriteWords(TestHelper.FindFontTable(data, "cmap"), 0, 1, 3, 0, 0, 12, 4, 40, 0, 6, 4, 1, 2, 0x41, 0xF042, 0xFFFF, 0, 0x41, 0xF041, 0xFFFF, 0xFFC4, 0x0FC9, 1, 0, 0, 0);

        // Act
        var font = TrueTypeFont.Load(data);

        // Assert
        Assert.Equal((5, 10, 11, 11), (font.GetGlyphId('A'), font.GetGlyphId(0xF041), font.GetGlyphId('B'), font.GetGlyphId(0xF042)));
    }

    [Fact]
    public void TrueTypeFontShouldNotAddLettersToUnicodeMap()
    {
        // Arrange: the same characters as the map for symbols, in a map for Unicode
        var data = IpaExGothic.Value.ToArray();
        WriteWords(TestHelper.FindFontTable(data, "cmap"), 0, 1, 3, 1, 0, 12, 4, 32, 0, 4, 4, 1, 0, 0xF0FF, 0xFFFF, 0, 0xF020, 0xFFFF, 0x1000, 1, 0, 0);

        // Act
        var font = TrueTypeFont.Load(data);

        // Assert
        Assert.Equal((0, 0x41), (font.GetGlyphId('A'), font.GetGlyphId(0xF041)));
    }

    [Theory]
    [InlineData("head", 18, 0)]
    [InlineData("maxp", 4, 0)]
    [InlineData("hhea", 34, 0)]
    [InlineData("cmap", 2, 0)]
    [InlineData("cmap", 2, 0xFFFF)]
    public void TrueTypeFontShouldRejectBrokenTable(string tag, int offset, int value)
    {
        // Arrange
        var data = IpaExGothic.Value.ToArray();
        WriteWords(TestHelper.FindFontTable(data, tag)[offset..], value);

        // Act / Assert
        Assert.Throws<InvalidDataException>(() => TrueTypeFont.Load(data));
    }

    [Theory]
    [InlineData("glyf", 8, 0x7FFFFFFFu)]
    [InlineData("glyf", 12, 0xFFFFFFFFu)]
    [InlineData("loca", 8, 0xFFFFFFFFu)]
    [InlineData("hmtx", 8, 0x7FFFFFFFu)]
    [InlineData("hhea", 12, 35u)]
    public void TrueTypeFontShouldRejectTableOutsideFile(string tag, int field, uint value)
    {
        // Arrange
        var data = IpaExGothic.Value.ToArray();
        WriteTableRecord(data, tag, field, value);

        // Act / Assert
        Assert.Throws<InvalidDataException>(() => TrueTypeFont.Load(data));
    }

    [Theory]
    [InlineData("OS/2", 8, 0x7FFFFFFFu)]
    [InlineData("vmtx", 12, 0xFFFFFFFFu)]
    [InlineData("GSUB", 12, 0x7FFFFFFFu)]
    public void TrueTypeFontShouldIgnoreTableOutsideFile(string tag, int field, uint value)
    {
        // Arrange
        var data = IpaExGothic.Value.ToArray();
        WriteTableRecord(data, tag, field, value);

        // Act
        var font = TrueTypeFont.Load(data);

        // Assert
        Assert.True(font.GetTable(tag).IsEmpty);
        Assert.True(font.HasGlyph('A'));
    }

    // The offset is at 8 and the length is at 12
    private static void WriteTableRecord(byte[] data, string tag, int field, uint value) =>
        BinaryPrimitives.WriteUInt32BigEndian(data.AsSpan(12 + data.AsSpan(12).IndexOf(Encoding.ASCII.GetBytes(tag)) + field), value);

    [Theory]
    [InlineData(0)]
    [InlineData(100)]
    [InlineData(100000)]
    public void TrueTypeFontShouldRejectTruncatedFile(int length)
    {
        Assert.Throws<InvalidDataException>(() => TrueTypeFont.Load(IpaExGothic.Value[..length]));
    }

    [Theory]
    [InlineData(new[] { 0, 0x41, 0xFFFF, 0xFFFF, 0, 5 }, "5 6 0")]
    [InlineData(new[] { 0, 0x41, 0, 0x41, 0, 0xFFFF }, "0 0 0")]
    [InlineData(new[] { 0, 0x41, 0, 0x41, 0xFFFF, 0xFFFF }, "0 0 0")]
    [InlineData(new[] { 0, 0x41, 0, 0x42, 0, 5, 0, 0x42, 0, 0x43, 0, 3 }, "5 6 4")]
    [InlineData(new[] { 0, 0x42, 0, 0x43, 0, 5, 0, 0x41, 0, 0x41, 0, 3 }, "0 5 6")]
    [InlineData(new[] { 0, 0x41, 0, 0x43, 0, 0 }, "0 1 2")]
    public void TrueTypeFontShouldLimitCharacterGroups(int[] groups, string expected)
    {
        // Arrange: the last glyph of the font is 6
        var data = IpaExGothic.Value.ToArray();
        WriteWords(TestHelper.FindFontTable(data, "maxp")[4..], 7);
        WriteWords(TestHelper.FindFontTable(data, "cmap"), [0, 1, 3, 10, 0, 12, 12, 0, 0, 16 + (groups.Length * 2), 0, 0, 0, groups.Length / 6, .. groups]);

        // Act
        var font = TrueTypeFont.Load(data);

        // Assert
        Assert.Equal(expected, String.Join(' ', "ABC".Select(x => font.GetGlyphId(x))));
        Assert.All("ABC", x => Assert.Equal(font.GetGlyphId(x) != 0, font.HasGlyph(x)));
    }

    [Theory]
    [InlineData(0x0010)]
    [InlineData(0x2000)]
    public void TrueTypeFontShouldRejectTooManyCharacterGroups(int count)
    {
        // Arrange: the upper word of the number of groups
        var data = IpaExGothic.Value.ToArray();
        WriteWords(TestHelper.FindFontTable(data, "cmap"), 0, 1, 3, 10, 0, 12, 12, 0, 0, 28, 0, 0, count, 0);

        // Act / Assert
        Assert.Throws<InvalidDataException>(() => TrueTypeFont.Load(data));
    }

    [Fact]
    public void TrueTypeFontShouldLimitCharacterSegments()
    {
        // Arrange: every segment has all of the characters, and only the first one is used
        const int count = 8000;
        int[] segments =
        [
            .. Enumerable.Repeat(0xFFFE, count - 1), 0xFFFF, 0,
            .. Enumerable.Repeat(0, count - 1), 0xFFFF,
            .. Enumerable.Range(1, count),
            .. Enumerable.Repeat(0, count)
        ];
        var data = IpaExGothic.Value.ToArray();
        WriteWords(TestHelper.FindFontTable(data, "cmap"), [0, 1, 3, 1, 0, 12, 4, 0, 0, count * 2, 0, 0, 0, .. segments]);

        // Act
        var font = TrueTypeFont.Load(data);

        // Assert: the last glyph of the font is the largest one
        Assert.Equal((1, 0x42, 0), (font.GetGlyphId(0), font.GetGlyphId('A'), font.GetGlyphId(font.NumGlyphs)));
    }

    [Fact]
    public void TrueTypeFontShouldTreatBrokenOutlineAsEmpty()
    {
        // Arrange: "loca" is in the long format
        var data = IpaExGothic.Value.ToArray();
        var glyphId = TrueTypeFont.Load(data).GetGlyphId('A');
        TestHelper.FindFontTable(data, "loca").Slice(glyphId * 4, 4).Fill(0xFF);

        // Act
        var font = TrueTypeFont.Load(data);

        // Assert
        Assert.True(font.GetGlyphData(glyphId - 1).IsEmpty);
        Assert.True(font.GetGlyphData(glyphId).IsEmpty);
        Assert.False(font.GetGlyphData(glyphId + 1).IsEmpty);
    }

    [Fact]
    public void TrueTypeSubsetShouldKeepOnlyUsedGlyphs()
    {
        // Arrange
        var font = TrueTypeFont.Load(IpaExGothic.Value);
        var subset = new TrueTypeSubset(font);
        var hi = subset.IncludeGlyph(font.GetGlyphId('日'));
        var hon = subset.IncludeGlyph(font.GetGlyphId('本'));

        // Act
        var subsetFont = TrueTypeFont.Load(subset.Encode());

        // Assert
        Assert.Equal(3, subsetFont.NumGlyphs);
        Assert.Equal(font.GetAdvanceWidth(font.GetGlyphId('日')), subsetFont.GetAdvanceWidth(hi));
        Assert.Equal(font.GetAdvanceWidth(font.GetGlyphId('本')), subsetFont.GetAdvanceWidth(hon));
    }

    [Fact]
    public void TrueTypeSubsetShouldWriteChecksums()
    {
        // Arrange
        var font = TrueTypeFont.Load(IpaExGothic.Value);
        var subset = new TrueTypeSubset(font);
        foreach (var value in "日本語ABC")
        {
            subset.IncludeGlyph(font.GetGlyphId(value));
        }

        // Act
        var data = subset.Encode();

        // Assert: the checksum of "head" does not include its own field, and the length of the table is not a multiple of four
        Assert.Equal(0xB1B0AFBA, SumWords(data));
        TestHelper.FindFontTable(data, "head").Slice(8, 4).Clear();
        for (var i = 0; i < BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(4)); i++)
        {
            var record = data.AsSpan(12 + (i * 16));
            var offset = (int)BinaryPrimitives.ReadUInt32BigEndian(record[8..]);
            var length = ((int)BinaryPrimitives.ReadUInt32BigEndian(record[12..]) + 3) & ~3;
            Assert.Equal(BinaryPrimitives.ReadUInt32BigEndian(record[4..]), SumWords(data.AsSpan(offset, length)));
        }
    }

    private static uint SumWords(ReadOnlySpan<byte> data)
    {
        var sum = 0u;
        for (var i = 0; i < data.Length; i += 4)
        {
            sum += BinaryPrimitives.ReadUInt32BigEndian(data[i..]);
        }

        return sum;
    }

    //--------------------------------------------------------------------------------
    // Compact Font
    //--------------------------------------------------------------------------------

    [Fact]
    public void CompactFontSubsetShouldInlineSubroutines()
    {
        // Arrange
        var font = TrueTypeFont.Load(File.ReadAllBytes(AssetPath("OysterTestCompactFontCid.otf")));
        var subset = new CompactFontSubset(font.CompactFont!);
        subset.IncludeGlyph(font.GetGlyphId('A'));
        subset.IncludeGlyph(font.GetGlyphId('本'));

        // Act
        var bytes = subset.Encode();
        var result = new CompactFont(bytes, 0, bytes.Length);

        // Assert
        Assert.True(result.IsCidKeyed);
        Assert.Equal(3, result.CharStrings.Count);
        Assert.Equal(0, result.GlobalSubroutines.Count);
        Assert.All(result.FontDictionaries, static dictionary => Assert.Null(dictionary.Subroutines));

        // "A" calls gsubr 0 and local subr 0; both bodies are inlined (no operand byte of this font equals 10 or 29)
        var a = result.Get(result.CharStrings, 1).ToArray();
        Assert.Equal(14, a[^1]);
        Assert.DoesNotContain((byte)10, a);
        Assert.DoesNotContain((byte)29, a);
    }

    [Fact]
    public void CompactFontSubsetShouldConvertNameKeyedFontToCidKeyed()
    {
        // Arrange
        var font = TrueTypeFont.Load(File.ReadAllBytes(AssetPath("OysterTestCompactFont.otf")));
        var source = font.CompactFont!;
        var subset = new CompactFontSubset(source, inlineSubroutines: false);
        subset.IncludeGlyph(font.GetGlyphId('A'));
        subset.IncludeGlyph(font.GetGlyphId('日'));

        // Act
        var bytes = subset.Encode();
        var result = new CompactFont(bytes, 0, bytes.Length);

        // Assert
        Assert.False(source.IsCidKeyed);
        Assert.True(result.IsCidKeyed);
        Assert.Equal(3, result.CharStrings.Count);
        Assert.Single(result.FontDictionaries);
        Assert.Equal(source.Get(source.CharStrings, font.GetGlyphId('日')).ToArray(), result.Get(result.CharStrings, 2).ToArray());

        // A uses global subr 0 and local subr 0, 日 uses local subr 0; the others become "return"
        Assert.Equal(source.Get(source.GlobalSubroutines, 0).ToArray(), result.Get(result.GlobalSubroutines, 0).ToArray());
        Assert.Equal(new byte[] { 11 }, result.Get(result.GlobalSubroutines, 1).ToArray());
        var subroutines = result.FontDictionaries[0].Subroutines!;
        Assert.Equal(source.Get(source.FontDictionaries[0].Subroutines!, 0).ToArray(), result.Get(subroutines, 0).ToArray());
        Assert.Equal(new byte[] { 11 }, result.Get(subroutines, 1).ToArray());
    }

    [Fact]
    public void CompactFontShouldRejectMissingOperator()
    {
        // Arrange: the operator of the offset to the glyphs is 17
        var data = File.ReadAllBytes(AssetPath("OysterTestCompactFont.otf"));
        var table = TestHelper.FindFontTable(data, "CFF ");
        var operands = TrueTypeFont.Load(data).CompactFont!.TopDictionary.First(static x => x.Operator == 17).Operands;
        table[table.IndexOf([.. operands, (byte)17]) + operands.Length] = 5;

        // Act
        var ex = Assert.Throws<InvalidDataException>(() => TrueTypeFont.Load(data));

        // Assert
        Assert.Equal("Compact Font operator not found. operator=[17]", ex.Message);
    }

    [Fact]
    public void CompactFontSubsetShouldRemapFontDictionariesOfCidKeyedFont()
    {
        // Arrange
        var font = TrueTypeFont.Load(File.ReadAllBytes(AssetPath("OysterTestCompactFontCid.otf")));
        var source = font.CompactFont!;
        var subset = new CompactFontSubset(source, inlineSubroutines: false);
        subset.IncludeGlyph(font.GetGlyphId('本'));
        subset.IncludeGlyph(font.GetGlyphId('A'));

        // Act
        var bytes = subset.Encode();
        var result = new CompactFont(bytes, 0, bytes.Length);

        // Assert
        Assert.True(source.IsCidKeyed);
        Assert.Equal(2, source.FontDictionaries.Count);
        Assert.Equal(2, result.FontDictionaries.Count);
        Assert.Equal(new byte[] { 0, 1, 0 }, result.FontDictionarySelection);
        Assert.Equal(source.Get(source.CharStrings, font.GetGlyphId('本')).ToArray(), result.Get(result.CharStrings, 1).ToArray());

        // 本 (FD 1 in the source, FD 1 here since .notdef keeps FD 0) calls local subr 1 and global subr 0
        Assert.Equal(source.Get(source.FontDictionaries[1].Subroutines!, 1).ToArray(), result.Get(result.FontDictionaries[1].Subroutines!, 1).ToArray());
        Assert.Equal(new byte[] { 11 }, result.Get(result.FontDictionaries[1].Subroutines!, 0).ToArray());
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void CompactFontSubsetShouldComposeAccentedLetter(int charsetFormat)
    {
        // Arrange: endchar with four operands is a letter and an accent of the standard encoding (x, y, 'A', acute)
        var glyphs = Enumerable.Repeat("endchar", charsetFormat < 0 ? 127 : 5).ToArray();
        var (letter, accent) = charsetFormat < 0 ? (34, 125) : (2, 3);
        glyphs[letter] = "50 0 10 hstemhm 0 20 hintmask #C0 10 20 rmoveto -107 callgsubr hintmask #40 5 hlineto endchar";
        glyphs[accent] = "60 0 8 hstemhm 2 4 hintmask #80 1 2 rmoveto hintmask #40 4 hlineto endchar";
        glyphs[^1] = "70 11 12 65 194 endchar";
        byte[] charset = charsetFormat switch
        {
            0 => [0, 0, 33, 0, 34, 0, 125, 0, 171],
            1 => [1, 0, 33, 1, 0, 125, 0, 0, 171, 0],
            2 => [2, 0, 33, 0, 1, 0, 125, 0, 0, 0, 171, 0, 0],
            _ => []
        };
        var source = BuildCompactFont(charset, ["30 5 rlineto return"], glyphs);

        // Act
        var result = SubsetGlyph(source, glyphs.Length - 1);

        // Assert: the hints of the accent are dropped, and it starts at (11, 12) from the origin of the letter
        Assert.Equal(Assemble("70 0 10 hstemhm 0 20 hintmask #C0 10 20 rmoveto 30 5 rlineto hintmask #40 5 hlineto =-34 =-13 rmoveto 1 2 rmoveto 4 hlineto endchar"), result);
    }

    [Theory]
    [InlineData("100 vmoveto 1 2 3 4 rlineto", 4, 106)]
    [InlineData("50 100 hmoveto 1 hlineto 1 2 3 hlineto", 105, 2)]
    [InlineData("50 10 20 rmoveto 1 hlineto", 11, 20)]
    [InlineData("0 0 rmoveto 1 vlineto 1 2 3 4 vlineto", 6, 5)]
    [InlineData("0 0 rmoveto 1 2 3 4 5 6 rrcurveto 1 1 1 1 1 1 1 1 1 1 1 1 rrcurveto", 15, 18)]
    [InlineData("0 0 rmoveto 1 2 3 4 5 6 7 8 rcurveline", 16, 20)]
    [InlineData("0 0 rmoveto 1 2 3 4 5 6 7 8 rlinecurve", 16, 20)]
    [InlineData("0 0 rmoveto 1 2 3 4 1 2 3 4 vvcurveto", 4, 16)]
    [InlineData("0 0 rmoveto 9 1 2 3 4 vvcurveto", 11, 8)]
    [InlineData("0 0 rmoveto 1 2 3 4 1 2 3 4 hhcurveto", 14, 6)]
    [InlineData("0 0 rmoveto 9 1 2 3 4 hhcurveto", 7, 12)]
    [InlineData("0 0 rmoveto 1 2 3 4 vhcurveto", 6, 4)]
    [InlineData("0 0 rmoveto 1 2 3 4 9 vhcurveto", 6, 13)]
    [InlineData("0 0 rmoveto 1 2 3 4 1 2 3 4 9 vhcurveto", 18, 11)]
    [InlineData("0 0 rmoveto 1 2 3 4 hvcurveto", 3, 7)]
    [InlineData("0 0 rmoveto 1 2 3 4 9 hvcurveto", 12, 7)]
    [InlineData("0 0 rmoveto 1 2 3 4 1 2 3 4 9 hvcurveto", 9, 20)]
    [InlineData("0 0 rmoveto 1 2 3 4 5 6 7 hflex", 25, 0)]
    [InlineData("0 0 rmoveto 1 2 3 4 5 6 7 8 9 10 11 12 50 flex", 36, 42)]
    [InlineData("0 0 rmoveto 1 2 3 4 5 6 7 8 9 hflex1", 31, 0)]
    [InlineData("0 0 rmoveto 5 2 5 4 5 6 5 8 5 10 9 flex1", 0, 39)]
    [InlineData("0 0 rmoveto 5 2 5 4 5 -6 5 8 5 10 9 flex1", 34, 0)]
    [InlineData("0 0 rmoveto 100 -1000 rlineto 200 =1.5 rlineto", 300, -998.5)]
    public void CompactFontSubsetShouldMoveAccentFromEndOfLetter(string letter, double x, double y)
    {
        // Arrange
        var source = BuildCompactFont([0, 0, 34, 0, 125, 0, 171], [], ["endchar", $"{letter} endchar", "90 1 hmoveto 2 vlineto endchar", "7 8 65 194 endchar"]);

        // Act
        var result = SubsetGlyph(source, 3);

        // Assert: the width of the letter is dropped
        var outline = letter.StartsWith("50 ", StringComparison.Ordinal) ? letter[3..] : letter;
        Assert.Equal(Assemble(String.Create(CultureInfo.InvariantCulture, $"{outline} ={7 - x} ={8 - y} rmoveto 1 hmoveto 2 vlineto endchar")), result);
    }

    [Theory]
    [InlineData("1 2 add hmoveto 5 vlineto endchar", "7 8 65 194 endchar")]
    [InlineData("1 hmoveto 5 vlineto endchar", "7 8 66 194 endchar")]
    [InlineData("1 hmoveto 5 vlineto endchar", "7 8 65 193 endchar")]
    [InlineData("1 hmoveto 5 vlineto endchar", "8 65 194 endchar")]
    [InlineData("1 hmoveto 5 vlineto endchar", "50 7 8 65 194 hmoveto 5 vlineto endchar")]
    public void CompactFontSubsetShouldKeepGlyphWithoutKnownParts(string letter, string composite)
    {
        // Arrange
        var source = BuildCompactFont([0, 0, 34, 0, 125, 0, 171], [], ["endchar", letter, "1 hmoveto 2 vlineto endchar", composite]);

        // Act
        var result = SubsetGlyph(source, 3);

        // Assert
        Assert.Equal(Assemble(composite), result);
    }

    [Theory]
    [InlineData(0, true)]
    [InlineData(1, false)]
    [InlineData(2, false)]
    public void CompactFontSubsetShouldKeepGlyphOfFontWithoutStandardNames(byte charset, bool isCidKeyed)
    {
        // Arrange: the glyphs are at the same places as in the standard strings
        string[] glyphs = [.. Enumerable.Repeat("1 hmoveto 2 vlineto endchar", 126), "7 8 65 194 endchar"];
        var source = BuildCompactFont([charset], [], glyphs, isCidKeyed);

        // Act
        var result = SubsetGlyph(source, 126);

        // Assert
        Assert.Equal(isCidKeyed, source.IsCidKeyed);
        Assert.Equal(Assemble("7 8 65 194 endchar"), result);
    }

    private static byte[] SubsetGlyph(CompactFont source, int glyph)
    {
        var subset = new CompactFontSubset(source);
        subset.IncludeGlyph(glyph);
        var bytes = subset.Encode();
        var result = new CompactFont(bytes, 0, bytes.Length);
        return result.Get(result.CharStrings, 1).ToArray();
    }

    // A charset of one byte is the number of a predefined one
    private static CompactFont BuildCompactFont(byte[] charset, IEnumerable<string> subroutines, string[] glyphs, bool isCidKeyed = false)
    {
        // Header, name, top dictionary, string, global subroutines, charset, character strings, font dictionaries and their selection, private dictionary (empty)
        byte[] header = [1, 0, 4, 1, .. BuildIndex([[.. "Test"u8]])];
        byte[] subroutineIndexes = [.. BuildIndex([]), .. BuildIndex([.. subroutines.Select(Assemble)])];
        var charStrings = BuildIndex([.. glyphs.Select(Assemble)]);
        var fontDictionaries = BuildIndex([[]]);
        var start = header.Length + BuildTopDictionary(0).Length + subroutineIndexes.Length;
        byte[] bytes = [.. header, .. BuildTopDictionary(start), .. subroutineIndexes, .. charset, .. charStrings, .. fontDictionaries, .. new byte[1 + glyphs.Length]];
        return new CompactFont(bytes, 0, bytes.Length);

        byte[] BuildTopDictionary(int offset)
        {
            var end = offset + charset.Length + charStrings.Length;
            List<CompactFontDictionaryEntry> entries =
            [
                CompactFontDictionaryEntry.Integers(CompactFontOperators.CharStrings, offset + charset.Length),
                CompactFontDictionaryEntry.Integers(CompactFontOperators.Private, 0, end)
            ];
            if (charset.Length > 0)
            {
                entries.Insert(0, CompactFontDictionaryEntry.Integers(CompactFontOperators.Charset, charset.Length == 1 ? charset[0] : offset));
            }

            if (isCidKeyed)
            {
                entries.Insert(0, CompactFontDictionaryEntry.Integers(CompactFontOperators.RegistryOrderingSupplement, 391, 392, 0));
                entries.Add(CompactFontDictionaryEntry.Integers(CompactFontOperators.FontDictionaryArray, end));
                entries.Add(CompactFontDictionaryEntry.Integers(CompactFontOperators.FontDictionarySelection, end + fontDictionaries.Length));
            }

            return BuildIndex([CompactFontDictionaryEntry.Encode(entries)]);
        }
    }

    private static byte[] BuildIndex(byte[][] items)
    {
        if (items.Length == 0)
        {
            return [0, 0];
        }

        var result = new List<byte> { (byte)(items.Length >> 8), (byte)items.Length, 2, 0, 1 };
        var offset = 1;
        foreach (var item in items)
        {
            offset += item.Length;
            result.AddRange([(byte)(offset >> 8), (byte)offset]);
        }

        return [.. result, .. items.SelectMany(static x => x)];
    }

    // Type 2 character string: numbers, "=" a 16.16 number, "#" a hint mask byte
    private static byte[] Assemble(string source)
    {
        var result = new List<byte>();
        foreach (var token in source.Split(' '))
        {
            if (CharStringOperators.TryGetValue(token, out var code))
            {
                result.AddRange(code);
            }
            else if (token[0] == '#')
            {
                result.Add(Byte.Parse(token.AsSpan(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture));
            }
            else if (token[0] == '=')
            {
                var bytes = new byte[5];
                bytes[0] = 255;
                BinaryPrimitives.WriteInt32BigEndian(bytes.AsSpan(1), (int)Math.Round(Double.Parse(token.AsSpan(1), CultureInfo.InvariantCulture) * 65536d));
                result.AddRange(bytes);
            }
            else
            {
                var number = Int32.Parse(token, CultureInfo.InvariantCulture);
                result.AddRange(number switch
                {
                    >= -107 and <= 107 => [(byte)(number + 139)],
                    >= 108 and <= 1131 => [(byte)(((number - 108) >> 8) + 247), (byte)(number - 108)],
                    >= -1131 and <= -108 => [(byte)(((-number - 108) >> 8) + 251), (byte)(-number - 108)],
                    _ => (byte[])[28, (byte)(number >> 8), (byte)(number & 0xFF)]
                });
            }
        }

        return [.. result];
    }

    [Theory]
    [InlineData("OysterTestCompactFont.otf")]
    [InlineData("OysterTestCompactFontCid.otf")]
    public void PdfDocumentWriterShouldEmbedCompactFontSubset(string fileName)
    {
        // Act
        var pdf = WritePdf(compress: true, font: File.ReadAllBytes(AssetPath(fileName)), draw: static (page, font) =>
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 20, 60, "AB日本"));
        TestHelper.SavePdf($"{nameof(PdfDocumentWriterShouldEmbedCompactFontSubset)}-{Path.GetFileNameWithoutExtension(fileName)}", pdf);

        // Assert
        using var document = PdfDocument.Open(pdf);
        Assert.Equal("AB日本", String.Concat(document.GetPage(1).Letters.Select(static x => x.Value)));
        Assert.Contains("/CIDFontType0C", Encoding.Latin1.GetString(pdf), StringComparison.Ordinal);
    }

    //--------------------------------------------------------------------------------
    // Number
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(0d, "0")]
    [InlineData(0.0001d, "0.0001")]
    [InlineData(0.00004d, "0")]
    [InlineData(-0.00004d, "-0")]
    [InlineData(0.00006d, "0.0001")]
    [InlineData(-0.5d, "-0.5")]
    [InlineData(1.0203d, "1.0203")]
    [InlineData(12.34d, "12.34")]
    [InlineData(99.99996d, "100")]
    [InlineData(-841.92d, "-841.92")]
    [InlineData(99999.9999d, "99999.9999")]
    [InlineData(99999.99996d, "100000")]
    [InlineData(100000d, "100000")]
    [InlineData(-1234567.5d, "-1234567.5")]
    public void PdfByteBufferShouldWriteNumber(double value, string expected)
    {
        Assert.Equal(expected, WriteNumber(value));
    }

    [Fact]
    public void PdfByteBufferShouldWriteNumbersInFourDecimals()
    {
        // Arrange: the second ones have a tie at the fifth decimal
        var values = Enumerable.Range(-20001, 40003).SelectMany(static x => new[] { x * 0.12d, x / 20000d, x * 5.0001d, x / 7d }).ToList();

        // Act
        var result = values.Select(WriteNumber);

        // Assert
        Assert.Equal(values.Select(static x => x.ToString("0.####", CultureInfo.InvariantCulture)), result);
    }

    private static string WriteNumber(double value)
    {
        using var buffer = new PdfByteBuffer();
        buffer.WriteNumber(value);
        return Encoding.ASCII.GetString(buffer.WrittenSpan);
    }

    //--------------------------------------------------------------------------------
    // Writer
    //--------------------------------------------------------------------------------

    [Fact]
    public void PdfDocumentWriterShouldEmbedSubsetFontWithToUnicode()
    {
        // Act
        var pdf = WritePdf(compress: true, draw: static (page, font) =>
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 40, 60, "日本語 目次"));

        // Assert
        using var document = PdfDocument.Open(pdf);
        var letters = document.GetPage(1).Letters;
        var text = String.Concat(letters.Select(static x => x.Value));
        Assert.Equal("日本語 目次", text);
        Assert.Contains(letters, static x => (x.FontName is not null) && x.FontName.EndsWith("+IPAexGothic", StringComparison.Ordinal));
        Assert.True(pdf.Length < 20000);
    }

    [Fact]
    public void PdfDocumentWriterShouldMapSurrogatePairToUnicode()
    {
        // Act
        var pdf = WritePdf(compress: true, draw: static (page, font) =>
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 40, 60, "𠮟A𠮟"));

        // Assert
        Assert.Equal("𠮟A𠮟", TestHelper.GetPageText(pdf, 1));
    }

    [Fact]
    public void PdfDocumentWriterShouldWritePlainContentWhenCompressionIsDisabled()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 40, 60, "ABC"));

        // Assert
        Assert.Contains("BT /F1 12 Tf", Encoding.Latin1.GetString(pdf), StringComparison.Ordinal);
    }

    [Fact]
    public void PdfPageCanvasShouldWriteSpacingAndMatrixOfText()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            foreach (var direction in new[] { TextDirection.Horizontal, TextDirection.Up, TextDirection.Down })
            {
                page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0.25) { Direction = direction, CharacterSpacing = 0.5, WidthScale = 1.5 }, 20, 60, "ABC");
            }
        });

        // Assert: the font and the spacing are written once
        var content = Encoding.Latin1.GetString(pdf);
        Assert.Contains("Tf 0.5 Tc 1.5 0 0.25 1 20 40 Tm", content, StringComparison.Ordinal);
        Assert.Contains("Tj\n0 1.5 -1 0.25 20 40 Tm", content, StringComparison.Ordinal);
        Assert.Contains("Tj\n0 -1.5 1 -0.25 20 40 Tm", content, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfPageCanvasShouldEncodeLetters()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 0, 60, "ABCDEFGHIJKLMNO");
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 0, 80, "Aあ\tPあO");
        });

        // Assert: letters share a code, and the tab is not drawn
        Assert.EndsWith(" <0001001000110010000F> Tj ET\nQ\n", GetContent(pdf), StringComparison.Ordinal);
    }

    [Fact]
    public void PdfPageCanvasShouldEncodeMissingLetters()
    {
        // Act
        var pdf = WritePdf(compress: false, font: File.ReadAllBytes(AssetPath("OysterTestCompactFont.otf")), draw: static (page, font) =>
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 0, 60, $"zAz{(char)0x7F}{(char)0x80}A"));

        // Assert
        Assert.Contains(" <000000010000000000000001> Tj", GetContent(pdf), StringComparison.Ordinal);
    }

    [Fact]
    public void PdfPageCanvasShouldJoinFillsAndTextsInSameColor()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            var style = new PdfTextStyle(font, 12, PdfColor.Black, 0);
            page.FillRect(PdfColor.Black, 10, 10, 20, 5);
            page.FillRect(PdfColor.Black, 10, 20, 20, 5);
            page.ShowText(style, 20, 60, "AB");
            page.ShowText(style, 20, 80, "BA");
            page.FillRect(PdfColor.Black, 10, 30, 20, 5);
            page.ShowText(style, 20, 90, "A");
        });

        // Assert
        Assert.Equal(
            "q\n0 0 0 rg\n10 85 20 5 re f\n10 75 20 5 re f\n" +
            "BT /F1 12 Tf 1 0 0 1 20 40 Tm <00010002> Tj\n1 0 0 1 20 20 Tm <00020001> Tj ET\n" +
            "10 65 20 5 re f\n" +
            "BT 1 0 0 1 20 10 Tm <0001> Tj ET\nQ\n",
            GetContent(pdf));
    }

    [Fact]
    public void PdfPageCanvasShouldSeparateColors()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            var red = new PdfColor(255, 255, 0, 0);
            page.FillRect(red, 10, 10, 20, 5);
            page.FillRect(red with { A = 128 }, 10, 20, 20, 5);
            page.ShowText(new PdfTextStyle(font, 0, red, 0) { CharacterSpacing = 0.5 }, 20, 60, "AB");
            page.ShowText(new PdfTextStyle(font, 0, PdfColor.Black, 0) { CharacterSpacing = 0.5 }, 20, 80, "AB");
        });

        // Assert: the font and the spacing are set again for each color, even if the size is zero
        Assert.Equal(
            "q\n1 0 0 rg\n10 85 20 5 re f\nQ\n" +
            "q\n1 0 0 rg\n/GS2 gs\n10 75 20 5 re f\nQ\n" +
            "q\n1 0 0 rg\nBT /F1 0 Tf 0.5 Tc 1 0 0 1 20 40 Tm <00010002> Tj ET\nQ\n" +
            "q\n0 0 0 rg\nBT /F1 0 Tf 0.5 Tc 1 0 0 1 20 20 Tm <00010002> Tj ET\nQ\n",
            GetContent(pdf));
    }

    [Fact]
    public void PdfPageCanvasShouldWriteFontAndSpacingWhenTheyChange()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            var style = new PdfTextStyle(font, 12, PdfColor.Black, 0);
            page.ShowText(style with { Size = 0, CharacterSpacing = 0.5 }, 0, 10, "AB");
            page.ShowText(style with { Size = 0 }, 0, 20, "A");
            page.ShowText(style with { Size = 0, CharacterSpacing = 0.5 }, 0, 30, "AB");
            page.ShowText(style, 0, 40, "AB");
            page.ShowText(style with { Face = TrueTypeFont.Load(IpaExGothic.Value) }, 0, 50, "AB");
            page.ShowText(style, 0, 60, "AB");
        });

        // Assert: a single letter does not need the spacing
        Assert.Equal(
            "q\n0 0 0 rg\nBT /F1 0 Tf 0.5 Tc 1 0 0 1 0 90 Tm <00010002> Tj\n" +
            "1 0 0 1 0 80 Tm <0001> Tj\n" +
            "1 0 0 1 0 70 Tm <00010002> Tj\n" +
            "/F1 12 Tf 0 Tc 1 0 0 1 0 60 Tm <00010002> Tj\n" +
            "/F2 12 Tf 1 0 0 1 0 50 Tm <00010002> Tj\n" +
            "/F1 12 Tf 1 0 0 1 0 40 Tm <00010002> Tj ET\nQ\n",
            GetContent(pdf));
    }

    [Fact]
    public void PdfPageCanvasShouldCloseFillBeforeOtherOperators()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            Action[] operations =
            [
                page.Save,
                page.Restore,
                () => page.Scale(0.5),
                () => page.ClipRect(10, 10, 20, 5),
                () => page.FillRects(PdfColor.Black, [new ReportRect { X = 10, Y = 10, Width = 20, Height = 5 }]),
                () => page.StrokeLine(PdfColor.Black, 1, [2, 1], 0, 10, 10, 30, 10),
                () => page.DrawImage(9, 10, 10, 20, 5)
            ];
            foreach (var operation in operations)
            {
                page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 20, 60, "A");
                operation();
            }
        });

        // Assert
        const string text = "q\n0 0 0 rg\nBT /F1 12 Tf 1 0 0 1 20 40 Tm <0001> Tj ET\nQ\n";
        Assert.Equal(
            $"{text}q\n" +
            $"{text}Q\n" +
            $"{text}0.5 0 0 0.5 0 50 cm\n" +
            $"{text}10 85 20 5 re W n\n" +
            $"{text}q\n0 0 0 rg\n10 85 20 5 re\nf\nQ\n" +
            $"{text}q\n0 0 0 RG\n1 w 0 J 0 j [2 1]0 d 10 90 m 30 90 l S\nQ\n" +
            $"{text}q 20 0 0 5 10 85 cm /Im9 Do Q\n",
            GetContent(pdf));
    }

    [Theory]
    [InlineData(nameof(TextDirection.Horizontal), 0d, 1d, 30d, 60d, "10 0 Td")]
    [InlineData(nameof(TextDirection.Horizontal), 0.25d, 0.5d, 30d, 60d, "20 0 Td")]
    [InlineData(nameof(TextDirection.Horizontal), 0d, 1d, 20d, 70d, "1 0 0 1 20 30 Tm")]
    [InlineData(nameof(TextDirection.Stacked), 0d, 0.5d, 20d, 70d, "0 -10 Td")]
    [InlineData(nameof(TextDirection.Stacked), 0d, 1d, 30d, 60d, "1 0 0 1 30 40 Tm")]
    [InlineData(nameof(TextDirection.Stacked), 0.25d, 1d, 20d, 70d, "1 0 0.25 1 20 30 Tm")]
    [InlineData(nameof(TextDirection.Up), 0d, 1d, 20d, 50d, "0 1 -1 0 20 50 Tm")]
    [InlineData(nameof(TextDirection.Down), 0d, 1d, 20d, 60d, "0 -1 1 -0 20 40 Tm")]
    public void PdfPageCanvasShouldMoveContinuedText(string direction, double skew, double widthScale, double x, double y, string expected)
    {
        // Act
        var pdf = WritePdf(compress: false, draw: (page, font) =>
        {
            var style = new PdfTextStyle(font, 12, PdfColor.Black, skew) { Direction = Enum.Parse<TextDirection>(direction), WidthScale = widthScale };
            page.ShowText(style, 20, 60, "A");
            page.ShowText(style, x, y, "A", true);
        });

        // Assert
        Assert.EndsWith($" Tm <0001> Tj\n{expected} <0001> Tj ET\nQ\n", GetContent(pdf), StringComparison.Ordinal);
    }

    [Fact]
    public void PdfPageCanvasShouldNotAccumulateRoundingOfContinuedText()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            for (var i = 0; i < 4; i++)
            {
                page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), i / 3d, 60, "A", i > 0);
            }
        });

        // Assert: the last one is moved by one point in total
        Assert.EndsWith("\n0.3333 0 Td <0001> Tj\n0.3334 0 Td <0001> Tj\n0.3333 0 Td <0001> Tj ET\nQ\n", GetContent(pdf), StringComparison.Ordinal);
    }

    [Fact]
    public void PdfPageCanvasShouldNotMoveContinuedTextInOtherDirection()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            var style = new PdfTextStyle(font, 12, PdfColor.Black, 0);
            page.ShowText(style with { Direction = TextDirection.Down }, 20, 60, "A");
            page.ShowText(style with { Direction = TextDirection.Stacked }, 20, 70, "A", true);
        });

        // Assert
        Assert.EndsWith(" 0 -1 1 -0 20 40 Tm <0001> Tj\n1 0 0 1 20 30 Tm <0001> Tj ET\nQ\n", GetContent(pdf), StringComparison.Ordinal);
    }

    [Fact]
    public void PdfPageCanvasShouldWriteFontAndSpacingOutsideClip()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            var style = new PdfTextStyle(font, 12, PdfColor.Black, 0) { CharacterSpacing = 0.5 };
            page.ShowText(style, 0, 10, "AB");
            for (var y = 20; y <= 40; y += 20)
            {
                page.BeginTextClip(new ReportRect { X = 10, Y = y, Width = 30, Height = 20 });
                page.ShowText(style, 10, y + 15, "AB");
                page.FillRect(PdfColor.Black, 10, y + 16, 30, 1);
                page.EndTextClip();
            }

            page.ShowText(style, 0, 90, "AB");
        });

        // Assert
        Assert.Equal(
            "q\n0 0 0 rg\nBT /F1 12 Tf 0.5 Tc 1 0 0 1 0 90 Tm <00010002> Tj ET\n" +
            "q 10 60 30 20 re W n\nBT 1 0 0 1 10 65 Tm <00010002> Tj ET\n10 63 30 1 re f\nQ\n" +
            "q 10 40 30 20 re W n\nBT 1 0 0 1 10 45 Tm <00010002> Tj ET\n10 43 30 1 re f\nQ\n" +
            "BT 1 0 0 1 0 10 Tm <00010002> Tj ET\nQ\n",
            GetContent(pdf));
    }

    [Fact]
    public void PdfPageCanvasShouldRestoreFontAndSpacingAfterClip()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            var style = new PdfTextStyle(font, 12, PdfColor.Black, 0) { CharacterSpacing = 0.5 };
            var small = style with { Size = 10, CharacterSpacing = 1 };
            page.ShowText(style, 10, 10, "AB");
            page.BeginTextClip(new ReportRect { X = 10, Y = 20, Width = 30, Height = 20 });
            page.ShowText(small, 10, 35, "AB");
            page.ShowText(style, 10, 35, "AB");
            page.EndTextClip();
            page.ShowText(small, 10, 60, "AB");
            page.ShowText(style, 10, 80, "AB");
        });

        // Assert
        Assert.Equal(
            "q\n0 0 0 rg\nBT /F1 12 Tf 0.5 Tc 1 0 0 1 10 90 Tm <00010002> Tj ET\n" +
            "/F1 10 Tf 1 Tc q 10 60 30 20 re W n\n" +
            "BT 1 0 0 1 10 65 Tm <00010002> Tj\n/F1 12 Tf 0.5 Tc 1 0 0 1 10 65 Tm <00010002> Tj ET\nQ\n" +
            "BT 1 0 0 1 10 40 Tm <00010002> Tj\n/F1 12 Tf 0.5 Tc 1 0 0 1 10 20 Tm <00010002> Tj ET\nQ\n",
            GetContent(pdf));
    }

    [Fact]
    public void PdfPageCanvasShouldKeepClipForOtherColors()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            page.BeginTextClip(new ReportRect { X = 10, Y = 20, Width = 30, Height = 20 });
            page.FillRect(new PdfColor(255, 255, 0, 0), 10, 36, 30, 1);
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 10, 35, "A");
            page.EndTextClip();
        });

        // Assert
        Assert.Equal(
            "q\n1 0 0 rg\nq 10 60 30 20 re W n\n10 63 30 1 re f\nQ\nQ\n" +
            "q\n0 0 0 rg\n/F1 12 Tf q 10 60 30 20 re W n\nBT 1 0 0 1 10 65 Tm <0001> Tj ET\nQ\nQ\n",
            GetContent(pdf));
    }

    [Fact]
    public void PdfPageCanvasShouldNotWriteUnusedClip()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            var style = new PdfTextStyle(font, 12, PdfColor.Black, 0);
            page.ShowText(style, 20, 60, "A");
            page.BeginTextClip(new ReportRect { X = 10, Y = 20, Width = 30, Height = 20 });
            page.EndTextClip();
            page.ShowText(style, 20, 80, "A");
        });

        // Assert
        Assert.Equal("q\n0 0 0 rg\nBT /F1 12 Tf 1 0 0 1 20 40 Tm <0001> Tj\n1 0 0 1 20 20 Tm <0001> Tj ET\nQ\n", GetContent(pdf));
    }

    [Fact]
    public void PdfPageCanvasShouldUseVerticalGlyphForStackedText()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
        {
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 20, 60, "、");
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0) { Direction = TextDirection.Stacked }, 40, 60, "、");
        });

        // Assert: both glyphs are in the same font
        var content = Encoding.Latin1.GetString(pdf);
        Assert.Contains("<0001> Tj", content, StringComparison.Ordinal);
        Assert.Contains("<0002> Tj", content, StringComparison.Ordinal);
        Assert.Equal("、、", TestHelper.GetPageText(pdf, 1));
    }

    [Fact]
    public void PdfDocumentWriterShouldWriteWidthOfMissingGlyph()
    {
        // Act: the glyph of the letter "z" is not in the font
        var pdf = WritePdf(compress: false, font: File.ReadAllBytes(AssetPath("OysterTestCompactFont.otf")), draw: static (page, font) =>
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 0, 60, "zA"));

        // Assert: the missing glyph is not copied as a letter
        var content = Encoding.Latin1.GetString(pdf);
        Assert.Contains("/W [0 [500 600]]", content, StringComparison.Ordinal);
        Assert.Contains("1 beginbfchar\n<0001> <0041>\nendbfchar", content, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocumentWriterShouldWriteFractionalWidths()
    {
        // Arrange
        var font = TrueTypeFont.Load(IpaExGothic.Value);
        var expected = String.Join(' ', "iあA".Select(x => (font.GetAdvanceWidth(font.GetGlyphId(x)) / 2.048d).ToString("0.###", CultureInfo.InvariantCulture)));

        // Act
        var pdf = WritePdf(compress: false, draw: static (page, font) =>
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 0, 60, "iあA"));

        // Assert
        Assert.Contains($"/W [1 [{expected}]]", Encoding.Latin1.GetString(pdf), StringComparison.Ordinal);
        Assert.Contains('.', expected);
    }

    [Theory]
    [InlineData("O #(あ)/é%~!", "O_#23#28#E3#81#82#29#2F#C3#A9#25~!")]
    [InlineData("<[{}]>!~#%/", "#3C#5B#7B#7D#5D#3E!~#23#25#2F")]
    public void PdfDocumentWriterShouldEscapeFontName(string value, string expected)
    {
        // Arrange: the name for Windows is replaced by one of the same length
        var data = IpaExGothic.Value.ToArray();
        var name = TestHelper.FindFontTable(data, "name");
        var original = Encoding.BigEndianUnicode.GetBytes("IPAexGothic");
        for (var index = name.IndexOf(original); index >= 0; index = name.IndexOf(original))
        {
            Encoding.BigEndianUnicode.GetBytes(value, name[index..]);
        }

        // Act
        var pdf = WritePdf(compress: false, font: data, draw: static (page, font) =>
            page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 0, 60, "A"));

        // Assert
        var content = Encoding.Latin1.GetString(pdf);
        Assert.Equal(3, content.Split($"+{expected} ").Length - 1);
    }

    [Fact]
    public void PdfDocumentWriterShouldReportNameOfBrokenFont()
    {
        // Arrange: the letter is made of a glyph which is not in the font
        var data = IpaExGothic.Value.ToArray();
        var font = TrueTypeFont.Load(data);
        data.AsSpan().Overlaps(font.GetGlyphData(font.GetGlyphId('A')), out var offset);
        WriteWords(data.AsSpan(offset), 0xFFFF, 0, 0, 0, 0, 0, 0xFFFF);

        // Act
        var ex = Assert.Throws<InvalidDataException>(() => WritePdf(false, static (page, font) => page.ShowText(new PdfTextStyle(font, 12, PdfColor.Black, 0), 20, 60, "A"), data));

        // Assert
        Assert.Equal("Invalid font data. name=[IPAexGothic]", ex.Message);
    }

    [Fact]
    public void PdfDocumentWriterShouldNotEmbedUnusedFont()
    {
        // Act
        var pdf = WritePdf(compress: false, draw: static (page, _) =>
            page.FillRect(PdfColor.Black, 10, 10, 10, 10));

        // Assert
        Assert.DoesNotContain("/FontFile2", Encoding.Latin1.GetString(pdf), StringComparison.Ordinal);
        Assert.Equal(1, TestHelper.GetPageCount(pdf));
    }

    //--------------------------------------------------------------------------------
    // Images
    //--------------------------------------------------------------------------------

    [Fact]
    public void PngDecoderShouldDecodeInterlacedRgba()
    {
        // Arrange
        static byte[] Pixel(int x, int y) => [(byte)(x * 40), (byte)(y * 40), 7, (byte)(255 - (x * 10))];
        var png = BuildPng(5, 4, colorType: 6, depth: 8, interlaced: true, Pixel);

        // Act
        var image = PngDecoder.Decode(png);

        // Assert
        Assert.Equal(3, image.Colors);
        Assert.NotNull(image.Alpha);
        for (var y = 0; y < 4; y++)
        {
            for (var x = 0; x < 5; x++)
            {
                var i = (y * 5) + x;
                var expected = Pixel(x, y);
                Assert.Equal(expected[..3], image.Color.AsSpan(i * 3, 3).ToArray());
                Assert.Equal(expected[3], image.Alpha[i]);
            }
        }
    }

    [Fact]
    public void PngDecoderShouldDecodeSplitIdatChunks()
    {
        // Arrange
        static byte[] Pixel(int x, int y) => [(byte)(x * 40), (byte)(y * 40), 7];
        var single = BuildPng(8, 8, colorType: 2, depth: 8, interlaced: false, Pixel);
        var split = BuildPng(8, 8, colorType: 2, depth: 8, interlaced: false, Pixel, idatChunks: 3);

        // Act
        var expected = PngDecoder.Decode(single);
        var actual = PngDecoder.Decode(split);

        // Assert
        Assert.Equal(expected.Width, actual.Width);
        Assert.Equal(expected.Color, actual.Color);
        Assert.Null(actual.Alpha);
    }

    [Fact]
    public void PngDecoderShouldDownconvertSixteenBitSamples()
    {
        // Arrange
        var png = BuildPng(1, 1, colorType: 0, depth: 16, interlaced: false, static (_, _) => [0xAB, 0xCD]);

        // Act
        var image = PngDecoder.Decode(png);

        // Assert
        Assert.Equal(1, image.Colors);
        Assert.Equal(0xAB, image.Color[0]);
        Assert.Null(image.Alpha);
    }

    [Fact]
    public void PngDecoderShouldApplyPaletteTransparency()
    {
        // Arrange
        var png = BuildPng(2, 1, colorType: 3, depth: 8, interlaced: false, static (x, _) => [(byte)x], palette: [255, 0, 0, 0, 0, 255], transparency: [0]);

        // Act
        var image = PngDecoder.Decode(png);

        // Assert
        Assert.Equal(new byte[] { 255, 0, 0, 0, 0, 255 }, image.Color);
        Assert.Equal(new byte[] { 0, 255 }, image.Alpha);
    }

    [Theory]
    [InlineData(SKPngEncoderFilterFlags.Sub)]
    [InlineData(SKPngEncoderFilterFlags.Up)]
    [InlineData(SKPngEncoderFilterFlags.Avg)]
    [InlineData(SKPngEncoderFilterFlags.Paeth)]
    public void PngDecoderShouldApplyRowFilter(SKPngEncoderFilterFlags filter)
    {
        // Arrange
        static byte[] Pixel(int i) => [(byte)(i * 37), (byte)(i * i), (byte)(i * 101), (byte)(i | 1)];
        var pixels = Enumerable.Range(0, 7 * 5).SelectMany(Pixel).ToArray();
        using var bitmap = new SKBitmap(new SKImageInfo(7, 5, SKColorType.Rgba8888, SKAlphaType.Unpremul));
        pixels.CopyTo(bitmap.GetPixelSpan());
        using var pixmap = bitmap.PeekPixels();
        using var data = pixmap.Encode(new SKPngEncoderOptions(filter, 6))!;

        // Act
        var image = PngDecoder.Decode(data.ToArray());

        // Assert
        Assert.Equal(pixels.Chunk(4).SelectMany(static x => x[..3]), image.Color);
        Assert.Equal(pixels.Chunk(4).Select(static x => x[3]), image.Alpha);
    }

    [Theory]
    [InlineData(1, "A580", "FF00FF0000FF00FFFF")]
    [InlineData(2, "1BC0", "0055AAFFFF")]
    [InlineData(4, "08F0", "0088FF")]
    public void PngDecoderShouldReadPackedSamples(int depth, string row, string expected)
    {
        // Arrange
        var samplesPerByte = 8 / depth;
        var bytes = Convert.FromHexString(row);
        var png = BuildPng(expected.Length / 2, 1, colorType: 0, depth, interlaced: false, (x, _) => x % samplesPerByte == 0 ? [bytes[x / samplesPerByte]] : []);

        // Act
        var image = PngDecoder.Decode(png);

        // Assert
        Assert.Equal(expected, Convert.ToHexString(image.Color));
    }

    [Fact]
    public void PngDecoderShouldReadPackedPaletteWithTransparency()
    {
        // Arrange
        var png = BuildPng(3, 1, colorType: 3, depth: 4, interlaced: false, static (x, _) => x switch { 0 => [0x20], 2 => [0x10], _ => [] }, palette: [1, 2, 3, 4, 5, 6, 7, 8, 9], transparency: [10, 20]);

        // Act
        var image = PngDecoder.Decode(png);

        // Assert: the entries without transparency are opaque
        Assert.Equal(new byte[] { 7, 8, 9, 1, 2, 3, 4, 5, 6 }, image.Color);
        Assert.Equal(new byte[] { 255, 10, 20 }, image.Alpha);
    }

    [Theory]
    [InlineData(8, "1020 3040")]
    [InlineData(16, "10012002 30034004")]
    public void PngDecoderShouldReadGrayWithAlpha(int depth, string pixels)
    {
        // Arrange
        var values = pixels.Split(' ').Select(Convert.FromHexString).ToArray();
        var png = BuildPng(2, 1, colorType: 4, depth, interlaced: false, (x, _) => values[x]);

        // Act
        var image = PngDecoder.Decode(png);

        // Assert
        Assert.Equal(1, image.Colors);
        Assert.Equal("1030", Convert.ToHexString(image.Color));
        Assert.Equal("2040", Convert.ToHexString(image.Alpha!));
    }

    [Theory]
    [InlineData(0, 8, "10 20 30", "0020", "FF00FF")]
    [InlineData(0, 16, "1001 2002 2001", "2002", "FF00FF")]
    [InlineData(2, 8, "010203 010204 090203 010903", "000100020003", "00FFFFFF")]
    public void PngDecoderShouldApplyTransparentColor(int colorType, int depth, string pixels, string transparency, string expected)
    {
        // Arrange
        var values = pixels.Split(' ').Select(Convert.FromHexString).ToArray();
        var png = BuildPng(values.Length, 1, colorType, depth, interlaced: true, (x, _) => values[x], transparency: Convert.FromHexString(transparency));

        // Act
        var image = PngDecoder.Decode(png);

        // Assert
        Assert.Equal(expected, Convert.ToHexString(image.Alpha!));
    }

    [Theory]
    [InlineData(0, 8, null, "/BitsPerComponent 8 /ColorSpace /DeviceGray /Filter /FlateDecode /DecodeParms << /Predictor 15 /Colors 1 /BitsPerComponent 8 /Columns 2 >>")]
    [InlineData(0, 16, "0102", "/BitsPerComponent 16 /ColorSpace /DeviceGray /Mask [258 258] /Filter /FlateDecode /DecodeParms << /Predictor 15 /Colors 1 /BitsPerComponent 16 /Columns 2 >>")]
    [InlineData(2, 8, "000100020003", "/BitsPerComponent 8 /ColorSpace /DeviceRGB /Mask [1 1 2 2 3 3] /Filter /FlateDecode /DecodeParms << /Predictor 15 /Colors 3 /BitsPerComponent 8 /Columns 2 >>")]
    [InlineData(3, 8, null, "/BitsPerComponent 8 /ColorSpace [/Indexed /DeviceRGB 1 <010203040506>] /Filter /FlateDecode /DecodeParms << /Predictor 15 /Colors 1 /BitsPerComponent 8 /Columns 2 >>")]
    public void PdfImageWriterShouldPassPngWithoutDecoding(int colorType, int depth, string? transparency, string expected)
    {
        // Arrange
        var sampleSize = (colorType == 2 ? 3 : 1) * depth / 8;
        var png = BuildPng(2, 3, colorType, depth, interlaced: false, (_, _) => new byte[sampleSize], colorType == 3 ? [1, 2, 3, 4, 5, 6] : null, transparency is null ? null : Convert.FromHexString(transparency), idatChunks: 2);
        using var output = new MemoryStream();
        var writer = new PdfDocumentWriter(output, compress: true);

        // Act
        var image = PdfImageWriter.Write(writer, png);

        // Assert
        Assert.Equal((2, 3), (image.Width, image.Height));
        var text = Encoding.Latin1.GetString(output.ToArray());
        Assert.Contains(expected, text, StringComparison.Ordinal);
        using var inflated = new MemoryStream();
        using (var stream = new ZLibStream(new MemoryStream(Encoding.Latin1.GetBytes(text[(text.IndexOf("stream\n", StringComparison.Ordinal) + "stream\n".Length)..])), CompressionMode.Decompress))
        {
            stream.CopyTo(inflated);
        }

        Assert.Equal(new byte[3 * (1 + (2 * sampleSize))], inflated.ToArray());
    }

    [Fact]
    public void BmpDecoderShouldReadTopDownRows()
    {
        // Arrange: two rows of one pixel
        var bmp = BuildBmp(40, 32, 0, [], [0x00FF0000, 0x000000FF]);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(18), 1);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(22), 2);
        var bottomUp = BmpDecoder.Decode(bmp);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(22), -2);

        // Act
        var topDown = BmpDecoder.Decode(bmp);

        // Assert
        Assert.Equal("0000FFFF0000", Convert.ToHexString(bottomUp.Color));
        Assert.Equal("FF00000000FF", Convert.ToHexString(topDown.Color));
        Assert.Equal((1, 2), (topDown.Width, topDown.Height));
    }

    [Theory]
    [InlineData(1, "A580", "A00000 000000 A00000 000000 000000 A00000 000000 A00000 A00000")]
    [InlineData(4, "01A0", "000000 010000 0A0000")]
    public void BmpDecoderShouldReadPackedPalette(int bitsPerPixel, string row, string expected)
    {
        // Arrange: the red of each entry is its index, or A0 for the second entry of two
        var count = 1 << bitsPerPixel;
        var bmp = BuildBmp(40, 32, 0, [], new uint[count + 1]);
        for (var i = 0; i < count; i++)
        {
            bmp[54 + (i * 4) + 2] = (byte)(bitsPerPixel == 1 ? i * 0xA0 : i);
        }

        var dataOffset = 54 + (count * 4);
        Convert.FromHexString(row).CopyTo(bmp, dataOffset);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(10), dataOffset);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(18), expected.Split(' ').Length);
        BinaryPrimitives.WriteInt16LittleEndian(bmp.AsSpan(28), (short)bitsPerPixel);

        // Act
        var image = BmpDecoder.Decode(bmp);

        // Assert
        Assert.Equal(expected, String.Join(' ', image.Color.Chunk(3).Select(Convert.ToHexString)));
    }

    [Theory]
    [InlineData(8, 1)]
    [InlineData(4, 2)]
    [InlineData(24, 4)]
    [InlineData(2, 0)]
    public void BmpDecoderShouldRejectUnsupportedLayout(int bitsPerPixel, int compression)
    {
        // Arrange
        var bmp = BuildBmp(40, bitsPerPixel, compression, [], [0]);

        // Act / Assert
        Assert.Throws<NotSupportedException>(() => BmpDecoder.Decode(bmp));
    }

    [Fact]
    public void BmpDecoderShouldDecodeTrueColorAndPalette()
    {
        // Arrange
        var bmp24 = Convert.FromBase64String("Qk1OAAAAAAAAADYAAAAoAAAAAwAAAAIAAAABABgAAAAAABgAAADEDgAAxA4AAAAAAAAAAAAAAP////8A/wD/AAAAAAD/AP8A/wAAAAAA");
        var bmp8 = Convert.FromBase64String("Qk1WAAAAAAAAAE4AAAAoAAAAAwAAAAIAAAABAAgAAAAAAAgAAADEDgAAxA4AAAYAAAAGAAAAAP//AP//AAAA/wAA/wD/AAAA/wD/AAAAAAEDAAQCBQA=");
        byte[] expected = [255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 0, 0, 255, 255, 255, 0, 255];

        // Act
        var trueColor = BmpDecoder.Decode(bmp24);
        var palette = BmpDecoder.Decode(bmp8);

        // Assert
        Assert.Equal(expected, trueColor.Color);
        Assert.Equal(expected, palette.Color);
    }

    [Theory]
    [InlineData(32, 0, new uint[] { }, new uint[] { 0x00FF0000, 0x0000FF00, 0x000000FF }, "FF0000 00FF00 0000FF")]
    [InlineData(32, 3, new[] { 0x00FF0000u, 0x0000FF00u, 0x000000FFu }, new uint[] { 0x00FF0000, 0x0000FF00, 0x000000FF }, "FF0000 00FF00 0000FF")]
    [InlineData(32, 3, new[] { 0x000000FFu, 0x0000FF00u, 0x00FF0000u }, new uint[] { 0x000000FF, 0x0000FF00, 0x00FF0000 }, "FF0000 00FF00 0000FF")]
    [InlineData(32, 3, new[] { 0xFF000000u, 0x00FF0000u, 0x0000FF00u }, new uint[] { 0xFF000000, 0x00FF0000, 0x0000FF00 }, "FF0000 00FF00 0000FF")]
    [InlineData(32, 3, new[] { 0x3FF00000u, 0x000FFC00u, 0x000003FFu }, new uint[] { 0x3FF00000, 0x00080000, 0x00000200 }, "FF0000 008000 000080")]
    [InlineData(16, 0, new uint[] { }, new uint[] { 0x7C00, 0x03E0, 0x0010 }, "FF0000 00FF00 000084")]
    [InlineData(16, 3, new[] { 0xF800u, 0x07E0u, 0x001Fu }, new uint[] { 0xF800, 0x0400, 0x0010 }, "FF0000 008200 000084")]
    [InlineData(16, 3, new[] { 0xF800u, 0x07E0u, 0x0000u }, new uint[] { 0xFFFF, 0x0000, 0x001F }, "FFFF00 000000 000000")]
    public void BmpDecoderShouldReadColorMasks(int bitsPerPixel, int compression, uint[] masks, uint[] pixels, string expected)
    {
        // Act
        var image = BmpDecoder.Decode(BuildBmp(40, bitsPerPixel, compression, masks, pixels));

        // Assert
        Assert.Equal(expected, String.Join(' ', image.Color.Chunk(3).Select(Convert.ToHexString)));
        Assert.Null(image.Alpha);
    }

    [Theory]
    [InlineData(124, 32, new[] { 0x000000FFu, 0x0000FF00u, 0x00FF0000u, 0xFF000000u }, new[] { 0x8014283Cu, 0x0000FF0Au }, "3C2814 0AFF00", "8000")]
    [InlineData(124, 32, new[] { 0x00FF0000u, 0x0000FF00u, 0x000000FFu, 0xFF000000u }, new[] { 0x8014283Cu, 0x0000FF0Au }, "14283C 00FF0A", "8000")]
    [InlineData(124, 32, new[] { 0xFF000000u, 0x00FF0000u, 0x0000FF00u, 0x000000FFu }, new[] { 0x8014283Cu, 0x0000FF0Au }, "801428 0000FF", "3C0A")]
    [InlineData(56, 16, new[] { 0x7C00u, 0x03E0u, 0x001Fu, 0x8000u }, new[] { 0xFC00u, 0x03E0u }, "FF0000 00FF00", "FF00")]
    public void BmpDecoderShouldReadAlphaMask(int headerSize, int bitsPerPixel, uint[] masks, uint[] pixels, string expected, string expectedAlpha)
    {
        // Act: the masks are in the header
        var image = BmpDecoder.Decode(BuildBmp(headerSize, bitsPerPixel, 3, masks, pixels));

        // Assert
        Assert.Equal(expected, String.Join(' ', image.Color.Chunk(3).Select(Convert.ToHexString)));
        Assert.Equal(expectedAlpha, Convert.ToHexString(image.Alpha!));
    }

    [Fact]
    public void BmpDecoderShouldRejectImageLargerThanData()
    {
        // Arrange
        var bmp = BuildBmp(40, 32, 0, [], [0, 0]);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(22), 1000);

        // Act / Assert
        Assert.Throws<InvalidDataException>(() => BmpDecoder.Decode(bmp));
    }

    // The pixels are in one row
    private static byte[] BuildBmp(int headerSize, int bitsPerPixel, int compression, uint[] masks, uint[] pixels)
    {
        var dataOffset = 14 + Math.Max(headerSize, 40 + (masks.Length * 4));
        var bytesPerPixel = bitsPerPixel / 8;
        var bmp = new byte[dataOffset + (((pixels.Length * bytesPerPixel) + 3) & ~3)];
        "BM"u8.CopyTo(bmp);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(10), dataOffset);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(14), headerSize);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(18), pixels.Length);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(22), 1);
        BinaryPrimitives.WriteInt16LittleEndian(bmp.AsSpan(28), (short)bitsPerPixel);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(30), compression);
        for (var i = 0; i < masks.Length; i++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(bmp.AsSpan(54 + (i * 4)), masks[i]);
        }

        for (var i = 0; i < pixels.Length; i++)
        {
            for (var j = 0; j < bytesPerPixel; j++)
            {
                bmp[dataOffset + (i * bytesPerPixel) + j] = (byte)(pixels[i] >> (j * 8));
            }
        }

        return bmp;
    }

    [Theory]
    [InlineData("FF")]
    [InlineData("FFFF")]
    [InlineData("FFFFFFFFFF")]
    [InlineData("FF00")]
    public void PdfImageWriterShouldSkipFillBytesOfJpeg(string value)
    {
        // Arrange: a comment and the frame header, with fill bytes before the markers
        var fill = Convert.FromHexString(value);
        byte[] jpeg = [0xFF, 0xD8, .. fill, 0xFF, 0xFE, 0, 4, 1, 2, .. fill, 0xFF, 0xC0, 0, 11, 8, 0, 3, 0, 5, 1, 1, 0x11, 0, 0xFF, 0xD9];
        using var output = new MemoryStream();
        var writer = new PdfDocumentWriter(output, compress: true);

        // Act
        var image = PdfImageWriter.Write(writer, jpeg);

        // Assert
        Assert.Equal((5, 3), (image.Width, image.Height));
        Assert.Contains("/ColorSpace /DeviceGray", Encoding.Latin1.GetString(output.ToArray()), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(0xC0, 1, false, "/DeviceGray /Filter")]
    [InlineData(0xC0, 3, false, "/DeviceRGB /Filter")]
    [InlineData(0xC0, 3, true, "/DeviceRGB /Filter")]
    [InlineData(0xC2, 3, false, "/DeviceRGB /Filter")]
    [InlineData(0xC0, 4, false, "/DeviceCMYK /Filter")]
    [InlineData(0xC0, 4, true, "/DeviceCMYK /Decode [1 0 1 0 1 0 1 0] /Filter")]
    [InlineData(0xC2, 4, true, "/DeviceCMYK /Decode [1 0 1 0 1 0 1 0] /Filter")]
    public void PdfImageWriterShouldWriteColorSpaceOfJpeg(int frame, int components, bool isAdobe, string expected)
    {
        // Arrange: the Huffman table before the frame header is not a frame
        byte[] adobe = isAdobe ? [0xFF, 0xEE, 0, 14, .. "Adobe"u8, 0, 100, 0, 0, 0, 0, 2] : [];
        byte[] jpeg = [0xFF, 0xD8, .. adobe, 0xFF, 0xC4, 0, 9, 8, 0, 9, 0, 9, 4, 0, 0xFF, (byte)frame, 0, (byte)(8 + (components * 3)), 8, 1, 3, 2, 5, (byte)components, .. new byte[components * 3], 0xFF, 0xD9];
        using var output = new MemoryStream();
        var writer = new PdfDocumentWriter(output, compress: true);

        // Act
        var image = PdfImageWriter.Write(writer, jpeg);

        // Assert
        Assert.Equal((0x205, 0x103), (image.Width, image.Height));
        Assert.Contains($"/BitsPerComponent 8 /ColorSpace {expected} /DCTDecode", Encoding.Latin1.GetString(output.ToArray()), StringComparison.Ordinal);
    }

    [Fact]
    public void GifDecoderShouldDecodeTransparency()
    {
        // Arrange
        var gif = Convert.FromBase64String("R0lGODlhAwACAIIAAP//AAD//wD/AP8A//8AAAAA/wAAAAAAACH5BAEAAAQALAAAAAADAAIAAAgJAAkIKAAgwICAADs=");

        // Act
        var image = GifDecoder.Decode(gif);

        // Assert
        Assert.Equal(new byte[] { 255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 0, 0, 255, 255, 255, 0, 255 }, image.Color);
        Assert.Equal(new byte[] { 0, 255, 255, 255, 255, 255 }, image.Alpha);
    }

    [Fact]
    public void PngDecoderShouldRejectSizeLargerThanData()
    {
        // Arrange
        var png = BuildPng(5, 4, colorType: 6, depth: 8, interlaced: false, static (_, _) => [1, 2, 3, 4]);
        BinaryPrimitives.WriteInt32BigEndian(png.AsSpan(16), 4096);
        BinaryPrimitives.WriteInt32BigEndian(png.AsSpan(20), 4096);
        var allocated = GC.GetAllocatedBytesForCurrentThread();

        // Act
        Assert.Throws<InvalidDataException>(() => PngDecoder.Decode(png));

        // Assert: 128 MB of samples would be needed
        Assert.InRange(GC.GetAllocatedBytesForCurrentThread() - allocated, 0, 1_000_000);
    }

    [Theory]
    [InlineData("FFD8FFFFFFFFFFFF")]
    [InlineData("FFD8FFC0000B0800")]
    [InlineData("FFD8FFFE00040102FFD9")]
    public void PdfImageWriterShouldRejectBrokenJpeg(string value)
    {
        // Arrange
        var jpeg = Convert.FromHexString(value);
        var writer = new PdfDocumentWriter(Stream.Null, compress: true);

        // Act / Assert
        Assert.Throws<InvalidDataException>(() => PdfImageWriter.Write(writer, jpeg));
    }

    [Fact]
    public void PdfImageWriterShouldRejectUnknownFormat()
    {
        // Arrange
        using var output = new MemoryStream();
        var writer = new PdfDocumentWriter(output, compress: true);

        // Act / Assert
        Assert.Throws<NotSupportedException>(() => PdfImageWriter.Write(writer, "RIFF0000WEBP"u8));
    }

    //--------------------------------------------------------------------------------
    // System fonts
    //--------------------------------------------------------------------------------

    [Fact]
    public void SystemFontCatalogShouldResolveFamilyFromDirectory()
    {
        // Arrange
        var directory = Directory.CreateTempSubdirectory("oyster-fonts-");
        try
        {
            File.Copy(TestHelper.IpaExGothicFontPath, Path.Combine(directory.FullName, "ipaexg.ttf"));
            var catalog = new SystemFontCatalog([directory.FullName]);

            // Act
            var regular = catalog.TryResolve("IPAexGothic", false, false, out var face, out var simulateBold, out _);
            var bold = catalog.TryResolve("IPAexGothic", true, false, out _, out var simulateBoldForBold, out _);
            var unknown = catalog.TryResolve("__NoSuchFont__", false, false, out _, out _, out _);

            // Assert
            Assert.True(regular);
            Assert.Equal(0, face.FaceIndex);
            Assert.False(simulateBold);
            Assert.True(bold);
            Assert.True(simulateBoldForBold);
            Assert.False(unknown);
            Assert.Equal(1, catalog.FaceCount);
        }
        finally
        {
            directory.Delete(true);
        }
    }

    [Theory]
    [InlineData("Oyster", false, false, "Regular")]
    [InlineData("Oyster", true, false, "Bold")]
    [InlineData("Oyster", false, true, "Regular")]
    [InlineData("Oyster Light", false, false, "Light")]
    [InlineData("Oyster Light", true, false, "Light")]
    [InlineData("Oyster Black", true, false, "Black")]
    public void SystemFontCatalogShouldPreferNameOfFace(string family, bool bold, bool italic, string expected)
    {
        // Act: the light and black faces are also in the family by the typographic name
        var result = ResolveFace(
            family,
            bold,
            italic,
            ("Black", BuildNamedFont("Oyster Black", "Oyster", 900, isBold: true)),
            ("Bold", BuildNamedFont("Oyster", null, 700, isBold: true)),
            ("Light", BuildNamedFont("Oyster Light", "Oyster", 300)),
            ("LightItalic", BuildNamedFont("Oyster Light", "Oyster", 300, isItalic: true)),
            ("Regular", BuildNamedFont("Oyster", null, 400)));

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData(false, false, false, "A")]
    [InlineData(false, true, false, "B")]
    [InlineData(false, false, true, "C")]
    [InlineData(false, true, true, "B")]
    [InlineData(true, false, false, "A")]
    [InlineData(true, true, false, "B")]
    [InlineData(true, false, true, "C")]
    [InlineData(true, true, true, "B")]
    public void SystemFontCatalogShouldPreferStyle(bool isSelection, bool bold, bool italic, string expected)
    {
        // Act: the style is in the "head" table or in the selection flags of the "OS/2" table, and there is no face for bold italic
        var result = ResolveFace(
            "Oyster",
            bold,
            italic,
            ("A", BuildNamedFont("Oyster", null, 400, isSelection: isSelection)),
            ("B", BuildNamedFont("Oyster", null, 400, isBold: true, isSelection: isSelection)),
            ("C", BuildNamedFont("Oyster", null, 400, isItalic: true, isSelection: isSelection)));

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData(false, "Medium")]
    [InlineData(true, "ExtraBold")]
    public void SystemFontCatalogShouldPreferClosestWeight(bool bold, string expected)
    {
        // Act
        var result = ResolveFace(
            "Oyster",
            bold,
            false,
            ("Black", BuildNamedFont("Oyster Black", "Oyster", 950, isBold: true)),
            ("ExtraBold", BuildNamedFont("Oyster ExtraBold", "Oyster", 750, isBold: true)),
            ("Light", BuildNamedFont("Oyster Light", "Oyster", 250)),
            ("Medium", BuildNamedFont("Oyster Medium", "Oyster", 500)),
            ("SemiBold", BuildNamedFont("Oyster SemiBold", "Oyster", 600, isBold: true)));

        // Assert
        Assert.Equal(expected, result);
    }

    [Fact]
    public void SystemFontCatalogShouldPreferNormalWidth()
    {
        // Act
        var result = ResolveFace(
            "Oyster",
            false,
            false,
            ("Condensed", BuildNamedFont("Oyster Condensed", "Oyster", 400, width: 3)),
            ("Normal", BuildNamedFont("Oyster Book", "Oyster", 400)),
            ("Wide", BuildNamedFont("Oyster Wide", "Oyster", 400, width: 7)));

        // Assert
        Assert.Equal("Normal", result);
    }

    [Theory]
    [InlineData(8, 0xFFFFFFFFu)]
    [InlineData(8, 0x40000001u)]
    [InlineData(8, 0x1FFFFFFFu)]
    [InlineData(56, 0xFFFFFFFFu)]
    [InlineData(56, 0x7FFFFFFFu)]
    public void SystemFontCatalogShouldSkipBrokenFile(int offset, uint value)
    {
        // Arrange: the number of faces of a collection, or the length of the "name" table
        var broken = BuildNamedFont("Oyster", null, 400);
        if (offset == 8)
        {
            "ttcf"u8.CopyTo(broken);
        }

        BinaryPrimitives.WriteUInt32BigEndian(broken.AsSpan(offset), value);

        // Act
        var result = ResolveFace("Oyster", false, false, ("Broken", broken), ("Regular", BuildNamedFont("Oyster", null, 400)));

        // Assert
        Assert.Equal("Regular", result);
    }

    [Fact]
    public void SystemFontCatalogShouldIgnoreTableOutsideFile()
    {
        // Arrange: the offset of the "OS/2" table
        var font = BuildNamedFont("Oyster", null, 400);
        BinaryPrimitives.WriteInt32BigEndian(font.AsSpan(20), Int32.MaxValue);

        // Act
        var result = ResolveFace("Oyster", false, false, ("Regular", font));

        // Assert
        Assert.Equal("Regular", result);
    }

    private static string? ResolveFace(string family, bool bold, bool italic, params (string Name, byte[] Font)[] fonts)
    {
        var directory = Directory.CreateTempSubdirectory("oyster-fonts-");
        try
        {
            foreach (var (name, font) in fonts)
            {
                File.WriteAllBytes(Path.Combine(directory.FullName, $"{name}.ttf"), font);
            }

            return new SystemFontCatalog([directory.FullName]).TryResolve(family, bold, italic, out var face, out _, out _) ? Path.GetFileNameWithoutExtension(face.Path) : null;
        }
        finally
        {
            directory.Delete(true);
        }
    }

    // Only the tables which are read for the catalog
    private static byte[] BuildNamedFont(string family, string? typographicFamily, int weight, bool isBold = false, int width = 5, bool isItalic = false, bool isSelection = false)
    {
        var os2 = new byte[78];
        WriteWords(os2.AsSpan(4), weight, width);
        var head = new byte[54];
        if (isSelection)
        {
            WriteWords(os2.AsSpan(62), (isBold ? 0x20 : 0) | (isItalic ? 0x01 : 0));
        }
        else
        {
            WriteWords(head.AsSpan(44), (isBold ? 1 : 0) | (isItalic ? 2 : 0));
        }

        (int Id, string Value)[] names = [(1, family), .. typographicFamily is null ? [] : new[] { (16, typographicFamily) }];
        var name = new byte[6 + (names.Length * 12) + (names.Sum(static x => x.Value.Length) * 2)];
        WriteWords(name, 0, names.Length, 6 + (names.Length * 12));
        var offset = 0;
        for (var i = 0; i < names.Length; i++)
        {
            var value = Encoding.BigEndianUnicode.GetBytes(names[i].Value);
            WriteWords(name.AsSpan(6 + (i * 12)), 3, 1, 0x409, names[i].Id, value.Length, offset);
            value.CopyTo(name.AsSpan(6 + (names.Length * 12) + offset));
            offset += value.Length;
        }

        using var output = new MemoryStream();
        output.Write([0, 1, 0, 0, 0, 3, 0, 0, 0, 0, 0, 0]);
        var position = 12 + (3 * 16);
        foreach (var (tag, table) in new[] { ("OS/2", os2), ("head", head), ("name", name) })
        {
            var record = new byte[16];
            Encoding.ASCII.GetBytes(tag, record);
            BinaryPrimitives.WriteInt32BigEndian(record.AsSpan(8), position);
            BinaryPrimitives.WriteInt32BigEndian(record.AsSpan(12), table.Length);
            output.Write(record);
            position += table.Length;
        }

        output.Write([.. os2, .. head, .. name]);
        return output.ToArray();
    }

    //--------------------------------------------------------------------------------
    // Helper
    //--------------------------------------------------------------------------------

    private static string AssetPath(string fileName) => Path.Combine(AppContext.BaseDirectory, "Assets", fileName);

    private static void WriteWords(Span<byte> destination, params ReadOnlySpan<int> values)
    {
        for (var i = 0; i < values.Length; i++)
        {
            BinaryPrimitives.WriteUInt16BigEndian(destination[(i * 2)..], (ushort)values[i]);
        }
    }

    private static byte[] WritePdf(bool compress, Action<PdfPageCanvas, TrueTypeFont> draw, byte[]? font = null)
    {
        using var output = new MemoryStream();
        var writer = new PdfDocumentWriter(output, compress);
        var page = writer.BeginPage(200, 100);
        draw(page, TrueTypeFont.Load(font ?? IpaExGothic.Value));
        writer.EndPage(page);
        writer.Close();
        return output.ToArray();
    }

    // The content of the page is the first stream
    private static string GetContent(byte[] pdf)
    {
        var text = Encoding.Latin1.GetString(pdf);
        var start = text.IndexOf("stream\n", StringComparison.Ordinal) + "stream\n".Length;
        return text[start..text.IndexOf("\nendstream", StringComparison.Ordinal)];
    }

    // Wraps a single sfnt into a collection with the given number of faces sharing the same tables
    private static byte[] BuildCollection(byte[] sfnt, int faces)
    {
        int numTables = BinaryPrimitives.ReadUInt16BigEndian(sfnt.AsSpan(4));
        var directorySize = 12 + (numTables * 16);
        var headerSize = 12 + (faces * 4);
        var shift = headerSize + (faces * directorySize) - directorySize;
        var result = new byte[headerSize + (faces * directorySize) + sfnt.Length - directorySize];
        "ttcf"u8.CopyTo(result);
        BinaryPrimitives.WriteUInt32BigEndian(result.AsSpan(4), 0x00010000);
        BinaryPrimitives.WriteUInt32BigEndian(result.AsSpan(8), (uint)faces);
        for (var face = 0; face < faces; face++)
        {
            var faceOffset = headerSize + (face * directorySize);
            BinaryPrimitives.WriteUInt32BigEndian(result.AsSpan(12 + (face * 4)), (uint)faceOffset);
            sfnt.AsSpan(0, directorySize).CopyTo(result.AsSpan(faceOffset));
            for (var table = 0; table < numTables; table++)
            {
                var record = result.AsSpan(faceOffset + 12 + (table * 16) + 8);
                BinaryPrimitives.WriteUInt32BigEndian(record, BinaryPrimitives.ReadUInt32BigEndian(record) + (uint)shift);
            }
        }

        sfnt.AsSpan(directorySize).CopyTo(result.AsSpan(headerSize + (faces * directorySize)));
        return result;
    }

    // Minimal PNG encoder (filter 0, optional Adam7); CRCs are not validated by the decoder
    private static byte[] BuildPng(int width, int height, int colorType, int depth, bool interlaced, Func<int, int, byte[]> pixel, byte[]? palette = null, byte[]? transparency = null, int idatChunks = 1)
    {
        using var raw = new MemoryStream();
        void Rows(IEnumerable<int> xs, IEnumerable<int> ys)
        {
            var columns = xs.ToList();
            foreach (var y in ys)
            {
                raw.WriteByte(0);
                foreach (var x in columns)
                {
                    raw.Write(pixel(x, y));
                }
            }
        }

        if (interlaced)
        {
            foreach (var (x0, y0, dx, dy) in new[] { (0, 0, 8, 8), (4, 0, 8, 8), (0, 4, 4, 8), (2, 0, 4, 4), (0, 2, 2, 4), (1, 0, 2, 2), (0, 1, 1, 2) })
            {
                var xs = Enumerable.Range(0, width).Where(x => (x >= x0) && ((x - x0) % dx == 0)).ToList();
                var ys = Enumerable.Range(0, height).Where(y => (y >= y0) && ((y - y0) % dy == 0)).ToList();
                if ((xs.Count > 0) && (ys.Count > 0))
                {
                    Rows(xs, ys);
                }
            }
        }
        else
        {
            Rows(Enumerable.Range(0, width), Enumerable.Range(0, height));
        }

        using var compressed = new MemoryStream();
        using (var z = new ZLibStream(compressed, CompressionLevel.Optimal, leaveOpen: true))
        {
            raw.Position = 0;
            raw.CopyTo(z);
        }

        using var png = new MemoryStream();
        png.Write([0x89, (byte)'P', (byte)'N', (byte)'G', 0x0D, 0x0A, 0x1A, 0x0A]);

        var header = new byte[13];
        BinaryPrimitives.WriteUInt32BigEndian(header, (uint)width);
        BinaryPrimitives.WriteUInt32BigEndian(header.AsSpan(4), (uint)height);
        header[8] = (byte)depth;
        header[9] = (byte)colorType;
        header[12] = interlaced ? (byte)1 : (byte)0;
        Chunk("IHDR", header);
        if (palette is not null)
        {
            Chunk("PLTE", palette);
        }

        if (transparency is not null)
        {
            Chunk("tRNS", transparency);
        }

        var idat = compressed.ToArray();
        var chunkSize = (idat.Length + (idatChunks - 1)) / idatChunks;
        for (var offset = 0; offset < idat.Length; offset += chunkSize)
        {
            Chunk("IDAT", idat.AsSpan(offset, Math.Min(chunkSize, idat.Length - offset)));
        }

        Chunk("IEND", []);
        return png.ToArray();

        void Chunk(string type, ReadOnlySpan<byte> data)
        {
            Span<byte> length = stackalloc byte[4];
            BinaryPrimitives.WriteUInt32BigEndian(length, (uint)data.Length);
            png.Write(length);
            png.Write(Encoding.ASCII.GetBytes(type));
            png.Write(data);
#pragma warning disable IDE0230
            png.Write([0, 0, 0, 0]);
#pragma warning restore IDE0230
        }
    }
}
