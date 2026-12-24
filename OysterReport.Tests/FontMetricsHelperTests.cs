namespace OysterReport.Tests;

using System.Buffers.Binary;

using OysterReport.Internal.Pdf;

public sealed class FontMetricsHelperTests
{
    //--------------------------------------------------------------------------------
    // Guard
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void MeasureShouldReturnNullForNullOrWhitespaceFontName(string? fontName)
    {
        // Act
        var result = FontMetricsHelper.Measure(fontName!, 11d, new ReportRenderOption());

        // Assert
        Assert.Null(result);
    }

    [Theory]
    [InlineData(0d)]
    [InlineData(-1d)]
    [InlineData(-100d)]
    public void MeasureShouldReturnNullForNonPositiveFontSize(double fontSize)
    {
        // Act
        var result = FontMetricsHelper.Measure("Arial", fontSize, new ReportRenderOption());

        // Assert
        Assert.Null(result);
    }

    [Fact]
    public void MeasureShouldReturnNullForUnknownFont()
    {
        // Act
        var result = FontMetricsHelper.Measure("__NonExistentFont__XYZ__", 11d, new ReportRenderOption());

        // Assert
        Assert.Null(result);
    }

    //--------------------------------------------------------------------------------
    // Known fonts
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("ＭＳ Ｐゴシック", 11d, 8, 46, 13.5d, 102)]
    [InlineData("MS PGothic", 9d, 6, 38, 11.25d, 85)]
    [InlineData("游ゴシック", 11d, 8, 51, 18.75d, 154)]
    [InlineData("Yu Gothic Light", 10d, 7, 45, 16.5d, 140)]
    [InlineData("メイリオ", 11d, 9, 57, 18.75d, 152)]
    [InlineData("Meiryo UI", 10d, 8, 52, 14.25d, 118)]
    [InlineData("Yu Gothic UI", 11d, 8, 50, 16.5d, 138)]
    [InlineData("calibri", 11d, 7, 47, 15d, 121)]
    [InlineData("Aptos Narrow", 11d, 7, 47, 15d, 127)]
    [InlineData("Arial", 10d, 7, 46, 12.75d, 103)]
    [InlineData("Times New Roman", 12d, 8, 50, 15.75d, 126)]
    public void MeasureShouldReturnExcelMetricsWithoutFontFile(string fontName, double fontSize, int maxDigitWidth, int printMaxDigitWidth, double rowHeight, int printRowHeight)
    {
        // Act
        var result = FontMetricsHelper.Measure(fontName, fontSize, new ReportRenderOption { UseSystemFonts = false });

        // Assert
        Assert.NotNull(result);
        Assert.Equal((maxDigitWidth, printMaxDigitWidth, rowHeight, printRowHeight), (result.MaxDigitWidth, result.PrintMaxDigitWidth, result.RowHeight, result.PrintRowHeight));
    }

    //--------------------------------------------------------------------------------
    // Line
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(92, false, 79, 13, 92)]
    [InlineData(32, false, 27, 5, 32)]
    [InlineData(32, true, 27, 5, 32)]
    public void DesignShouldRoundHalfOfAscentDown(int pixelSize, bool isEmboldened, int ascent, int descent, int height)
    {
        // Arrange
        var font = StandardFontTable.FindFont("ＭＳ ゴシック")!;

        // Act
        var result = (isEmboldened ? font.Bold : font.Regular).Measure(pixelSize);

        // Assert
        Assert.Equal((ascent, descent, height), (result.Ascent, result.Descent, result.Ascent + result.Descent));
    }

    [Theory]
    [InlineData("ＭＳ ゴシック", 92, 81)]
    [InlineData("ＭＳ ゴシック", 117, 103)]
    [InlineData("ＭＳ ゴシック", 600, 525)]
    [InlineData("メイリオ", 92, 99)]
    [InlineData("メイリオ", 600, 646)]
    [InlineData("游ゴシック", 83, 84)]
    [InlineData("游ゴシック", 600, 601)]
    [InlineData("Arial", 63, 58)]
    [InlineData("Arial", 88, 82)]
    [InlineData("Arial", 200, 185)]
    [InlineData("Arial", 600, 553)]
    [InlineData("Times New Roman", 75, 68)]
    [InlineData("Times New Roman", 117, 107)]
    public void DesignShouldRoundUpAscentOfRotatedText(string fontName, int pixelSize, int expected)
    {
        // Act
        var result = StandardFontTable.FindFont(fontName)!.Regular.MeasureRotatedAscent(pixelSize);

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("ＭＳ ゴシック", 15, false, 1)]
    [InlineData("ＭＳ ゴシック", 64, false, 5)]
    [InlineData("ＭＳ ゴシック", 64, true, 2)]
    [InlineData("ＭＳ ゴシック", 2, false, 1)]
    [InlineData("ＭＳ 明朝", 80, false, 2)]
    [InlineData("Verdana", 80, false, 5)]
    [InlineData("Verdana", 80, true, 4)]
    [InlineData("メイリオ", 48, false, 2)]
    [InlineData("メイリオ", 48, true, 2)]
    [InlineData("Calibri", 48, false, 3)]
    [InlineData("Calibri", 48, true, 3)]
    [InlineData("Arial", 48, true, 2)]
    public void DesignShouldLimitUnderlineToDescent(string fontName, int pixelSize, bool isDouble, int expected)
    {
        // Act
        var result = StandardFontTable.FindFont(fontName)!.Regular.MeasureUnderline(pixelSize, isDouble);

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("ＭＳ ゴシック", 15, 13, 2, 18)]
    [InlineData("游ゴシック", 15, 17, 7, 25)]
    [InlineData("游ゴシック", 48, 54, 22, 76)]
    public void ScreenLineShouldFollowFont(string fontName, int pixelSize, int baseline, int low, int height)
    {
        // Arrange
        var design = StandardFontTable.FindFont(fontName)!.Regular;

        // Act
        var result = FontLineMetrics.CreateScreen(design.Measure(pixelSize), pixelSize);

        // Assert
        Assert.Equal(new FontLineMetrics(baseline, low, height), result);
    }

    [Theory]
    [InlineData("ＭＳ ゴシック", 92, 81, 13, 102)]
    [InlineData("游ゴシック", 92, 105, 41, 154)]
    [InlineData("メイリオ", 92, 98, 46, 152)]
    [InlineData("Arial", 92, 86, 19, 113)]
    [InlineData("Arial", 600, 563, 127, 700)]
    [InlineData("Times New Roman", 400, 373, 87, 469)]
    [InlineData("Times New Roman", 600, 560, 130, 703)]
    [InlineData("游ゴシック", 500, 571, 221, 801)]
    [InlineData("游ゴシック", 600, 687, 266, 963)]
    [InlineData("游ゴシック", 800, 918, 356, 1286)]
    [InlineData("游明朝", 600, 691, 266, 965)]
    public void LineShouldFollowFont(string fontName, int pixelSize, int baseline, int low, int height)
    {
        // Arrange
        var design = StandardFontTable.FindFont(fontName)!.Regular;

        // Act
        var result = FontLineMetrics.CreatePrint(design.Measure(pixelSize), pixelSize, design.IsEastAsian);

        // Assert
        Assert.Equal(new FontLineMetrics(baseline, low, height), result);
    }

    //--------------------------------------------------------------------------------
    // Font files
    //--------------------------------------------------------------------------------

    [Fact]
    public void MeasureShouldCalculateMetricsFromFontFile()
    {
        // Act
        var result = MeasureFontFile(File.ReadAllBytes(TestHelper.IpaExGothicFontPath), 11d);

        // Assert
        Assert.Equal(new StandardFontMetrics(9, 58, 14.25d, 109, 3, 18, 25), result);
    }

    [Theory]
    [InlineData(-100, false, 9)]
    [InlineData(-400, false, 4)]
    [InlineData(-400, true, 4)]
    public void DesignShouldReadUnderlineOfFontFile(int position, bool isDouble, int expected)
    {
        // Arrange
        var font = File.ReadAllBytes(TestHelper.IpaExGothicFontPath);
        BinaryPrimitives.WriteInt16BigEndian(TestHelper.FindFontTable(font, "post")[8..], (short)position);
        BinaryPrimitives.WriteInt16BigEndian(TestHelper.FindFontTable(font, "post")[10..], 200);

        // Act
        var result = FontDesign.Create(TrueTypeFont.Load(font)).MeasureUnderline(92, isDouble);

        // Assert
        Assert.Equal(expected, result);
    }

    [Fact]
    public void MeasureShouldPreferDeviceMetricsOfFontFile()
    {
        // Arrange
        var font = AddTables(File.ReadAllBytes(TestHelper.IpaExGothicFontPath), ("VDMX", CreateDeviceHeights((15, 12, -5), (92, 70, -20))), ("hdmx", CreateDeviceWidths(12239, (15, 6), (92, 50))));

        // Act
        var result = MeasureFontFile(font, 11d);

        // Assert
        Assert.Equal(new StandardFontMetrics(6, 50, 15.75d, 100, 5, 20, 50), result);
    }

    [Fact]
    public void MeasureShouldIgnoreBrokenDeviceMetrics()
    {
        // Arrange
        var font = AddTables(File.ReadAllBytes(TestHelper.IpaExGothicFontPath), ("VDMX", [0, 0, 0, 1, 0, 1, 1, 1, 1, 1, 0, 200]));

        // Act
        var result = MeasureFontFile(font, 11d);

        // Assert
        Assert.Equal(new StandardFontMetrics(9, 58, 14.25d, 109, 3, 18, 25), result);
    }

    private static StandardFontMetrics? MeasureFontFile(byte[] font, double fontSize)
    {
        var directory = Directory.CreateTempSubdirectory("oyster-metrics-");
        try
        {
            File.WriteAllBytes(Path.Combine(directory.FullName, "font.ttf"), font);
            return FontMetricsHelper.Measure("IPAexGothic", fontSize, new ReportRenderOption { UseSystemFonts = false, FontDirectories = [directory.FullName] });
        }
        finally
        {
            directory.Delete(true);
        }
    }

    private static byte[] AddTables(byte[] font, params (string Tag, byte[] Data)[] tables)
    {
        int count = BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(4));
        var directorySize = 12 + (count * 16);
        var shift = tables.Length * 16;
        var result = new List<byte>([.. font.AsSpan(0, directorySize), .. new byte[shift], .. font.AsSpan(directorySize)]);
        var offsets = tables.Select(x =>
        {
            var offset = result.Count;
            result.AddRange(x.Data);
            return offset;
        }).ToList();

        var bytes = result.ToArray();
        BinaryPrimitives.WriteUInt16BigEndian(bytes.AsSpan(4), (ushort)(count + tables.Length));
        for (var i = 0; i < count; i++)
        {
            var offset = bytes.AsSpan(12 + (i * 16) + 8);
            BinaryPrimitives.WriteUInt32BigEndian(offset, BinaryPrimitives.ReadUInt32BigEndian(offset) + (uint)shift);
        }

        for (var i = 0; i < tables.Length; i++)
        {
            var record = bytes.AsSpan(directorySize + (i * 16));
            Encoding.ASCII.GetBytes(tables[i].Tag, record);
            BinaryPrimitives.WriteUInt32BigEndian(record[8..], (uint)offsets[i]);
            BinaryPrimitives.WriteUInt32BigEndian(record[12..], (uint)tables[i].Data.Length);
        }

        return bytes;
    }

    private static byte[] CreateDeviceHeights(params (int Size, int Max, int Min)[] heights)
    {
        using var stream = new MemoryStream();
        WriteWords(stream, 0, 2, 2);
        stream.Write([0, 1, 1, 1]);
        stream.Write([1, 1, 1, 1]);
        WriteWords(stream, 18, 28);
        WriteWords(stream, 1, 0, heights[0].Size, 99, -99);
        WriteWords(stream, heights.Length, 0);
        foreach (var (size, max, min) in heights)
        {
            WriteWords(stream, size, max, min);
        }

        return stream.ToArray();
    }

    private static byte[] CreateDeviceWidths(int glyphCount, params (int Size, int Width)[] widths)
    {
        using var stream = new MemoryStream();
        WriteWords(stream, 0, widths.Length, 0, glyphCount + 2);
        foreach (var (size, width) in widths)
        {
            stream.Write([(byte)size, (byte)width]);
            stream.Write(Enumerable.Repeat((byte)width, glyphCount).ToArray());
        }

        return stream.ToArray();
    }

    private static void WriteWords(MemoryStream stream, params int[] values)
    {
        foreach (var value in values)
        {
            stream.Write([(byte)(value >> 8), (byte)value]);
        }
    }
}
