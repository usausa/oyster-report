namespace OysterReport.Internal;

using OysterReport.Internal.Pdf;

internal sealed record FontDesign(int UnitsPerEm, int Ascent, int Descent, int ExternalLeading, int MaxDigitWidth, int SpaceWidth, int UnderlineTop, int UnderlineThickness, bool IsEastAsian)
{
    public const int RotatedPrecision = 16;

    private const int AnsiCharacterSet = 1;
    private const int DoubleUnderlineSpan = 3;
    private const int MaxUnderlineRatio = 4;
    private const int RotatedMarginRatio = 64;

    private const uint EastAsianCodePages = 0x003E0000;

    public bool IsEmboldened { get; init; }

    private DeviceHeight[] DeviceHeights { get; init; } = [];

    private DeviceWidth[] DeviceWidths { get; init; } = [];

    public static FontDesign Create(TrueTypeFont font)
    {
        var hhea = font.GetTable("hhea");
        int ascent = TrueTypeFont.S16(hhea, 4);
        var descent = -TrueTypeFont.S16(hhea, 6);
        var leading = (int)TrueTypeFont.S16(hhea, 8);

        var os2 = font.GetTable("OS/2");
        if (os2.Length >= 78)
        {
            int winAscent = TrueTypeFont.U16(os2, 74);
            int winDescent = TrueTypeFont.U16(os2, 76);
            leading -= winAscent + winDescent - (ascent + descent);
            ascent = winAscent;
            descent = winDescent;
        }

        var digitWidth = 0;
        for (var ch = '0'; ch <= '9'; ch++)
        {
            digitWidth = Math.Max(digitWidth, font.GetAdvanceWidth(font.GetGlyphId(ch)));
        }

        var isEastAsian = (os2.Length >= 86) && ((TrueTypeFont.U32(os2, 78) & EastAsianCodePages) != 0);
        var design = new FontDesign(font.UnitsPerEm, ascent, descent, Math.Max(0, leading), digitWidth, font.GetAdvanceWidth(font.GetGlyphId(' ')), -font.UnderlinePosition, font.UnderlineThickness, isEastAsian);
        try
        {
            return design with
            {
                DeviceHeights = ReadDeviceHeights(font.GetTable("VDMX")),
                DeviceWidths = ReadDeviceWidths(font, font.GetTable("hdmx"))
            };
        }
        catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException)
        {
            return design;
        }
    }

    private static DeviceHeight[] ReadDeviceHeights(ReadOnlySpan<byte> table)
    {
        if (table.IsEmpty)
        {
            return [];
        }

        int ratioCount = TrueTypeFont.U16(table, 4);
        for (var i = 0; i < ratioCount; i++)
        {
            var ratio = table.Slice(6 + (i * 4), 4);
            if ((ratio[0] != AnsiCharacterSet) || !IsSquareRatio(ratio[1], ratio[2], ratio[3]))
            {
                continue;
            }

            int group = TrueTypeFont.U16(table, 6 + (ratioCount * 4) + (i * 2));
            var heights = new DeviceHeight[TrueTypeFont.U16(table, group)];
            for (var j = 0; j < heights.Length; j++)
            {
                var record = group + 4 + (j * 6);
                heights[j] = new DeviceHeight(TrueTypeFont.U16(table, record), TrueTypeFont.S16(table, record + 2), -TrueTypeFont.S16(table, record + 4));
            }

            return heights;
        }

        return [];
    }

    private static bool IsSquareRatio(int x, int startY, int endY) =>
        ((x == 0) && (startY == 0) && (endY == 0)) || ((startY <= x) && (x <= endY));

    private static DeviceWidth[] ReadDeviceWidths(TrueTypeFont font, ReadOnlySpan<byte> table)
    {
        if (table.IsEmpty)
        {
            return [];
        }

        var widths = new DeviceWidth[TrueTypeFont.U16(table, 2)];
        var recordSize = (int)TrueTypeFont.U32(table, 4);
        for (var i = 0; i < widths.Length; i++)
        {
            var record = table.Slice(8 + (i * recordSize), recordSize);
            var advances = record[2..];
            var digitWidth = 0;
            for (var ch = '0'; ch <= '9'; ch++)
            {
                digitWidth = Math.Max(digitWidth, advances[font.GetGlyphId(ch)]);
            }

            widths[i] = new DeviceWidth(record[0], digitWidth, advances[font.GetGlyphId(' ')]);
        }

        return widths;
    }

    public FontPixelMetrics Measure(int pixelSize)
    {
        var height = FindDeviceHeight(pixelSize) ?? new DeviceHeight(pixelSize, -Scale(-Ascent, pixelSize), Scale(Descent, pixelSize));
        var digitWidth = FindDeviceWidth(pixelSize)?.MaxDigitWidth ?? Scale(MaxDigitWidth, pixelSize);
        return new FontPixelMetrics(height.Ascent, height.Descent, Scale(ExternalLeading, pixelSize), IsEmboldened ? digitWidth + 1 : digitWidth);
    }

    public int MeasureRotatedAscent(int pixelSize)
    {
        var ascent = Ascent + (UnitsPerEm / RotatedMarginRatio);
        return (int)Math.Ceiling(Math.Floor(((double)ascent * pixelSize * RotatedPrecision / UnitsPerEm) + 0.5d) / RotatedPrecision);
    }

    public int MeasureSpace(int pixelSize) => FindDeviceWidth(pixelSize)?.SpaceWidth ?? Scale(SpaceWidth, pixelSize);

    public int MeasureUnderline(int pixelSize, bool isDouble)
    {
        var descent = Measure(pixelSize).Descent;
        var thickness = Scale(UnderlineThickness, pixelSize);
        var bottom = Scale(UnderlineTop, pixelSize) + (isDouble ? DoubleUnderlineSpan * thickness : thickness);
        return Math.Max(1, bottom > descent ? descent / MaxUnderlineRatio : thickness);
    }

    private DeviceHeight? FindDeviceHeight(int pixelSize)
    {
        foreach (var height in DeviceHeights)
        {
            if (height.PixelSize == pixelSize)
            {
                return height;
            }
        }

        return null;
    }

    private DeviceWidth? FindDeviceWidth(int pixelSize)
    {
        foreach (var width in DeviceWidths)
        {
            if (width.PixelSize == pixelSize)
            {
                return width;
            }
        }

        return null;
    }

    private int Scale(int value, int pixelSize) =>
        (int)Math.Floor(((double)value * pixelSize / UnitsPerEm) + 0.5d);

    private readonly record struct DeviceHeight(int PixelSize, int Ascent, int Descent);

    private readonly record struct DeviceWidth(int PixelSize, int MaxDigitWidth, int SpaceWidth);
}
