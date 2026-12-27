namespace OysterReport.Internal.Pdf;

using System.Buffers.Binary;
using System.Collections.Concurrent;

internal readonly record struct VariedGlyph(byte[] Data, short LeftSideBearing);

internal sealed class FontVariation
{
    public const int RegularWeight = 400;
    public const int BoldWeight = 700;

    private const uint WeightAxis = 0x77676874;
    private const double FixedScale = 65536d;
    private const int FractionScale = 16384;

    private const int GlyphHeaderLength = 10;
    private const int PhantomPointCount = 4;
    private const int MaxComponentDepth = 16;

    private readonly TrueTypeFont font;
    private readonly int[] coordinates;
    private readonly ConcurrentDictionary<int, VariedGlyph> glyphs = new();

    private FontVariation(TrueTypeFont font, int[] coordinates)
    {
        this.font = font;
        this.coordinates = coordinates;
    }

    //--------------------------------------------------------------------------------
    // Weight
    //--------------------------------------------------------------------------------

    public static bool TryReadWeights(ReadOnlySpan<byte> axes, out int regular, out int bold)
    {
        for (var i = 0; i < ReadAxisCount(axes); i++)
        {
            var axis = GetAxis(axes, i);
            if (TrueTypeFont.U32(axis, 0) == WeightAxis)
            {
                double minimum = ReadFixed(axis, 4), maximum = ReadFixed(axis, 12);
                regular = (int)Math.Clamp(RegularWeight, minimum, maximum);
                bold = (int)Math.Clamp(BoldWeight, minimum, maximum);
                return true;
            }
        }

        regular = RegularWeight;
        bold = BoldWeight;
        return false;
    }

    public static FontVariation? Create(TrueTypeFont font, bool isBold)
    {
        var axes = font.GetTable("fvar");
        var coordinates = new int[ReadAxisCount(axes)];
        for (var i = 0; i < coordinates.Length; i++)
        {
            var axis = GetAxis(axes, i);
            if (TrueTypeFont.U32(axis, 0) == WeightAxis)
            {
                double minimum = ReadFixed(axis, 4), origin = ReadFixed(axis, 8), maximum = ReadFixed(axis, 12);
                var offset = Math.Clamp(isBold ? BoldWeight : RegularWeight, minimum, maximum) - origin;
                coordinates[i] = offset == 0d ? 0 : Round(offset * FractionScale / (offset < 0d ? origin - minimum : maximum - origin));
            }
        }

        MapCoordinates(font.GetTable("avar"), coordinates);
        return Array.TrueForAll(coordinates, static x => x == 0) ? null : new FontVariation(font, coordinates);
    }

    private static int ReadAxisCount(ReadOnlySpan<byte> axes) => TrueTypeFont.U16(axes, 8);

    private static ReadOnlySpan<byte> GetAxis(ReadOnlySpan<byte> axes, int index) =>
        axes[(TrueTypeFont.U16(axes, 4) + (index * TrueTypeFont.U16(axes, 10)))..];

    private static double ReadFixed(ReadOnlySpan<byte> value, int offset) => BinaryPrimitives.ReadInt32BigEndian(value[offset..]) / FixedScale;

    private static void MapCoordinates(ReadOnlySpan<byte> maps, Span<int> coordinates)
    {
        if (maps.IsEmpty)
        {
            return;
        }

        maps = maps[8..];
        for (var axis = 0; axis < coordinates.Length; axis++)
        {
            var coordinate = coordinates[axis];
            int count = TrueTypeFont.U16(maps, 0);
            for (var i = 1; i < count; i++)
            {
                var segment = maps[(2 + ((i - 1) * 4))..];
                int start = TrueTypeFont.S16(segment, 0), end = TrueTypeFont.S16(segment, 4);
                if (coordinate <= end)
                {
                    int first = TrueTypeFont.S16(segment, 2), last = TrueTypeFont.S16(segment, 6);
                    coordinates[axis] = end == start ? last : first + Round((double)(coordinate - start) * (last - first) / (end - start));
                    break;
                }
            }

            maps = maps[(2 + (count * 4))..];
        }
    }

    private static double GetScalar(int coordinate, int start, int peak, int end)
    {
        if ((peak == 0) || (coordinate == peak) || (start > peak) || (peak > end) || ((start < 0) && (end > 0)))
        {
            return 1d;
        }

        if ((coordinate <= start) || (coordinate >= end))
        {
            return 0d;
        }

        return coordinate < peak ? (double)(coordinate - start) / (peak - start) : (double)(end - coordinate) / (end - peak);
    }

    private static int Round(double value) => (int)Math.Floor(value + 0.5d);

    //--------------------------------------------------------------------------------
    // Width
    //--------------------------------------------------------------------------------

    public void AdjustWidths(Span<ushort> widths)
    {
        var table = font.GetTable("HVAR");
        var store = table[(int)TrueTypeFont.U32(table, 4)..];
        var scalars = ReadRegionScalars(store);
        var mapOffset = (int)TrueTypeFont.U32(table, 8);
        var map = mapOffset == 0 ? [] : table[mapOffset..];
        for (var glyphId = 0; glyphId < widths.Length; glyphId++)
        {
            var (group, index) = map.IsEmpty ? (0, glyphId) : ReadDeltaIndex(map, glyphId);
            widths[glyphId] = (ushort)Math.Max(0, widths[glyphId] + Round(ReadDelta(store, scalars, group, index)));
        }
    }

    private double[] ReadRegionScalars(ReadOnlySpan<byte> store)
    {
        var regions = store[(int)TrueTypeFont.U32(store, 2)..];
        int axisCount = TrueTypeFont.U16(regions, 0);
        var scalars = new double[TrueTypeFont.U16(regions, 2)];
        regions = regions[4..];
        for (var i = 0; i < scalars.Length; i++)
        {
            scalars[i] = 1d;
            for (var axis = 0; axis < axisCount; axis++)
            {
                scalars[i] *= GetScalar(coordinates[axis], TrueTypeFont.S16(regions, 0), TrueTypeFont.S16(regions, 2), TrueTypeFont.S16(regions, 4));
                regions = regions[6..];
            }
        }

        return scalars;
    }

    private static (int Group, int Index) ReadDeltaIndex(ReadOnlySpan<byte> map, int glyphId)
    {
        var isLong = map[0] != 0;
        var count = isLong ? (int)TrueTypeFont.U32(map, 2) : TrueTypeFont.U16(map, 2);
        var size = ((map[1] >> 4) & 3) + 1;
        var indexBits = (map[1] & 0x0F) + 1;
        var value = 0u;
        foreach (var part in map.Slice((isLong ? 6 : 4) + (Math.Min(glyphId, count - 1) * size), size))
        {
            value = (value << 8) | part;
        }

        return ((int)(value >> indexBits), (int)(value & ((1u << indexBits) - 1)));
    }

    private static double ReadDelta(ReadOnlySpan<byte> store, double[] scalars, int group, int index)
    {
        if (group >= TrueTypeFont.U16(store, 6))
        {
            return 0d;
        }

        var data = store[(int)TrueTypeFont.U32(store, 8 + (group * 4))..];
        if (index >= TrueTypeFont.U16(data, 0))
        {
            return 0d;
        }

        int format = TrueTypeFont.U16(data, 2);
        int regionCount = TrueTypeFont.U16(data, 4);
        var largeCount = format & 0x7FFF;
        var smallSize = (format & 0x8000) == 0 ? 1 : 2;
        var row = data[(6 + (regionCount * 2) + (index * smallSize * (regionCount + largeCount)))..];
        var delta = 0d;
        for (var i = 0; i < regionCount; i++)
        {
            var size = i < largeCount ? smallSize * 2 : smallSize;
            delta += ReadSigned(row, size) * scalars[TrueTypeFont.U16(data, 6 + (i * 2))];
            row = row[size..];
        }

        return delta;
    }

    private static int ReadSigned(ReadOnlySpan<byte> value, int size) => size switch
    {
        1 => (sbyte)value[0],
        2 => TrueTypeFont.S16(value, 0),
        _ => BinaryPrimitives.ReadInt32BigEndian(value)
    };

    //--------------------------------------------------------------------------------
    // Glyph
    //--------------------------------------------------------------------------------

    public VariedGlyph GetGlyph(int glyphId) => GetGlyph(glyphId, 0);

    private VariedGlyph GetGlyph(int glyphId, int depth)
    {
        if (!glyphs.TryGetValue(glyphId, out var glyph))
        {
            try
            {
                glyph = CreateGlyph(glyphId, depth);
            }
            catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException or OverflowException)
            {
                throw new InvalidDataException($"Invalid font data. name=[{font.PostScriptName}]", ex);
            }

            glyphs[glyphId] = glyph;
        }

        return glyph;
    }

    private VariedGlyph CreateGlyph(int glyphId, int depth)
    {
        var source = font.GetGlyphData(glyphId);
        if (source.Length < GlyphHeaderLength)
        {
            return new VariedGlyph(source.ToArray(), font.GetLeftSideBearing(glyphId));
        }

        if (depth > MaxComponentDepth)
        {
            throw new InvalidDataException($"Corrupted font data. glyph=[{glyphId}]");
        }

        var outline = TrueTypeFont.S16(source, 0) < 0 ? GlyphOutline.ReadComponents(source) : GlyphOutline.ReadContours(source);
        var points = new (double X, double Y)[outline.Points.Length + PhantomPointCount];
        ApplyDeltas(glyphId, outline, points);

        for (var i = 0; i < outline.Points.Length; i++)
        {
            outline.Points[i] = (outline.Points[i].X + Round(points[i].X), outline.Points[i].Y + Round(points[i].Y));
        }

        var data = outline.Encode(x => GetGlyph(x, depth + 1).Data);
        return new VariedGlyph(data, (short)(font.GetLeftSideBearing(glyphId) + TrueTypeFont.S16(data, 2) - TrueTypeFont.S16(source, 2)));
    }

    private void ApplyDeltas(int glyphId, GlyphOutline outline, Span<(double X, double Y)> points)
    {
        var table = font.GetTable("gvar");
        if (table.IsEmpty || (glyphId >= TrueTypeFont.U16(table, 12)))
        {
            return;
        }

        var isLong = (TrueTypeFont.U16(table, 14) & 1) != 0;
        var start = isLong ? TrueTypeFont.U32(table, 20 + (glyphId * 4)) : TrueTypeFont.U16(table, 20 + (glyphId * 2)) * 2u;
        var end = isLong ? TrueTypeFont.U32(table, 24 + (glyphId * 4)) : TrueTypeFont.U16(table, 22 + (glyphId * 2)) * 2u;
        if (end <= start)
        {
            return;
        }

        var data = table.Slice((int)(TrueTypeFont.U32(table, 16) + start), (int)(end - start));
        var peaks = table[(int)TrueTypeFont.U32(table, 8)..];
        int format = TrueTypeFont.U16(data, 0);
        var headers = data[4..];
        var reader = new DeltaReader(data[TrueTypeFont.U16(data, 2)..]);
        var sharedPoints = (format & 0x8000) != 0 ? reader.ReadPoints(points.Length) : [];
        var rest = reader.Rest;
        var deltas = new (double X, double Y)[points.Length];
        for (var i = 0; i < (format & 0x0FFF); i++)
        {
            int size = TrueTypeFont.U16(headers, 0);
            int index = TrueTypeFont.U16(headers, 2);
            headers = headers[4..];
            var scalar = ReadTupleScalar(ref headers, peaks, index);
            if (scalar != 0d)
            {
                reader = new DeltaReader(rest[..size]);
                var numbers = (index & 0x2000) != 0 ? reader.ReadPoints(points.Length) : sharedPoints;
                reader.ReadDeltas(numbers, deltas);
                outline.Interpolate(numbers, deltas);
                for (var j = 0; j < deltas.Length; j++)
                {
                    points[j] = (points[j].X + (deltas[j].X * scalar), points[j].Y + (deltas[j].Y * scalar));
                }
            }

            rest = rest[size..];
        }
    }

    private double ReadTupleScalar(ref ReadOnlySpan<byte> headers, ReadOnlySpan<byte> sharedPeaks, int index)
    {
        var length = coordinates.Length * 2;
        var peaks = sharedPeaks[((index & 0x0FFF) * length)..];
        if ((index & 0x8000) != 0)
        {
            peaks = headers;
            headers = headers[length..];
        }

        var ranges = headers;
        var hasRange = (index & 0x4000) != 0;
        if (hasRange)
        {
            headers = headers[(length * 2)..];
        }

        var scalar = 1d;
        for (var i = 0; i < coordinates.Length; i++)
        {
            int peak = TrueTypeFont.S16(peaks, i * 2);
            var start = hasRange ? TrueTypeFont.S16(ranges, i * 2) : Math.Min(peak, 0);
            var end = hasRange ? TrueTypeFont.S16(ranges, length + (i * 2)) : Math.Max(peak, 0);
            scalar *= GetScalar(coordinates[i], start, peak, end);
        }

        return scalar;
    }

    private ref struct DeltaReader(ReadOnlySpan<byte> data)
    {
        public ReadOnlySpan<byte> Rest { get; private set; } = data;

        public int[] ReadPoints(int pointCount)
        {
            int count = ReadByte();
            if (count == 0)
            {
                return [.. Enumerable.Range(0, pointCount)];
            }

            if ((count & 0x80) != 0)
            {
                count = ((count & 0x7F) << 8) | ReadByte();
            }

            var numbers = new int[count];
            var number = 0;
            for (var i = 0; i < count;)
            {
                int control = ReadByte();
                for (var end = i + (control & 0x7F) + 1; i < end; i++)
                {
                    number += (control & 0x80) != 0 ? (ReadByte() << 8) | ReadByte() : ReadByte();
                    numbers[i] = number;
                }
            }

            return numbers;
        }

        public void ReadDeltas(int[] numbers, (double X, double Y)[] deltas)
        {
            Array.Clear(deltas);
            for (var i = 0; i < numbers.Length;)
            {
                int control = ReadByte();
                for (var end = i + (control & 0x3F) + 1; i < end; i++)
                {
                    deltas[numbers[i]].X = ReadDelta(control);
                }
            }

            for (var i = 0; i < numbers.Length;)
            {
                int control = ReadByte();
                for (var end = i + (control & 0x3F) + 1; i < end; i++)
                {
                    deltas[numbers[i]].Y = ReadDelta(control);
                }
            }
        }

        private int ReadDelta(int control) => (control & 0xC0) switch
        {
            0x80 => 0,
            0x40 => (short)((ReadByte() << 8) | ReadByte()),
            _ => (sbyte)ReadByte()
        };

        private byte ReadByte()
        {
            var value = Rest[0];
            Rest = Rest[1..];
            return value;
        }
    }
}
