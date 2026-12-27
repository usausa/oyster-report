namespace OysterReport.Internal.Pdf;

using System.Buffers.Binary;

internal sealed class GlyphOutline
{
    private const int HeaderLength = 10;

    private const byte OnCurve = 0x01;
    private const byte ShortX = 0x02;
    private const byte ShortY = 0x04;
    private const byte Repeat = 0x08;
    private const byte SameX = 0x10;
    private const byte SameY = 0x20;
    private const byte Overlap = 0x40;

    private const ushort ArgumentsAreWords = 0x0001;
    private const ushort ArgumentsAreOffsets = 0x0002;
    private const ushort HasScale = 0x0008;
    private const ushort MoreComponents = 0x0020;
    private const ushort HasTwoScales = 0x0040;
    private const ushort HasMatrix = 0x0080;
    private const ushort HasInstructions = 0x0100;

    private readonly int[] ends;
    private readonly byte[] flags;
    private readonly Component[] components;

    public (int X, int Y)[] Points { get; }

    private GlyphOutline((int X, int Y)[] points, int[] ends, byte[] flags, Component[] components)
    {
        Points = points;
        this.ends = ends;
        this.flags = flags;
        this.components = components;
    }

    //--------------------------------------------------------------------------------
    // Read
    //--------------------------------------------------------------------------------

    public static GlyphOutline ReadContours(ReadOnlySpan<byte> glyph)
    {
        var ends = new int[TrueTypeFont.S16(glyph, 0)];
        glyph = glyph[HeaderLength..];
        foreach (ref var end in ends.AsSpan())
        {
            end = TrueTypeFont.U16(glyph, 0);
            glyph = glyph[2..];
        }

        glyph = glyph[(2 + TrueTypeFont.U16(glyph, 0))..];
        var points = new (int X, int Y)[ends.Length == 0 ? 0 : ends[^1] + 1];
        var flags = new byte[points.Length];
        for (var i = 0; i < flags.Length;)
        {
            var flag = glyph[0];
            var count = (flag & Repeat) != 0 ? glyph[1] + 1 : 1;
            flags.AsSpan(i, count).Fill(flag);
            glyph = glyph[((flag & Repeat) != 0 ? 2 : 1)..];
            i += count;
        }

        var value = 0;
        for (var i = 0; i < points.Length; i++)
        {
            points[i].X = value += ReadCoordinate(ref glyph, flags[i], ShortX, SameX);
        }

        value = 0;
        for (var i = 0; i < points.Length; i++)
        {
            points[i].Y = value += ReadCoordinate(ref glyph, flags[i], ShortY, SameY);
        }

        return new GlyphOutline(points, ends, flags, []);
    }

    private static int ReadCoordinate(ref ReadOnlySpan<byte> glyph, byte flag, byte shortFlag, byte sameFlag)
    {
        var isSame = (flag & sameFlag) != 0;
        int value;
        if ((flag & shortFlag) != 0)
        {
            value = isSame ? glyph[0] : -glyph[0];
            glyph = glyph[1..];
            return value;
        }

        if (isSame)
        {
            return 0;
        }

        value = TrueTypeFont.S16(glyph, 0);
        glyph = glyph[2..];
        return value;
    }

    public static GlyphOutline ReadComponents(ReadOnlySpan<byte> glyph)
    {
        var components = new List<Component>();
        var points = new List<(int X, int Y)>();
        glyph = glyph[HeaderLength..];
        ushort flag;
        do
        {
            flag = TrueTypeFont.U16(glyph, 0);
            var glyphId = TrueTypeFont.U16(glyph, 2);
            glyph = glyph[4..];
            if ((flag & ArgumentsAreWords) != 0)
            {
                points.Add((TrueTypeFont.S16(glyph, 0), TrueTypeFont.S16(glyph, 2)));
                glyph = glyph[4..];
            }
            else
            {
                points.Add((flag & ArgumentsAreOffsets) != 0 ? ((sbyte)glyph[0], (sbyte)glyph[1]) : (glyph[0], glyph[1]));
                glyph = glyph[2..];
            }

            var length = (flag & HasScale) != 0 ? 2 : (flag & HasTwoScales) != 0 ? 4 : (flag & HasMatrix) != 0 ? 8 : 0;
            components.Add(new Component(flag, glyphId, glyph[..length].ToArray()));
            glyph = glyph[length..];
        }
        while ((flag & MoreComponents) != 0);

        return new GlyphOutline([.. points], [], [], [.. components]);
    }

    //--------------------------------------------------------------------------------
    // Interpolate
    //--------------------------------------------------------------------------------

    public void Interpolate(int[] numbers, (double X, double Y)[] deltas)
    {
        if (components.Length > 0)
        {
            for (var i = 0; i < components.Length; i++)
            {
                if ((components[i].Flags & ArgumentsAreOffsets) == 0)
                {
                    deltas[i] = default;
                }
            }

            return;
        }

        if (numbers.Length == deltas.Length)
        {
            return;
        }

        var touched = new bool[deltas.Length];
        foreach (var number in numbers)
        {
            touched[number] = true;
        }

        var start = 0;
        foreach (var end in ends)
        {
            InterpolateContour(touched.AsSpan(start, end + 1 - start), Points.AsSpan(start, end + 1 - start), deltas.AsSpan(start, end + 1 - start));
            start = end + 1;
        }
    }

    private static void InterpolateContour(ReadOnlySpan<bool> touched, ReadOnlySpan<(int X, int Y)> points, Span<(double X, double Y)> deltas)
    {
        var first = touched.IndexOf(true);
        var previous = first;
        for (var i = 1; i <= points.Length; i++)
        {
            var next = (first + i) % points.Length;
            if (!touched[next])
            {
                continue;
            }

            for (var j = (previous + 1) % points.Length; j != next; j = (j + 1) % points.Length)
            {
                deltas[j] = (
                    Interpolate(points[j].X, points[previous].X, points[next].X, deltas[previous].X, deltas[next].X),
                    Interpolate(points[j].Y, points[previous].Y, points[next].Y, deltas[previous].Y, deltas[next].Y));
            }

            previous = next;
        }
    }

    private static double Interpolate(int value, int start, int end, double startDelta, double endDelta)
    {
        if (start > end)
        {
            (start, end, startDelta, endDelta) = (end, start, endDelta, startDelta);
        }

        if (start == end)
        {
            return startDelta.Equals(endDelta) ? startDelta : 0d;
        }

        if (value <= start)
        {
            return startDelta;
        }

        return value >= end ? endDelta : startDelta + ((endDelta - startDelta) * (value - start) / (end - start));
    }

    //--------------------------------------------------------------------------------
    // Encode
    //--------------------------------------------------------------------------------

    public byte[] Encode(Func<int, byte[]> getGlyph)
    {
        var data = new byte[HeaderLength + (ends.Length * 2) + 2 + (Points.Length * 5) + (components.Length * 16)];
        var length = components.Length > 0 ? EncodeComponents(data, getGlyph) : EncodeContours(data);
        return data[..length];
    }

    private int EncodeContours(Span<byte> data)
    {
        BinaryPrimitives.WriteInt16BigEndian(data, (short)ends.Length);
        if (Points.Length > 0)
        {
            WriteBounds(data, Points.Min(static x => x.X), Points.Min(static x => x.Y), Points.Max(static x => x.X), Points.Max(static x => x.Y));
        }

        var position = HeaderLength;
        foreach (var end in ends)
        {
            BinaryPrimitives.WriteUInt16BigEndian(data[position..], (ushort)end);
            position += 2;
        }

        position += 2;
        var flagPosition = position;
        position += Points.Length;
        for (var i = 0; i < Points.Length; i++)
        {
            data[flagPosition + i] = (byte)(flags[i] & (OnCurve | Overlap));
            data[flagPosition + i] |= WriteCoordinate(data, ref position, Points[i].X - (i == 0 ? 0 : Points[i - 1].X), ShortX, SameX);
        }

        for (var i = 0; i < Points.Length; i++)
        {
            data[flagPosition + i] |= WriteCoordinate(data, ref position, Points[i].Y - (i == 0 ? 0 : Points[i - 1].Y), ShortY, SameY);
        }

        return position;
    }

    private static byte WriteCoordinate(Span<byte> data, ref int position, int value, byte shortFlag, byte sameFlag)
    {
        if (value == 0)
        {
            return sameFlag;
        }

        if (Math.Abs(value) <= Byte.MaxValue)
        {
            data[position++] = (byte)Math.Abs(value);
            return value > 0 ? (byte)(shortFlag | sameFlag) : shortFlag;
        }

        BinaryPrimitives.WriteInt16BigEndian(data[position..], (short)value);
        position += 2;
        return 0;
    }

    private int EncodeComponents(Span<byte> data, Func<int, byte[]> getGlyph)
    {
        var (left, bottom, right, top) = (double.MaxValue, double.MaxValue, double.MinValue, double.MinValue);
        var position = HeaderLength;
        for (var i = 0; i < components.Length; i++)
        {
            var (flag, glyphId, matrix) = components[i];
            BinaryPrimitives.WriteUInt16BigEndian(data[position..], (ushort)((flag | ArgumentsAreWords) & ~HasInstructions));
            BinaryPrimitives.WriteUInt16BigEndian(data[(position + 2)..], glyphId);
            BinaryPrimitives.WriteInt16BigEndian(data[(position + 4)..], (short)Points[i].X);
            BinaryPrimitives.WriteInt16BigEndian(data[(position + 6)..], (short)Points[i].Y);
            matrix.CopyTo(data[(position + 8)..]);
            position += 8 + matrix.Length;

            var glyph = getGlyph(glyphId);
            if (glyph.Length < HeaderLength)
            {
                continue;
            }

            var (offsetX, offsetY) = (flag & ArgumentsAreOffsets) != 0 ? Points[i] : default;
            foreach (var x in (ReadOnlySpan<int>)[TrueTypeFont.S16(glyph, 2), TrueTypeFont.S16(glyph, 6)])
            {
                foreach (var y in (ReadOnlySpan<int>)[TrueTypeFont.S16(glyph, 4), TrueTypeFont.S16(glyph, 8)])
                {
                    var (pointX, pointY) = components[i].Transform(x, y);
                    left = Math.Min(left, pointX + offsetX);
                    bottom = Math.Min(bottom, pointY + offsetY);
                    right = Math.Max(right, pointX + offsetX);
                    top = Math.Max(top, pointY + offsetY);
                }
            }
        }

        BinaryPrimitives.WriteInt16BigEndian(data, -1);
        if (left <= right)
        {
            WriteBounds(data, (int)Math.Floor(left), (int)Math.Floor(bottom), (int)Math.Ceiling(right), (int)Math.Ceiling(top));
        }

        return position;
    }

    private static void WriteBounds(Span<byte> data, int left, int bottom, int right, int top)
    {
        BinaryPrimitives.WriteInt16BigEndian(data[2..], (short)left);
        BinaryPrimitives.WriteInt16BigEndian(data[4..], (short)bottom);
        BinaryPrimitives.WriteInt16BigEndian(data[6..], (short)right);
        BinaryPrimitives.WriteInt16BigEndian(data[8..], (short)top);
    }

    private readonly record struct Component(ushort Flags, ushort GlyphId, byte[] Matrix)
    {
        private const double MatrixScale = 16384d;

        public (double X, double Y) Transform(int x, int y) => Matrix.Length switch
        {
            0 => (x, y),
            2 => (x * Read(0), y * Read(0)),
            4 => (x * Read(0), y * Read(2)),
            _ => ((x * Read(0)) + (y * Read(4)), (x * Read(2)) + (y * Read(6)))
        };

        private double Read(int offset) => TrueTypeFont.S16(Matrix, offset) / MatrixScale;
    }
}
