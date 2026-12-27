namespace OysterReport.Internal.Pdf;

internal static class VerticalGlyphReader
{
    private const int SingleSubstitution = 1;
    private const int ExtensionSubstitution = 7;

    public static Dictionary<int, int> Read(TrueTypeFont font)
    {
        var glyphs = new Dictionary<int, int>();
        try
        {
            var table = font.GetTable("GSUB");
            if (!table.IsEmpty)
            {
                ReadFeatures(table[TrueTypeFont.U16(table, 6)..], table[TrueTypeFont.U16(table, 8)..], glyphs);
            }
        }
        catch (ArgumentException)
        {
            glyphs.Clear();
        }

        return glyphs;
    }

    private static void ReadFeatures(ReadOnlySpan<byte> features, ReadOnlySpan<byte> lookups, Dictionary<int, int> glyphs)
    {
        var offsets = new HashSet<int>();
        for (var i = 0; i < TrueTypeFont.U16(features, 0); i++)
        {
            var record = features.Slice(2 + (i * 6), 6);
            if (!record.StartsWith("vert"u8))
            {
                continue;
            }

            var feature = features[TrueTypeFont.U16(record, 4)..];
            for (var j = 0; j < TrueTypeFont.U16(feature, 2); j++)
            {
                int offset = TrueTypeFont.U16(lookups, 2 + (TrueTypeFont.U16(feature, 4 + (j * 2)) * 2));
                if (offsets.Add(offset))
                {
                    ReadLookup(lookups[offset..], glyphs);
                }
            }
        }
    }

    private static void ReadLookup(ReadOnlySpan<byte> lookup, Dictionary<int, int> glyphs)
    {
        for (var i = 0; i < TrueTypeFont.U16(lookup, 4); i++)
        {
            int type = TrueTypeFont.U16(lookup, 0);
            var subtable = lookup[TrueTypeFont.U16(lookup, 6 + (i * 2))..];
            if (type == ExtensionSubstitution)
            {
                type = TrueTypeFont.U16(subtable, 2);
                subtable = subtable[(int)TrueTypeFont.U32(subtable, 4)..];
            }

            if (type == SingleSubstitution)
            {
                ReadSubstitution(subtable, glyphs);
            }
        }
    }

    private static void ReadSubstitution(ReadOnlySpan<byte> subtable, Dictionary<int, int> glyphs)
    {
        var hasDelta = TrueTypeFont.U16(subtable, 0) == 1;
        var coverage = subtable[TrueTypeFont.U16(subtable, 2)..];
        var isList = TrueTypeFont.U16(coverage, 0) == 1;
        int count = TrueTypeFont.U16(coverage, 2);
        var index = 0;
        for (var i = 0; (i < count) && (index <= UInt16.MaxValue); i++)
        {
            var record = coverage[(4 + (i * (isList ? 2 : 6)))..];
            int first = TrueTypeFont.U16(record, 0);
            var last = isList ? first : TrueTypeFont.U16(record, 2);
            for (var glyph = first; glyph <= last; glyph++)
            {
                glyphs.TryAdd(glyph, hasDelta ? (ushort)(glyph + TrueTypeFont.S16(subtable, 4)) : TrueTypeFont.U16(subtable, 6 + (index * 2)));
                index++;
            }
        }
    }
}
