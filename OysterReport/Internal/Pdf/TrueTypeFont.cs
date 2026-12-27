namespace OysterReport.Internal.Pdf;

using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.Diagnostics.CodeAnalysis;
using System.Text;

internal sealed class TrueTypeFont
{
    private const int MonospacedProportion = 9;
    private const int NonlinearWidthFlags = 0x0014;
    private const int LinearThresholdHeaderLength = 4;
    private const int DeviceMetricsHeaderLength = 8;
    private const int DeviceRecordHeaderLength = 2;
    private const int FontHeaderLength = 54;
    private const int MaximumProfileLength = 6;
    private const int HorizontalHeaderLength = 36;
    private const int VerticalHeaderLength = 36;
    private const int GlyphHeaderLength = 10;
    private const int CharacterGroupLength = 12;

    private const int SymbolOffset = 0xF000;
    private const int SymbolCount = 0x100;
    private const int WindowsExtensionStart = 0x80;
    private const string WindowsExtensions = "€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008DŽ\u008F\u0090‘’“”•–—˜™š›œ\u009DžŸ";

    private readonly byte[] data;
    private readonly Dictionary<string, (int Offset, int Length)> tables;
    private readonly CharacterMap cmap = new();
    private readonly ConcurrentDictionary<bool, TrueTypeFont>? weights;
    private readonly FontVariation? variation;
    private uint[] loca = [];
    private (int Offset, int Length) glyf;
    private bool hasPostScriptName;
    private ushort[] advanceWidths = [];
    private int linearSizes = -1;
    private short[] leftSideBearings = [];

    public int UnitsPerEm { get; private set; }

    public int NumGlyphs { get; private set; }

    public bool IsCompactFont { get; private init; }

    public bool HasInstructions => variation is null;

    public CompactFont? CompactFont { get; private set; }

    public short XMin { get; private set; }

    public short YMin { get; private set; }

    public short XMax { get; private set; }

    public short YMax { get; private set; }

    public double ItalicAngle { get; private set; }

    public bool IsFixedPitch { get; private set; }

    public short UnderlinePosition { get; private set; }

    public short UnderlineThickness { get; private set; }

    public short StrikeoutPosition { get; private set; }

    public short StrikeoutSize { get; private set; }

    public int CapHeight { get; private set; }

    public int XHeight { get; private set; }

    public int FamilyClass { get; private set; }

    public ushort FsType { get; private set; }

    // PDFsharp-compatible cell metrics (font units)
    public int CellAscent { get; private set; }

    public int CellDescent { get; private set; }

    public string PostScriptName { get; private set; } = "Font";

    public bool IsMonospaced { get; private set; }

    public bool HasNonlinearWidths { get; private set; }

    [field: MaybeNull]
    public FontDesign Design => field ??= FontDesign.Create(this);

    [field: MaybeNull]
    private Dictionary<int, int> VerticalGlyphs => field ??= VerticalGlyphReader.Read(this);

    private TrueTypeFont(byte[] data, Dictionary<string, (int Offset, int Length)> tables, FontVariation? variation = null)
    {
        this.data = data;
        this.tables = tables;
        this.variation = variation;
        weights = (variation is null) && tables.ContainsKey("fvar") && tables.ContainsKey("HVAR") ? new ConcurrentDictionary<bool, TrueTypeFont>() : null;
    }

    public static TrueTypeFont Load(byte[] data, int faceIndex = 0)
    {
        try
        {
            return LoadCore(data, faceIndex);
        }
        catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException or OverflowException)
        {
            throw new InvalidDataException("Corrupted font data.", ex);
        }
    }

    private static TrueTypeFont LoadCore(byte[] data, int faceIndex)
    {
        var offset = 0;
        if (U32(data, 0) == 0x74746366)
        {
            var count = (int)U32(data, 8);
            if ((uint)faceIndex >= (uint)count)
            {
                throw new InvalidDataException($"TTC face index out of range. faceIndex=[{faceIndex}], count=[{count}]");
            }

            offset = (int)U32(data, 12 + (faceIndex * 4));
        }

        int numTables = U16(data, offset + 4);
        var tables = new Dictionary<string, (int Offset, int Length)>(StringComparer.Ordinal);
        for (var i = 0; i < numTables; i++)
        {
            var rec = offset + 12 + (i * 16);
            uint start = U32(data, rec + 8), length = U32(data, rec + 12);
            if ((ulong)start + length <= (uint)data.Length)
            {
                tables[Encoding.ASCII.GetString(data, rec, 4)] = ((int)start, (int)length);
            }
        }

        var font = new TrueTypeFont(data, tables) { IsCompactFont = U32(data, offset) == 0x4F54544F };
        font.ParseMetrics();
        font.ParseOutlines();
        return font;
    }

    public static TrueTypeFont LoadMetrics(byte[] data, Dictionary<string, (int Offset, int Length)> tables)
    {
        var font = new TrueTypeFont(data, tables);
        font.ParseMetrics();
        return font;
    }

    public TrueTypeFont SelectWeight(bool isBold) => weights is null ? this : weights.GetOrAdd(isBold, CreateWeight);

    private TrueTypeFont CreateWeight(bool isBold)
    {
        try
        {
            if (FontVariation.Create(this, isBold) is not { } selected)
            {
                return this;
            }

            var font = new TrueTypeFont(data, tables, selected);
            font.ParseMetrics();
            selected.AdjustWidths(font.advanceWidths);
            if (loca.Length > 0)
            {
                font.ParseOutlines();
                font.PostScriptName = $"{PostScriptName.Split('-')[0]}-{(isBold ? "Bold" : "Regular")}";
            }

            return font;
        }
        catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException or OverflowException)
        {
            throw new InvalidDataException($"Invalid font data. name=[{PostScriptName}]", ex);
        }
    }

    private void ParseMetrics()
    {
        var head = Table("head", FontHeaderLength);
        UnitsPerEm = U16(data, head + 18);
        XMin = S16(data, head + 36);
        YMin = S16(data, head + 38);
        XMax = S16(data, head + 40);
        YMax = S16(data, head + 42);

        NumGlyphs = U16(data, Table("maxp", MaximumProfileLength) + 4);
        if ((UnitsPerEm == 0) || (NumGlyphs == 0))
        {
            throw new InvalidDataException($"Invalid font header. unitsPerEm=[{UnitsPerEm}], numGlyphs=[{NumGlyphs}]");
        }

        if (tables.TryGetValue("LTSH", out var ltsh) && (ltsh.Length >= LinearThresholdHeaderLength + NumGlyphs))
        {
            linearSizes = ltsh.Offset + LinearThresholdHeaderLength;
        }

        var hhea = Table("hhea", HorizontalHeaderLength);
        var hheaAscender = S16(data, hhea + 4);
        var hheaDescender = S16(data, hhea + 6);
        int numberOfHMetrics = U16(data, hhea + 34);

        var hmtx = Table("hmtx");
        advanceWidths = new ushort[NumGlyphs];
        leftSideBearings = new short[NumGlyphs];
        for (var g = 0; g < NumGlyphs; g++)
        {
            if (g < numberOfHMetrics)
            {
                advanceWidths[g] = U16(data, hmtx + (g * 4));
                leftSideBearings[g] = S16(data, hmtx + (g * 4) + 2);
            }
            else
            {
                advanceWidths[g] = advanceWidths[numberOfHMetrics - 1];
                leftSideBearings[g] = S16(data, hmtx + (numberOfHMetrics * 4) + ((g - numberOfHMetrics) * 2));
            }
        }

        if (tables.TryGetValue("post", out var post))
        {
            ItalicAngle = S16(data, post.Offset + 4) + (U16(data, post.Offset + 6) / 65536d);
            UnderlinePosition = S16(data, post.Offset + 8);
            UnderlineThickness = S16(data, post.Offset + 10);
            IsFixedPitch = U32(data, post.Offset + 12) != 0;
        }

        short typoAscender = 0, typoDescender = 0, typoLineGap = 0;
        ushort winAscent = 0, winDescent = 0, fsSelection = 0;
        if (tables.TryGetValue("OS/2", out var os2))
        {
            var o = os2.Offset;
            FsType = U16(data, o + 8);
            StrikeoutSize = S16(data, o + 26);
            StrikeoutPosition = S16(data, o + 28);
            FamilyClass = S16(data, o + 30);
            IsMonospaced = data[o + 35] == MonospacedProportion;
            fsSelection = U16(data, o + 62);
            typoAscender = S16(data, o + 68);
            typoDescender = S16(data, o + 70);
            typoLineGap = S16(data, o + 72);
            winAscent = U16(data, o + 74);
            winDescent = U16(data, o + 76);
            if (U16(data, o) >= 2 && os2.Length >= 90)
            {
                XHeight = S16(data, o + 86);
                CapHeight = S16(data, o + 88);
            }
        }

        HasNonlinearWidths = (variation is null) && !IsMonospaced && ((U16(data, head + 16) & NonlinearWidthFlags) != 0);

        var os2SeemsToBeEmpty = typoAscender == 0 && typoDescender == 0 && typoLineGap == 0;
        var useTypoMetrics = (fsSelection & 128) != 0;
        if (!os2SeemsToBeEmpty && useTypoMetrics)
        {
            CellAscent = typoAscender + typoLineGap;
            CellDescent = -typoDescender;
        }
        else
        {
            int ascender = hheaAscender;
            var descender = Math.Abs((int)hheaDescender);
            if (!os2SeemsToBeEmpty)
            {
                CellAscent = winAscent;
                CellDescent = winDescent;
            }
            else
            {
                CellAscent = ascender;
                CellDescent = descender;
            }
        }

        if (CapHeight == 0)
        {
            CapHeight = CellAscent;
        }

        if (XHeight == 0)
        {
            XHeight = (int)(0.66 * CellAscent);
        }

        ParseCmap();
    }

    private void ParseOutlines()
    {
        ParseName();
        if (IsCompactFont)
        {
            var (offset, length) = FindTable("CFF ");
            CompactFont = new CompactFont(data, offset, length);
            if (!hasPostScriptName)
            {
                // Fall back to the Compact Font name index when the name table has no PostScript name
                PostScriptName = Encoding.ASCII.GetString(CompactFont.Get(CompactFont.Names, 0));
            }

            return;
        }

        var isShortFormat = S16(data, Table("head") + 50) == 0;
        glyf = FindTable("glyf");
        var locaOffset = Table("loca");
        loca = new uint[NumGlyphs + 1];
        for (var g = 0; g <= NumGlyphs; g++)
        {
            loca[g] = isShortFormat ? (uint)U16(data, locaOffset + (g * 2)) * 2 : U32(data, locaOffset + (g * 4));
        }
    }

    private int Table(string tag, int minLength = 0) => FindTable(tag, minLength).Offset;

    private (int Offset, int Length) FindTable(string tag, int minLength = 0) =>
        tables.TryGetValue(tag, out var t) && (t.Length >= minLength) ? t : throw new InvalidDataException($"Font table not found. tag=[{tag}]");

    private void ParseName()
    {
        if (!tables.TryGetValue("name", out var name))
        {
            return;
        }

        int count = U16(data, name.Offset + 2);
        int stringOffset = U16(data, name.Offset + 4);
        for (var i = 0; i < count; i++)
        {
            var rec = name.Offset + 6 + (i * 12);
            int platform = U16(data, rec);
            int nameId = U16(data, rec + 6);
            int length = U16(data, rec + 8);
            int off = U16(data, rec + 10);
            if (nameId != 6)
            {
                continue;
            }

            var start = name.Offset + stringOffset + off;
            PostScriptName = platform is 0 or 3 ? Encoding.BigEndianUnicode.GetString(data, start, length) : Encoding.Latin1.GetString(data, start, length);
            hasPostScriptName = true;
            if (platform == 3)
            {
                break;
            }
        }
    }

    private void ParseCmap()
    {
        // Subset fonts produced for PDF embedding have no cmap (glyphs are addressed by id)
        if (!tables.TryGetValue("cmap", out var cmapTable))
        {
            return;
        }

        var cmapOffset = cmapTable.Offset;
        int numSub = U16(data, cmapOffset + 2);
        int best = -1, bestScore = -1;
        for (var i = 0; i < numSub; i++)
        {
            int platform = U16(data, cmapOffset + 4 + (i * 8));
            int encoding = U16(data, cmapOffset + 6 + (i * 8));
            var sub = cmapOffset + (int)U32(data, cmapOffset + 8 + (i * 8));
            int format = U16(data, sub);
            var score = (platform, encoding, format) switch
            {
                (3, 10, 12) => 4,
                (0, _, 12) => 3,
                (3, 1, 4) => 2,
                (0, _, 4) => 1,
                (3, 0, 4) => 0,
                _ => -1
            };
            if (score > bestScore)
            {
                bestScore = score;
                best = sub;
            }
        }

        if (best < 0)
        {
            throw new InvalidDataException("Unsupported cmap.");
        }

        if (U16(data, best) == 12)
        {
            ReadCharacterGroups(data.AsSpan(best + 16, checked((int)U32(data, best + 12) * CharacterGroupLength)));
            return;
        }

        ReadCharacterSegments(best);
        if (bestScore == 0)
        {
            AddSymbolCharacters();
        }
    }

    private void ReadCharacterGroups(ReadOnlySpan<byte> groups)
    {
        var next = 0u;
        for (; !groups.IsEmpty; groups = groups[CharacterGroupLength..])
        {
            uint start = U32(groups, 0), end = Math.Min(U32(groups, 4), CharacterMap.MaxCodePoint), gid = U32(groups, 8);
            for (var c = Math.Max(start, next); c <= end; c++)
            {
                SetGlyph((int)c, gid + (c - start));
            }

            next = Math.Max(next, end + 1);
        }
    }

    private void ReadCharacterSegments(int table)
    {
        var segCount = U16(data, table + 6) / 2;
        var endCodes = table + 14;
        var startCodes = endCodes + (segCount * 2) + 2;
        var idDeltas = startCodes + (segCount * 2);
        var idRangeOffsets = idDeltas + (segCount * 2);
        var next = 0;
        for (var s = 0; s < segCount; s++)
        {
            int end = U16(data, endCodes + (s * 2));
            int start = U16(data, startCodes + (s * 2));
            var delta = S16(data, idDeltas + (s * 2));
            int rangeOffset = U16(data, idRangeOffsets + (s * 2));
            for (var c = Math.Max(start, next); (c <= end) && (c != 0xFFFF); c++)
            {
                int gid;
                if (rangeOffset == 0)
                {
                    gid = (c + delta) & 0xFFFF;
                }
                else
                {
                    gid = U16(data, idRangeOffsets + (s * 2) + rangeOffset + ((c - start) * 2));
                    if (gid != 0)
                    {
                        gid = (gid + delta) & 0xFFFF;
                    }
                }

                SetGlyph(c, (uint)gid);
            }

            next = Math.Max(next, end + 1);
        }
    }

    private void SetGlyph(int codePoint, uint glyphId)
    {
        if ((glyphId != 0) && (glyphId < NumGlyphs))
        {
            cmap.Set(codePoint, (ushort)glyphId);
        }
    }

    private void AddSymbolCharacters()
    {
        for (var code = 0; code < SymbolCount; code++)
        {
            AddSymbolCharacter(code, code);
        }

        for (var i = 0; i < WindowsExtensions.Length; i++)
        {
            AddSymbolCharacter(WindowsExtensions[i], WindowsExtensionStart + i);
        }
    }

    private void AddSymbolCharacter(int codePoint, int code)
    {
        if (!cmap.TryGet(codePoint, out _) && cmap.TryGet(SymbolOffset + code, out var glyphId))
        {
            cmap.Set(codePoint, glyphId);
        }
    }

    public static bool IsCollection(ReadOnlySpan<byte> data) => (data.Length >= 12) && (U32(data, 0) == 0x74746366);

    // Index of the face in a collection whose family / full / PostScript name equals name (case-insensitive)
    public static int? FindFaceIndex(byte[] data, string name)
    {
        if (!IsCollection(data))
        {
            return null;
        }

        try
        {
            var count = (int)U32(data, 8);
            for (var face = 0; face < count; face++)
            {
                var offset = (int)U32(data, 12 + (face * 4));
                int numTables = U16(data, offset + 4);
                for (var i = 0; i < numTables; i++)
                {
                    var rec = offset + 12 + (i * 16);
                    if (Encoding.ASCII.GetString(data, rec, 4) != "name")
                    {
                        continue;
                    }

                    if (ReadNames(data, (int)U32(data, rec + 8)).Contains(name, StringComparer.OrdinalIgnoreCase))
                    {
                        return face;
                    }
                }
            }
        }
        catch (ArgumentException)
        {
            return null;
        }

        return null;
    }

    // nameID 1 (family), 4 (full), 6 (PostScript), 16 (typographic family)
    private static List<string> ReadNames(byte[] data, int nameOffset)
    {
        var result = new List<string>();
        int count = U16(data, nameOffset + 2);
        int stringOffset = U16(data, nameOffset + 4);
        for (var i = 0; i < count; i++)
        {
            var rec = nameOffset + 6 + (i * 12);
            int platform = U16(data, rec);
            int nameId = U16(data, rec + 6);
            if (nameId is not (1 or 4 or 6 or 16))
            {
                continue;
            }

            var start = nameOffset + stringOffset + U16(data, rec + 10);
            int length = U16(data, rec + 8);
            result.Add(platform is 0 or 3 ? Encoding.BigEndianUnicode.GetString(data, start, length) : Encoding.Latin1.GetString(data, start, length));
        }

        return result;
    }

    public ushort GetGlyphId(int codePoint) => cmap.TryGet(codePoint, out var glyphId) ? glyphId : (ushort)0;

    public bool HasGlyph(int codePoint) => cmap.TryGet(codePoint, out _);

    public bool TryGetGlyphId(int codePoint, out ushort glyphId) => cmap.TryGet(codePoint, out glyphId);

    public int GetVerticalGlyphId(int codePoint)
    {
        int glyphId = GetGlyphId(codePoint);
        return VerticalText.HasForm(codePoint) && VerticalGlyphs.TryGetValue(glyphId, out var verticalGlyphId) && (verticalGlyphId < NumGlyphs) ? verticalGlyphId : glyphId;
    }

    public int GetAdvanceWidth(int glyphId) => advanceWidths[glyphId];

    public int GetLinearSize(int glyphId) => linearSizes < 0 ? Int32.MaxValue : data[linearSizes + glyphId];

    public int GetDeviceWidth(int deviceWidths, int glyphId) => data[deviceWidths + glyphId];

    public int FindDeviceWidths(int pixelSize)
    {
        if ((variation is not null) || !tables.TryGetValue("hdmx", out var table) || (table.Length < DeviceMetricsHeaderLength))
        {
            return -1;
        }

        var recordSize = U32(data, table.Offset + 4);
        var count = recordSize < DeviceRecordHeaderLength + NumGlyphs ? 0 : Math.Min(U16(data, table.Offset + 2), (table.Length - DeviceMetricsHeaderLength) / recordSize);
        for (var i = 0; i < count; i++)
        {
            var record = table.Offset + DeviceMetricsHeaderLength + (i * (int)recordSize);
            if (data[record] == pixelSize)
            {
                return record + DeviceRecordHeaderLength;
            }
        }

        return -1;
    }

    public int GetAdvanceHeight(int glyphId)
    {
        var header = GetTable("vhea");
        var metrics = GetTable("vmtx");
        var offset = header.Length < VerticalHeaderLength ? -1 : (Math.Min(glyphId + 1, U16(header, VerticalHeaderLength - 2)) - 1) * 4;
        return (offset >= 0) && (offset + 2 <= metrics.Length) ? U16(metrics, offset) : UnitsPerEm;
    }

    public short GetLeftSideBearing(int glyphId) => variation?.GetGlyph(glyphId).LeftSideBearing ?? leftSideBearings[glyphId];

    public ReadOnlySpan<byte> GetGlyphData(int glyphId)
    {
        if (variation is not null)
        {
            return variation.GetGlyph(glyphId).Data;
        }

        uint start = loca[glyphId], end = loca[glyphId + 1];
        return (start < end) && (end <= glyf.Length) ? data.AsSpan(glyf.Offset + (int)start, (int)(end - start)) : [];
    }

    public bool TryGetGlyphBounds(int glyphId, out TextBox bounds)
    {
        var glyph = GetGlyphData(glyphId);
        var hasOutline = glyph.Length >= GlyphHeaderLength;
        bounds = hasOutline ? new TextBox(S16(glyph, 2), -S16(glyph, 8), S16(glyph, 6), -S16(glyph, 4)) : default;
        return hasOutline;
    }

    public ReadOnlySpan<byte> GetTable(string tag) => tables.TryGetValue(tag, out var t) ? data.AsSpan(t.Offset, t.Length) : [];

    internal static ushort U16(ReadOnlySpan<byte> d, int o) => BinaryPrimitives.ReadUInt16BigEndian(d[o..]);

    internal static short S16(ReadOnlySpan<byte> d, int o) => BinaryPrimitives.ReadInt16BigEndian(d[o..]);

    internal static uint U32(ReadOnlySpan<byte> d, int o) => BinaryPrimitives.ReadUInt32BigEndian(d[o..]);
}

internal sealed class CharacterMap
{
    public const int MaxCodePoint = 0x10FFFF;

    private const int PageShift = 8;
    private const int PageMask = (1 << PageShift) - 1;

    private readonly ushort[]?[] pages = new ushort[]?[(MaxCodePoint >> PageShift) + 1];

    public void Set(int codePoint, ushort glyphId)
    {
        var page = pages[codePoint >> PageShift] ??= new ushort[PageMask + 1];
        page[codePoint & PageMask] = (ushort)(glyphId + 1);
    }

    public bool TryGet(int codePoint, out ushort glyphId)
    {
        if ((uint)codePoint <= MaxCodePoint)
        {
            var page = pages[codePoint >> PageShift];
            if (page is not null)
            {
                var value = page[codePoint & PageMask];
                if (value != 0)
                {
                    glyphId = (ushort)(value - 1);
                    return true;
                }
            }
        }

        glyphId = 0;
        return false;
    }
}
