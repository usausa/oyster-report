namespace OysterReport.Internal;

using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.Text;

using OysterReport.Internal.Pdf;

internal sealed class SystemFontCatalog
{
    private const int NormalWidth = 5;
    private const int MinBoldWeight = 600;

    private const int FamilyNameId = 1;
    private const int TypographicFamilyNameId = 16;
    private const int StyleRecordLength = 64;

    private static readonly EnumerationOptions FileEnumeration = new() { RecurseSubdirectories = true, AttributesToSkip = 0 };

    private static readonly string[] MetricTables = ["head", "maxp", "hhea", "hmtx", "post", "OS/2", "cmap", "VDMX", "hdmx", "fvar", "avar", "HVAR"];

    private static readonly Lazy<SystemFontCatalog> DefaultInstance = new(static () => new SystemFontCatalog(GetDefaultDirectories()));

    private static readonly ConcurrentDictionary<string, Lazy<SystemFontCatalog>> DirectoryCatalogs = new(StringComparer.Ordinal);

    private static readonly ConcurrentDictionary<string, byte[]> FileCache = [with(StringComparer.Ordinal)];

    private readonly Dictionary<string, List<(FontFaceEntry Face, bool IsNamed)>> facesByFamily = [with(StringComparer.OrdinalIgnoreCase)];

    public static SystemFontCatalog Default => DefaultInstance.Value;

    public int FaceCount { get; private set; }

    public SystemFontCatalog(IEnumerable<string> directories)
    {
        foreach (var directory in directories.Where(Directory.Exists))
        {
            foreach (var path in Directory.EnumerateFiles(directory, "*", FileEnumeration))
            {
                var ext = Path.GetExtension(path);
                if (!ext.Equals(".ttf", StringComparison.OrdinalIgnoreCase) &&
                    !ext.Equals(".ttc", StringComparison.OrdinalIgnoreCase) &&
                    !ext.Equals(".otf", StringComparison.OrdinalIgnoreCase) &&
                    !ext.Equals(".otc", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                try
                {
                    IndexFile(path);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException or ArgumentException or IndexOutOfRangeException)
                {
                    // Skip broken / unreadable font files
                }
            }
        }
    }

    public static SystemFontCatalog ForDirectories(IReadOnlyList<string> directories)
    {
        var key = String.Join('\n', directories);
        return DirectoryCatalogs.GetOrAdd(key, _ => new Lazy<SystemFontCatalog>(() => new SystemFontCatalog(directories))).Value;
    }

    public static byte[] LoadFile(FontFaceEntry face) => FileCache.GetOrAdd(face.Path, File.ReadAllBytes);

    public static TrueTypeFont LoadMetrics(FontFaceEntry face)
    {
        using var stream = File.OpenRead(face.Path);
        var directory = ReadTableDirectory(stream, ReadFaceOffsets(stream)[face.FaceIndex], out _);
        var tables = new Dictionary<string, (int Offset, int Length)>(StringComparer.Ordinal);
        var length = 0;
        foreach (var tag in MetricTables)
        {
            if (directory.TryGetValue(tag, out var table))
            {
                tables[tag] = (length, table.Length);
                length += table.Length;
            }
        }

        var data = new byte[length];
        foreach (var (tag, (offset, size)) in tables)
        {
            stream.Position = directory[tag].Offset;
            stream.ReadExactly(data, offset, size);
        }

        return TrueTypeFont.LoadMetrics(data, tables).SelectWeight(face.Bold);
    }

    public static IEnumerable<string> GetDefaultDirectories()
    {
        var home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        if (OperatingSystem.IsWindows())
        {
            yield return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
            yield return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Microsoft", "Windows", "Fonts");
        }
        else if (OperatingSystem.IsMacOS())
        {
            yield return "/System/Library/Fonts";
            yield return "/Library/Fonts";
            yield return Path.Combine(home, "Library", "Fonts");
        }
        else
        {
            yield return "/usr/share/fonts";
            yield return "/usr/local/share/fonts";
            yield return Path.Combine(home, ".local", "share", "fonts");
            yield return Path.Combine(home, ".fonts");
        }
    }

    public bool TryResolve(string family, bool bold, bool italic, out FontFaceEntry face, out bool simulateBold, out bool simulateItalic)
    {
        if (!facesByFamily.TryGetValue(family, out var faces))
        {
            face = default!;
            simulateBold = false;
            simulateItalic = false;
            return false;
        }

        // Exact style first, then the closest face with simulation
        var weight = bold ? FontVariation.BoldWeight : FontVariation.RegularWeight;
        face = faces.MinBy(x => (
            x.IsNamed ? 0 : 1,
            (x.Face.Bold == bold ? 0 : 2) + (x.Face.Italic == italic ? 0 : 1),
            Math.Abs(x.Face.Weight - weight),
            Math.Abs(x.Face.Width - NormalWidth))).Face;
        simulateBold = bold && !face.Bold;
        simulateItalic = italic && !face.Italic;
        return true;
    }

    private void IndexFile(string path)
    {
        using var stream = File.OpenRead(path);
        var faceOffsets = ReadFaceOffsets(stream);
        for (var faceIndex = 0; faceIndex < faceOffsets.Count; faceIndex++)
        {
            var tables = ReadTableDirectory(stream, faceOffsets[faceIndex], out var isCompactFont);
            if (!tables.TryGetValue("name", out var nameTable) || !tables.TryGetValue("head", out var headTable))
            {
                continue;
            }

            var macStyle = BinaryPrimitives.ReadUInt16BigEndian(Read(stream, headTable.Offset + 44, 2));
            var bold = (macStyle & 1) != 0;
            var italic = (macStyle & 2) != 0;
            var weight = bold ? FontVariation.BoldWeight : FontVariation.RegularWeight;
            var width = NormalWidth;
            if (tables.TryGetValue("OS/2", out var os2))
            {
                var style = Read(stream, os2.Offset, StyleRecordLength);
                weight = BinaryPrimitives.ReadUInt16BigEndian(style.AsSpan(4));
                width = BinaryPrimitives.ReadUInt16BigEndian(style.AsSpan(6));
                var fsSelection = BinaryPrimitives.ReadUInt16BigEndian(style.AsSpan(62));
                bold |= (fsSelection & 0x20) != 0;
                italic |= (fsSelection & 0x01) != 0;
            }

            var name = Read(stream, nameTable.Offset, nameTable.Length);
            var families = ReadNames(name, FamilyNameId);
            var typographicFamilies = ReadNames(name, TypographicFamilyNameId).Except(families, StringComparer.OrdinalIgnoreCase).ToList();
            var entry = new FontFaceEntry(path, faceIndex, families.FirstOrDefault() ?? Path.GetFileNameWithoutExtension(path), bold, italic, weight, width, isCompactFont);
            if (tables.TryGetValue("fvar", out var axes) && tables.ContainsKey("gvar") && tables.ContainsKey("HVAR") &&
                FontVariation.TryReadWeights(Read(stream, axes.Offset, axes.Length), out var regularWeight, out var boldWeight))
            {
                AddFace(families, typographicFamilies, entry with { Bold = false, Weight = regularWeight });
                if (boldWeight >= MinBoldWeight)
                {
                    AddFace(families, typographicFamilies, entry with { Bold = true, Weight = boldWeight });
                }
            }
            else
            {
                AddFace(families, typographicFamilies, entry);
            }

            FaceCount++;
        }
    }

    private void AddFace(List<string> families, List<string> typographicFamilies, FontFaceEntry face)
    {
        AddFace(families, face, true);
        AddFace(typographicFamilies, face, false);
    }

    private void AddFace(List<string> families, FontFaceEntry face, bool isNamed)
    {
        foreach (var family in families)
        {
            if (!facesByFamily.TryGetValue(family, out var list))
            {
                list = [];
                facesByFamily[family] = list;
            }

            list.Add((face, isNamed));
        }
    }

    private static List<long> ReadFaceOffsets(FileStream stream)
    {
        var header = Read(stream, 0, 12);
        // 'ttcf' = TrueType collection
        if (BinaryPrimitives.ReadUInt32BigEndian(header) != 0x74746366)
        {
            return [0];
        }

        var count = (int)BinaryPrimitives.ReadUInt32BigEndian(header.AsSpan(8));
        var offsets = Read(stream, 12, count * 4);
        var faceOffsets = new List<long>();
        for (var i = 0; i < count; i++)
        {
            faceOffsets.Add(BinaryPrimitives.ReadUInt32BigEndian(offsets.AsSpan(i * 4)));
        }

        return faceOffsets;
    }

    private static Dictionary<string, (long Offset, int Length)> ReadTableDirectory(FileStream stream, long faceOffset, out bool isCompactFont)
    {
        var header = Read(stream, faceOffset, 12);
        isCompactFont = BinaryPrimitives.ReadUInt32BigEndian(header) == 0x4F54544F; // 'OTTO'
        int numTables = BinaryPrimitives.ReadUInt16BigEndian(header.AsSpan(4));
        var records = Read(stream, faceOffset + 12, numTables * 16);
        var tables = new Dictionary<string, (long Offset, int Length)>(StringComparer.Ordinal);
        for (var i = 0; i < numTables; i++)
        {
            var r = records.AsSpan(i * 16);
            long offset = BinaryPrimitives.ReadUInt32BigEndian(r[8..]), length = BinaryPrimitives.ReadUInt32BigEndian(r[12..]);
            if (offset + length <= stream.Length)
            {
                tables[Encoding.ASCII.GetString(r[..4])] = (offset, (int)length);
            }
        }

        return tables;
    }

    private static List<string> ReadNames(byte[] name, int id)
    {
        var result = new List<string>();
        int count = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(2));
        int stringOffset = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(4));
        for (var i = 0; i < count; i++)
        {
            var rec = name.AsSpan(6 + (i * 12));
            int platform = BinaryPrimitives.ReadUInt16BigEndian(rec);
            int nameId = BinaryPrimitives.ReadUInt16BigEndian(rec[6..]);
            int length = BinaryPrimitives.ReadUInt16BigEndian(rec[8..]);
            int offset = BinaryPrimitives.ReadUInt16BigEndian(rec[10..]);
            if ((nameId != id) || (stringOffset + offset + length > name.Length))
            {
                continue;
            }

            var bytes = name.AsSpan(stringOffset + offset, length);
            var value = platform is 0 or 3 ? Encoding.BigEndianUnicode.GetString(bytes) : Encoding.Latin1.GetString(bytes);
            if (!String.IsNullOrWhiteSpace(value) && !result.Contains(value, StringComparer.OrdinalIgnoreCase))
            {
                result.Add(value);
            }
        }

        return result;
    }

    private static byte[] Read(FileStream stream, long offset, int length)
    {
        if ((length < 0) || (offset + length > stream.Length))
        {
            throw new InvalidDataException($"Corrupted font data. path=[{stream.Name}]");
        }

        var buffer = new byte[length];
        stream.Position = offset;
        stream.ReadExactly(buffer);
        return buffer;
    }
}

internal sealed record FontFaceEntry(string Path, int FaceIndex, string Family, bool Bold, bool Italic, int Weight, int Width, bool IsCompactFont);
