namespace OysterReport.Internal.Pdf;

using System.Collections.Concurrent;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

internal sealed class PdfFontManager(IReportFontResolver? resolver, FontLocator locator)
{
    private static readonly ConditionalWeakTable<byte[], ConcurrentDictionary<int, TrueTypeFont>> ParsedFaces = [];

    private readonly Dictionary<FontFaceEntry, TrueTypeFont> systemFaces = [];
    private readonly Dictionary<string, TrueTypeFont> resolverFaces = [with(StringComparer.OrdinalIgnoreCase)];
    private readonly Dictionary<string, TrueTypeFont> resolverFacesByName = [with(StringComparer.OrdinalIgnoreCase)];

    private readonly Dictionary<ReportFont, PdfFont> resolvedFonts = [with(ReferenceEqualityComparer.Instance)];
    private readonly Dictionary<(ReportFont Font, int ScalePercent), CellFont> cellFonts = [];

    public PdfFont Resolve(ReportFont font, double defaultSize)
    {
        if (font.Size <= 0)
        {
            return ResolveCore(font, defaultSize);
        }

        if (!resolvedFonts.TryGetValue(font, out var resolved))
        {
            resolved = ResolveCore(font, defaultSize);
            resolvedFonts[font] = resolved;
        }

        return resolved;
    }

    public CellFont ResolveCellFont(ReportFont font, double defaultSize, int scalePercent)
    {
        if (!cellFonts.TryGetValue((font, scalePercent), out var cellFont))
        {
            cellFont = new CellFont(font, ResolveCore(font, defaultSize), FindDesign(font), scalePercent);
            cellFonts[(font, scalePercent)] = cellFont;
        }

        return cellFont;
    }

    public FontDesign? FindDesign(ReportFont font) => FontMetricsHelper.FindDesign(font.Name, font.Bold, locator);

    private PdfFont ResolveCore(ReportFont font, double defaultSize)
    {
        var size = font.Size <= 0 ? defaultSize : font.Size;
        var nameToUse = font.Name;
        var simulateBold = false;
        var simulateItalic = false;
        TrueTypeFont? face = null;

        var resolved = resolver?.ResolveTypeface(font.Name, font.Bold, font.Italic);
        if ((resolved is not null) && !String.IsNullOrWhiteSpace(resolved.FaceName))
        {
            nameToUse = resolved.FaceName;
            face = GetResolverFace(resolved.FaceName, resolved.FaceIndex);
            if (face is not null)
            {
                simulateBold = resolved.MustSimulateBold;
                simulateItalic = resolved.MustSimulateItalic;
            }
        }

        if (face is null && !String.IsNullOrWhiteSpace(nameToUse))
        {
            face = GetSystemFace(nameToUse, font.Bold, font.Italic, out simulateBold, out simulateItalic);
        }

        // Falls back to the original Excel font name if the resolver-returned name fails
        if (face is null && !String.Equals(nameToUse, font.Name, StringComparison.OrdinalIgnoreCase) && !String.IsNullOrWhiteSpace(font.Name))
        {
            face = GetSystemFace(font.Name, font.Bold, font.Italic, out simulateBold, out simulateItalic);
        }

        if (face is null)
        {
            throw new InvalidOperationException($"No appropriate font found. name=[{font.Name}]");
        }

        return new PdfFont(face, size, simulateBold, simulateItalic);
    }

    public PdfFont? TryResolveByName(string name, double size)
    {
        var face = resolverFacesByName.GetValueOrDefault(name) ?? GetSystemFace(name, false, false, out _, out _);
        return face is null ? null : new PdfFont(face, size, false, false);
    }

    private static TrueTypeFont Parse(byte[] bytes, int faceIndex) =>
        ParsedFaces.GetValue(bytes, static _ => new ConcurrentDictionary<int, TrueTypeFont>())
            .GetOrAdd(faceIndex, index => TrueTypeFont.Load(bytes, index));

    private TrueTypeFont? GetResolverFace(string faceName, int? faceIndex)
    {
        var key = faceIndex is null ? faceName : String.Create(CultureInfo.InvariantCulture, $"{faceName}\0{faceIndex}");
        if (resolverFaces.TryGetValue(key, out var cached))
        {
            return cached;
        }

        if (resolver?.GetFont(faceName) is not { IsEmpty: false } data)
        {
            return null;
        }

        var bytes = MemoryMarshal.TryGetArray(data, out var segment) && segment.Offset == 0 && segment.Count == segment.Array!.Length
            ? segment.Array
            : data.ToArray();

        // Collections: explicit index, else the face named FaceName, else the first face
        var index = faceIndex ?? TrueTypeFont.FindFaceIndex(bytes, faceName) ?? 0;
        var face = Parse(bytes, index);
        resolverFaces[key] = face;
        resolverFacesByName.TryAdd(faceName, face);
        return face;
    }

    private TrueTypeFont? GetSystemFace(string family, bool bold, bool italic, out bool simulateBold, out bool simulateItalic)
    {
        simulateBold = false;
        simulateItalic = false;
        if (resolverFacesByName.TryGetValue(family, out var registered))
        {
            return registered;
        }

        if (!locator.TryResolve(family, bold, italic, out var entry, out simulateBold, out simulateItalic))
        {
            return null;
        }

        if (!systemFaces.TryGetValue(entry, out var face))
        {
            face = Parse(SystemFontCatalog.LoadFile(entry), entry.FaceIndex);
            systemFaces[entry] = face;
        }

        return face;
    }
}

internal sealed class PdfFont(TrueTypeFont face, double size, bool simulateBold, bool simulateItalic)
{
    public const double ItalicSkew = 0.34202014332566873;

    public TrueTypeFont Face { get; } = face;

    public double Size { get; } = size;

    public bool SimulateBold { get; } = simulateBold;

    public bool SimulateItalic { get; } = simulateItalic;

    public double LineSpace => Face.CellSpace * Size / Face.UnitsPerEm;

    public double CellAscent => LineSpace * Face.CellAscent / Face.CellSpace;

    public double CellDescent => LineSpace * Face.CellDescent / Face.CellSpace;

    public double MeasureWidth(string text)
    {
        var width = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            width += Face.GetAdvanceWidth(Face.GetGlyphId(rune.Value));
        }

        return width * Size / Face.UnitsPerEm;
    }
}
