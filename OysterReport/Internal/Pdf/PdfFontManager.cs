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

    public CellFont ResolveCellFont(ReportFont font, double defaultSize, int scalePercent) =>
        FindCellFont(font, defaultSize, scalePercent) ?? throw CreateNotFoundException(font);

    public CellFont? FindCellFont(ReportFont font, double defaultSize, int scalePercent)
    {
        if (!cellFonts.TryGetValue((font, scalePercent), out var cellFont) && (FindFont(font, defaultSize) is { } found))
        {
            cellFont = new CellFont(font, found, FindDesign(font), scalePercent);
            cellFonts[(font, scalePercent)] = cellFont;
        }

        return cellFont;
    }

    public FontDesign? FindDesign(ReportFont font) => FontMetricsHelper.FindDesign(font.Name, font.Bold, locator);

    private PdfFont ResolveCore(ReportFont font, double defaultSize) =>
        FindFont(font, defaultSize) ?? throw CreateNotFoundException(font);

    private static InvalidOperationException CreateNotFoundException(ReportFont font) =>
        new($"No appropriate font found. name=[{font.Name}]");

    private PdfFont? FindFont(ReportFont font, double defaultSize)
    {
        var nameToUse = font.Name;
        var simulateBold = false;
        var simulateItalic = false;
        TrueTypeFont? face = null;

        var resolved = resolver?.ResolveTypeface(font.Name, font.Bold, font.Italic);
        if ((resolved is not null) && !String.IsNullOrWhiteSpace(resolved.FaceName))
        {
            nameToUse = resolved.FaceName;
            face = GetResolverFace(resolved.FaceName, resolved.FaceIndex)?.SelectWeight(font.Bold && !resolved.MustSimulateBold);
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

        return face is null ? null : new PdfFont(face, font.Size <= 0 ? defaultSize : font.Size, simulateBold, simulateItalic);
    }

    private static TrueTypeFont Parse(string name, byte[] bytes, int faceIndex)
    {
        try
        {
            return ParsedFaces.GetValue(bytes, static _ => new ConcurrentDictionary<int, TrueTypeFont>())
                .GetOrAdd(faceIndex, index => TrueTypeFont.Load(bytes, index));
        }
        catch (InvalidDataException ex)
        {
            throw new InvalidDataException($"Invalid font data. name=[{name}]", ex);
        }
    }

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
        var face = Parse(faceName, bytes, index);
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
            return registered.SelectWeight(bold);
        }

        if (!locator.TryResolve(family, bold, italic, out var entry, out simulateBold, out simulateItalic))
        {
            return null;
        }

        if (!systemFaces.TryGetValue(entry, out var face))
        {
            face = Parse(family, SystemFontCatalog.LoadFile(entry), entry.FaceIndex).SelectWeight(entry.Bold);
            systemFaces[entry] = face;
        }

        return face;
    }
}

internal sealed class PdfFont(TrueTypeFont face, double size, bool simulateBold, bool simulateItalic)
{
    public const double ItalicSkew = 0.34202014332566873;
    public const double BoldOffset = 0.35d;

    public TrueTypeFont Face { get; } = face;

    public double Size { get; } = size;

    public bool SimulateBold { get; } = simulateBold;

    public bool SimulateItalic { get; } = simulateItalic;
}
