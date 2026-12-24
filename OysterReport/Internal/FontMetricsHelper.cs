namespace OysterReport.Internal;

using System.Collections.Concurrent;

internal static class FontMetricsHelper
{
    private static readonly ConcurrentDictionary<FontFaceEntry, FontDesign?> Designs = new();

    public static StandardFontMetrics? Measure(string fontFamilyName, double fontSizePoints, ReportRenderOption renderOption)
    {
        if (String.IsNullOrWhiteSpace(fontFamilyName) || (fontSizePoints <= 0d))
        {
            return null;
        }

        if (StandardFontTable.Find(fontFamilyName, fontSizePoints) is { } known)
        {
            return known;
        }

        return FontLocator.Create(renderOption).TryResolve(fontFamilyName, false, false, out var face, out _, out _) && (LoadDesign(face) is { } design)
            ? StandardFontMetrics.Create(fontSizePoints, design)
            : null;
    }

    public static FontDesign? FindDesign(string fontFamilyName, bool bold, FontLocator locator)
    {
        var font = StandardFontTable.FindFont(fontFamilyName);
        var known = bold ? font?.Bold : font?.Regular;
        if (((font is null) || font.HasDeviceMetrics) &&
            locator.TryResolveFamily(fontFamilyName, bold, false, out var face, out var simulateBold, out _) &&
            (LoadDesign(face) is { } design))
        {
            return simulateBold ? design with { IsEmboldened = true } : design;
        }

        return known;
    }

    private static FontDesign? LoadDesign(FontFaceEntry face) =>
        Designs.GetOrAdd(face, static entry =>
        {
            try
            {
                return SystemFontCatalog.LoadMetrics(entry).Design;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException or ArgumentException or IndexOutOfRangeException)
            {
                return null;
            }
        });
}
