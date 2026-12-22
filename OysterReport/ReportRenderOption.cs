namespace OysterReport;

using System.Collections.ObjectModel;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;

[ExcludeFromCodeCoverage]
public sealed record ReportRenderOption
{
    // Resolves page size (pt) from the paper size
    public Func<PaperSize, (double Width, double Height)> PageSizeResolver { get; set; } = ResolveDefaultPageSize;

    // Horizontal padding for cell text (pt)
    public double HorizontalCellTextPadding { get; set; } = 2d;

    // Default font size for cell text (pt)
    public double DefaultCellFontSize { get; set; } = 11d;

    // Default font size for headers and footers (pt)
    public double HeaderFooterFontSize { get; set; } = 9d;

    // Fallback font candidates used when rendering headers and footers.
    public IReadOnlyList<string> HeaderFooterFallbackFonts { get; set; } =
    [
        "Arial",
        "Segoe UI",
        "Helvetica",
        "Liberation Sans",
        "DejaVu Sans"
    ];

    // Culture used for built-in number formats and header/footer dates and times (&D, &T); null uses the current culture
    public CultureInfo? Culture { get; set; }

    // Clock for header/footer dates and times (&D, &T) and the PDF creation date
    public TimeProvider TimeProvider { get; set; } = TimeProvider.System;

    // Drawing width for Thick borders (pt)
    public double ThickBorderWidth { get; set; } = 2.25d;

    // Drawing width for Medium borders (pt)
    public double MediumBorderWidth { get; set; } = 1.5d;

    // Drawing width for regular borders (pt)
    public double NormalBorderWidth { get; set; } = 0.75d;

    // Drawing width for Hair borders (pt)
    public double HairBorderWidth { get; set; } = 0.25d;

    // Underline drawing width (pt)
    public double UnderlineWidth { get; set; } = 0.5d;

    // Strikeout drawing width (pt)
    public double StrikeoutWidth { get; set; } = 0.5d;

    // Adjustment factor used when converting column widths to points
    public double ColumnWidthAdjustment { get; set; } = 1d;

    // Fallback max digit width for unknown fonts (96-DPI reference pixels)
    public double FallbackMaxDigitWidth { get; set; } = 7d;

    // Invoked when a non-fatal rendering problem is skipped (e.g. an image that fails to decode)
    public Action<ReportRenderWarning>? OnRenderWarning { get; set; }

    // Converts images the built-in decoders cannot handle (e.g. WebP) to PNG or JPEG; return null to skip the image
    public Func<ReadOnlyMemory<byte>, ReadOnlyMemory<byte>?>? ImageConverter { get; set; }

    // Uses fonts in the OS font directories when a font is not supplied by the font resolver
    public bool UseSystemFonts { get; set; } = true;

    // Additional font directories, searched before the OS font directories
    public IReadOnlyList<string> FontDirectories { get; set; } = [];

    // Substitute families tried when a font family is not found (keys are case-insensitive)
    public IReadOnlyDictionary<string, IReadOnlyList<string>> FontAliases { get; set; } = DefaultFontAliases;

    // Metric-compatible substitutes for common Office fonts (same idea as fontconfig's metric aliases)
    public static IReadOnlyDictionary<string, IReadOnlyList<string>> DefaultFontAliases { get; } =
        new ReadOnlyDictionary<string, IReadOnlyList<string>>(new Dictionary<string, IReadOnlyList<string>>(StringComparer.OrdinalIgnoreCase)
        {
            ["Calibri"] = ["Carlito"],
            ["Cambria"] = ["Caladea"],
            ["Arial"] = ["Liberation Sans", "Arimo"],
            ["Helvetica"] = ["Liberation Sans", "Arimo"],
            ["Times New Roman"] = ["Liberation Serif", "Tinos"],
            ["Courier New"] = ["Liberation Mono", "Cousine"]
        });

    private static (double Width, double Height) ResolveDefaultPageSize(PaperSize paperSize) =>
        paperSize switch
        {
            PaperSize.LetterPaper => (612d, 792d),
            PaperSize.LegalPaper => (612d, 1008d),
            _ => (595.28d, 841.89d)
        };
}
