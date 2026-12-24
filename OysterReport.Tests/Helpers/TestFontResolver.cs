namespace OysterReport.Tests.Helpers;

internal sealed class TestFontResolver : IReportFontResolver
{
    private const string EmbeddedFontName = "IPAexGothic";

    private static readonly HashSet<string> GothicFontNames = new(StringComparer.OrdinalIgnoreCase)
    {
        "ＭＳ Ｐゴシック",
        "MS Pゴシック",
        "ＭＳ ゴシック",
        "メイリオ",
        "Meiryo",
        "游ゴシック",
        "Yu Gothic",
        "游ゴシック Medium",
        "Yu Gothic Medium"
    };

    private readonly ReadOnlyMemory<byte> fontData;

    public TestFontResolver(string fontFilePath)
        : this(File.ReadAllBytes(fontFilePath))
    {
    }

    public TestFontResolver(ReadOnlyMemory<byte> fontData)
    {
        this.fontData = fontData;
    }

    public FontResolveInfo? ResolveTypeface(string familyName, bool bold, bool italic)
    {
        if (!GothicFontNames.Contains(familyName))
        {
            return null;
        }

        return new FontResolveInfo(BuildFaceName(bold, italic))
        {
            MustSimulateBold = bold,
            MustSimulateItalic = italic
        };
    }

    public ReadOnlyMemory<byte>? GetFont(string faceName) =>
        String.Equals(ExtractBaseFaceName(faceName), EmbeddedFontName, StringComparison.Ordinal)
            ? fontData
            : null;

    private static string BuildFaceName(bool bold, bool italic)
    {
        var faceName = EmbeddedFontName;
        if (bold)
        {
            faceName += "#b";
        }

        if (italic)
        {
            faceName += "#i";
        }

        return faceName;
    }

    private static string ExtractBaseFaceName(string faceName) =>
        faceName
            .Replace("#b", string.Empty, StringComparison.OrdinalIgnoreCase)
            .Replace("#i", string.Empty, StringComparison.OrdinalIgnoreCase);
}
