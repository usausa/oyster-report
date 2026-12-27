namespace OysterReport.Internal.OpenXml;

using System.Globalization;
using System.Xml.Linq;

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

// ReSharper disable NotAccessedPositionalProperty.Global
internal sealed record FontEntry(
    string Name,
    double Size,
    bool Bold,
    bool Italic,
    UnderlineStyle Underline,
    bool Strike,
    string ColorHex)
{
    public ReportFont CreateFont() =>
        new()
        {
            Name = Name,
            Size = Size,
            Bold = Bold,
            Italic = Italic,
            Underline = Underline,
            Strikeout = Strike,
            ColorHex = ColorHex
        };
}

internal sealed record FillEntry(
    FillPattern Pattern,
    string ForegroundHex,
    string BackgroundHex,
    ForegroundColor? RawFg,
    BackgroundColor? RawBg,
    int Reserved);

internal sealed record BorderEntry(
    BorderLineStyle LeftStyle,
    ColorType? LeftColor,
    BorderLineStyle TopStyle,
    ColorType? TopColor,
    BorderLineStyle RightStyle,
    ColorType? RightColor,
    BorderLineStyle BottomStyle,
    ColorType? BottomColor);

internal sealed record CellXfEntry(
    int FontId,
    int FillId,
    int BorderId,
    int NumFmtId,
    bool ApplyFont,
    bool ApplyFill,
    bool ApplyBorder,
    HorizontalAlignment Horizontal,
    VerticalAlignment Vertical,
    bool WrapText,
    int Indent = 0,
    TextDirection Direction = TextDirection.Horizontal,
    bool ShrinkToFit = false,
    bool JustifiesLastLine = false);
// ReSharper restore NotAccessedPositionalProperty.Global

internal sealed class StyleCatalog
{
    private const string FormatCode16Name = "formatCode16";
    private const string FormatCode16Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main";

    private const string SystemDatePrefix = "[$-F800]";
    private const string SystemTimePrefix = "[$-F400]";

    private const string JapaneseBodyFontName = "游ゴシック";
    private const string JapaneseHeadingFontName = "游ゴシック Light";
    private const string JapaneseScript = "Jpan";

    private const string JapaneseLongDate = "yyyy\"年\"m\"月\"d\"日\"";
    private const string JapaneseLongTime = "h:mm:ss";

    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    private readonly Dictionary<int, ExcelFormatCode> formatCodes = [];

    private readonly bool isJapanese;

    public FontEntry[] Fonts { get; }

    public FillEntry[] Fills { get; }

    public BorderEntry[] Borders { get; }

    public CellXfEntry[] CellXfs { get; }

    public Dictionary<int, string> CustomNumberFormats { get; }

    public ColorResolver ColorResolver { get; }

    public string DefaultFontName { get; }

    public double DefaultFontSize { get; }

    public ReportFont HeaderFooterFont => Fonts.Length > 0 ? Fonts[0].CreateFont() : new ReportFont { Name = DefaultFontName, Size = DefaultFontSize };

    public string? BodyFontName { get; private init; }

    public string? HeadingFontName { get; private init; }

    private StyleCatalog(
        FontEntry[] fonts,
        FillEntry[] fills,
        BorderEntry[] borders,
        CellXfEntry[] cellXfs,
        Dictionary<int, string> customFormats,
        ColorResolver resolver,
        string defaultFontName,
        double defaultFontSize,
        bool isJapanese)
    {
        Fonts = fonts;
        Fills = fills;
        Borders = borders;
        CellXfs = cellXfs;
        CustomNumberFormats = customFormats;
        ColorResolver = resolver;
        DefaultFontName = defaultFontName;
        DefaultFontSize = defaultFontSize;
        this.isJapanese = isJapanese;
    }

    public static StyleCatalog Load(WorkbookPart workbookPart, CultureInfo culture)
    {
        var theme = LoadTheme(workbookPart.ThemePart);
        var resolver = new ColorResolver(LoadThemeColors(theme));
        var isJapanese = culture.Name is "ja" or "ja-JP";
        var bodyFontName = ResolveThemeFontName(theme, "minorFont", isJapanese, JapaneseBodyFontName);
        var headingFontName = ResolveThemeFontName(theme, "majorFont", isJapanese, JapaneseHeadingFontName);

        var styles = workbookPart.WorkbookStylesPart?.Stylesheet;
        if (styles is null)
        {
            return new StyleCatalog(
                [new FontEntry("Calibri", 11, false, false, UnderlineStyle.None, false, "#FF000000")],
                [new FillEntry(FillPattern.None, "#00000000", "#00000000", null, null, 0)],
                [EmptyBorder()],
                [new CellXfEntry(0, 0, 0, 0, false, false, false, HorizontalAlignment.General, VerticalAlignment.Bottom, false)],
                [],
                resolver,
                "Calibri",
                11d,
                isJapanese)
            {
                BodyFontName = bodyFontName,
                HeadingFontName = headingFontName
            };
        }

        var fonts = ReadFonts(styles, resolver).ToArray();
        var fills = ReadFills(styles).ToArray();
        var borders = ReadBorders(styles).ToArray();
        var cellXfs = ReadCellXfs(styles).ToArray();
        var customFormats = ReadCustomNumberFormats(styles);

        var defaultFontId = ResolveDefaultFontId(styles);
        var defaultFont = defaultFontId < fonts.Length ? fonts[defaultFontId] : new FontEntry("Calibri", 11, false, false, UnderlineStyle.None, false, "#FF000000");

        return new StyleCatalog(fonts, fills, borders, cellXfs, customFormats, resolver, defaultFont.Name, defaultFont.Size, isJapanese)
        {
            BodyFontName = bodyFontName,
            HeadingFontName = headingFontName
        };
    }

    private static int ResolveDefaultFontId(Stylesheet styles)
    {
        var normalStyle = styles.CellStyles?.Elements<CellStyle>().FirstOrDefault(static x => x.BuiltinId?.Value == 0u);
        var format = styles.CellStyleFormats?.Elements<CellFormat>().ElementAtOrDefault((int)(normalStyle?.FormatId?.Value ?? 0u));
        return (int)(format?.FontId?.Value ?? 0u);
    }

    public ExcelFormatCode GetFormatCode(int numFmtId)
    {
        if (!formatCodes.TryGetValue(numFmtId, out var code))
        {
            code = ExcelFormatCode.Parse(ResolveNumberFormat(numFmtId));
            formatCodes[numFmtId] = code;
        }

        return code;
    }

    public string ResolveNumberFormat(int numFmtId)
    {
        if (!CustomNumberFormats.TryGetValue(numFmtId, out var code))
        {
            return isJapanese ? ResolveJapaneseNumberFormat(numFmtId) : ResolveBuiltInNumberFormat(numFmtId);
        }
        if (isJapanese && code.StartsWith(SystemDatePrefix, StringComparison.Ordinal))
        {
            return JapaneseLongDate;
        }
        if (isJapanese && code.StartsWith(SystemTimePrefix, StringComparison.Ordinal))
        {
            return JapaneseLongTime;
        }

        return code;
    }

    public static bool HasRunFormat(RstType item) =>
        (item.Text is null) && item.Elements<Run>().Any(static x => x.RunProperties is { HasChildren: true });

    public ReportFont? ResolveRunFont(RstType item)
    {
        if (item.Text is not null)
        {
            return null;
        }

        var runs = item.Elements<Run>().Where(static x => !String.IsNullOrEmpty(x.Text?.Text)).Select(CreateRunFont).Distinct().Take(2).ToList();
        return runs is [{ } font] ? font : null;
    }

    private ReportFont? CreateRunFont(Run run) =>
        run.RunProperties is { HasChildren: true } properties
            ? new ReportFont
            {
                Name = properties.GetFirstChild<RunFont>()?.Val?.Value ?? DefaultFontName,
                Size = properties.GetFirstChild<FontSize>()?.Val?.Value ?? DefaultFontSize,
                Bold = IsEnabled(properties.GetFirstChild<Bold>()),
                Italic = IsEnabled(properties.GetFirstChild<Italic>()),
                Underline = EnumMaps.ToUnderlineStyle(properties.GetFirstChild<Underline>()),
                Strikeout = IsEnabled(properties.GetFirstChild<Strike>()),
                ColorHex = ColorResolver.Resolve(properties.GetFirstChild<Color>(), "#FF000000")
            }
            : null;

    private static IEnumerable<FontEntry> ReadFonts(Stylesheet styles, ColorResolver resolver)
    {
        if (styles.Fonts is null)
        {
            yield break;
        }

        foreach (var f in styles.Fonts.Elements<Font>())
        {
            var name = f.FontName?.Val?.Value ?? "Calibri";
            var size = f.FontSize?.Val?.Value ?? 11d;
            var colorHex = resolver.Resolve(f.Color, "#FF000000");
            yield return new FontEntry(name, size, IsEnabled(f.Bold), IsEnabled(f.Italic), EnumMaps.ToUnderlineStyle(f.Underline), IsEnabled(f.Strike), colorHex);
        }
    }

    private static bool IsEnabled(BooleanPropertyType? property) => (property is not null) && (property.Val?.Value ?? true);

    private static IEnumerable<FillEntry> ReadFills(Stylesheet styles)
    {
        if (styles.Fills is null)
        {
            yield break;
        }

        foreach (var fill in styles.Fills.Elements<Fill>())
        {
            var pattern = fill.PatternFill;
            if (pattern is null)
            {
                yield return new FillEntry(FillPattern.None, "#00000000", "#00000000", null, null, 0);
                continue;
            }

            var patType = EnumMaps.ToFillPattern(pattern.PatternType?.Value);
            yield return new FillEntry(
                patType,
                "#00000000",
                "#00000000",
                pattern.ForegroundColor,
                pattern.BackgroundColor,
                0);
        }
    }

    private static IEnumerable<BorderEntry> ReadBorders(Stylesheet styles)
    {
        if (styles.Borders is null)
        {
            yield break;
        }

        foreach (var b in styles.Borders.Elements<Border>())
        {
            var left = b.LeftBorder;
            var top = b.TopBorder;
            var right = b.RightBorder;
            var bottom = b.BottomBorder;
            yield return new BorderEntry(
                EnumMaps.ToBorderStyle(left?.Style?.Value),
                left?.Color,
                EnumMaps.ToBorderStyle(top?.Style?.Value),
                top?.Color,
                EnumMaps.ToBorderStyle(right?.Style?.Value),
                right?.Color,
                EnumMaps.ToBorderStyle(bottom?.Style?.Value),
                bottom?.Color);
        }
    }

    private static IEnumerable<CellXfEntry> ReadCellXfs(Stylesheet styles)
    {
        if (styles.CellFormats is null)
        {
            yield break;
        }

        foreach (var xf in styles.CellFormats.Elements<CellFormat>())
        {
            var alignment = xf.Alignment;
            yield return new CellXfEntry(
                (int)(xf.FontId?.Value ?? 0u),
                (int)(xf.FillId?.Value ?? 0u),
                (int)(xf.BorderId?.Value ?? 0u),
                (int)(xf.NumberFormatId?.Value ?? 0u),
                xf.ApplyFont?.Value ?? false,
                xf.ApplyFill?.Value ?? false,
                xf.ApplyBorder?.Value ?? false,
                EnumMaps.ToHorizontalAlignment(alignment?.Horizontal?.Value),
                EnumMaps.ToVerticalAlignment(alignment?.Vertical?.Value),
                alignment?.WrapText?.Value ?? false,
                (int)(alignment?.Indent?.Value ?? 0u),
                EnumMaps.ToTextDirection(alignment?.TextRotation?.Value),
                alignment?.ShrinkToFit?.Value ?? false,
                alignment?.JustifyLastLine?.Value ?? false);
        }
    }

    private static Dictionary<int, string> ReadCustomNumberFormats(Stylesheet styles)
    {
        var dict = new Dictionary<int, string>();
        if (styles.NumberingFormats is null)
        {
            return dict;
        }

        foreach (var nf in styles.NumberingFormats.Elements<NumberingFormat>())
        {
            if ((nf.NumberFormatId is null) || (nf.FormatCode is null))
            {
                continue;
            }

            var formatCode16 = nf.ExtendedAttributes.FirstOrDefault(static x => x is { LocalName: FormatCode16Name, NamespaceUri: FormatCode16Namespace });
            dict[(int)nf.NumberFormatId.Value] = formatCode16.Value ?? nf.FormatCode.Value ?? string.Empty;
        }

        return dict;
    }

    private static BorderEntry EmptyBorder() =>
        new(
            BorderLineStyle.None,
            null,
            BorderLineStyle.None,
            null,
            BorderLineStyle.None,
            null,
            BorderLineStyle.None,
            null);

    private static string ResolveJapaneseNumberFormat(int id) => id switch
    {
        5 => "\"¥\"#,##0;\"¥\"-#,##0",
        6 => "\"¥\"#,##0;[Red]\"¥\"-#,##0",
        7 => "\"¥\"#,##0.00;\"¥\"-#,##0.00",
        8 => "\"¥\"#,##0.00;[Red]\"¥\"-#,##0.00",
        14 => "yyyy/m/d",
        22 => "yyyy/m/d h:mm",
        27 or 36 or 50 or 57 => "[$-411]ge.m.d",
        28 or 29 or 51 or 54 or 58 => "[$-411]ggge\"年\"m\"月\"d\"日\"",
        30 => "m/d/yy",
        31 => JapaneseLongDate,
        32 => "h\"時\"mm\"分\"",
        33 => "h\"時\"mm\"分\"ss\"秒\"",
        34 or 52 or 55 => "yyyy\"年\"m\"月\"",
        35 or 53 or 56 => "m\"月\"d\"日\"",
        37 => "#,##0;-#,##0",
        38 => "#,##0;[Red]-#,##0",
        39 => "#,##0.00;-#,##0.00",
        40 => "#,##0.00;[Red]-#,##0.00",
        41 => "_ * #,##0_ ;_ * -#,##0_ ;_ * \"-\"_ ;_ @_ ",
        42 => "_ \"¥\"* #,##0_ ;_ \"¥\"* -#,##0_ ;_ \"¥\"* \"-\"_ ;_ @_ ",
        43 => "_ * #,##0.00_ ;_ * -#,##0.00_ ;_ * \"-\"??_ ;_ @_ ",
        44 => "_ \"¥\"* #,##0.00_ ;_ \"¥\"* -#,##0.00_ ;_ \"¥\"* \"-\"??_ ;_ @_ ",
        _ => ResolveBuiltInNumberFormat(id)
    };

    private static string ResolveBuiltInNumberFormat(int id) => id switch
    {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "mm-dd-yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mm:ss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => "General"
    };

    private static XDocument? LoadTheme(ThemePart? themePart)
    {
        if (themePart is null)
        {
            return null;
        }

        using var stream = themePart.GetStream();
        return XDocument.Load(stream);
    }

    private static string? ResolveThemeFontName(XDocument? theme, string elementName, bool isJapanese, string japaneseName)
    {
        if (theme is null)
        {
            return isJapanese ? japaneseName : null;
        }

        var fonts = theme.Descendants(A + elementName).FirstOrDefault();
        return isJapanese
            ? GetTypeface(fonts?.Elements(A + "font").FirstOrDefault(static x => x.Attribute("script")?.Value == JapaneseScript)) ?? GetTypeface(fonts?.Element(A + "ea"))
            : GetTypeface(fonts?.Element(A + "latin"));
    }

    private static string? GetTypeface(XElement? element) =>
        element?.Attribute("typeface")?.Value is { Length: > 0 } name ? name : null;

    private static ArgbColor[] LoadThemeColors(XDocument? theme)
    {
        var defaults = new[]
        {
            ArgbColor.White,
            ArgbColor.Black,
            new ArgbColor(0xFF, 0xEE, 0xEC, 0xE1),
            new ArgbColor(0xFF, 0x1F, 0x49, 0x7D),
            new ArgbColor(0xFF, 0x4F, 0x81, 0xBD),
            new ArgbColor(0xFF, 0xC0, 0x50, 0x4D),
            new ArgbColor(0xFF, 0x9B, 0xBB, 0x59),
            new ArgbColor(0xFF, 0x80, 0x64, 0xA2),
            new ArgbColor(0xFF, 0x4B, 0xAC, 0xC6),
            new ArgbColor(0xFF, 0xF7, 0x96, 0x46),
            new ArgbColor(0xFF, 0x00, 0x00, 0xFF),
            new ArgbColor(0xFF, 0x80, 0x00, 0x80)
        };
        var clrScheme = theme?.Descendants(A + "clrScheme").FirstOrDefault();
        if (clrScheme is null)
        {
            return defaults;
        }

        var byName = clrScheme.Elements().ToDictionary(
            e => e.Name.LocalName,
            ParseSchemeColor,
            StringComparer.OrdinalIgnoreCase);

        return
        [
            byName.GetValueOrDefault("lt1", defaults[0]),
            byName.GetValueOrDefault("dk1", defaults[1]),
            byName.GetValueOrDefault("lt2", defaults[2]),
            byName.GetValueOrDefault("dk2", defaults[3]),
            byName.GetValueOrDefault("accent1", defaults[4]),
            byName.GetValueOrDefault("accent2", defaults[5]),
            byName.GetValueOrDefault("accent3", defaults[6]),
            byName.GetValueOrDefault("accent4", defaults[7]),
            byName.GetValueOrDefault("accent5", defaults[8]),
            byName.GetValueOrDefault("accent6", defaults[9]),
            byName.GetValueOrDefault("hlink", defaults[10]),
            byName.GetValueOrDefault("folHlink", defaults[11])
        ];
    }

    private static ArgbColor ParseSchemeColor(XElement element)
    {
        var srgb = element.Descendants(A + "srgbClr").FirstOrDefault();
        if (srgb is not null)
        {
            var val = srgb.Attribute("val")?.Value ?? "000000";
            var argb = Convert.ToUInt32("FF" + val, 16);
            return new ArgbColor(argb);
        }
        var sys = element.Descendants(A + "sysClr").FirstOrDefault();
        if (sys is not null)
        {
            var lastClr = sys.Attribute("lastClr")?.Value;
            if (!String.IsNullOrEmpty(lastClr))
            {
                var argb = Convert.ToUInt32("FF" + lastClr, 16);
                return new ArgbColor(argb);
            }
            var val = sys.Attribute("val")?.Value;
            if (val == "windowText")
            {
                return ArgbColor.Black;
            }
            if (val == "window")
            {
                return ArgbColor.White;
            }
        }
        return ArgbColor.Black;
    }
}
