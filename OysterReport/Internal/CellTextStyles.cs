namespace OysterReport.Internal;

using OysterReport.Internal.Pdf;

internal sealed record CellTextStyle(CellFont Font, int CellLineLow, int Padding, int Indent);

internal sealed class CellTextStyles
{
    private const int IndentSpaces = 3;
    private const int AccountingUnderlines = 3;

    private readonly PdfFontManager fonts;
    private readonly ReportMeasurementProfile profile;
    private readonly double defaultFontSize;
    private readonly double? padding;

    private readonly Dictionary<ReportCellStyle, CellTextStyle> styles = [with(ReferenceEqualityComparer.Instance)];
    private readonly Dictionary<ReportCellStyle, int> lows = [with(ReferenceEqualityComparer.Instance)];

    private ReportCellStyle? lastStyle;
    private CellTextStyle? lastTextStyle;

    public int ScalePercent { get; }

    public double LowRatio => profile.LowRatio;

    public CellTextStyles(PdfFontManager fonts, ReportMeasurementProfile profile, ReportRenderOption renderOption, int scalePercent)
    {
        this.fonts = fonts;
        this.profile = profile;
        defaultFontSize = renderOption.DefaultCellFontSize;
        padding = renderOption.HorizontalCellTextPadding;
        ScalePercent = scalePercent;
    }

    //--------------------------------------------------------------------------------
    // Style
    //--------------------------------------------------------------------------------

    public CellTextStyle Resolve(ReportCellStyle style)
    {
        if (ReferenceEquals(style, lastStyle))
        {
            return lastTextStyle!;
        }

        if (!styles.TryGetValue(style, out var textStyle))
        {
            textStyle = Create(style, ScalePercent);
            styles[style] = textStyle;
        }

        lastStyle = style;
        lastTextStyle = textStyle;
        return textStyle;
    }

    public CellTextStyle Create(ReportCellStyle style, int scalePercent)
    {
        var font = fonts.ResolveCellFont(style.RunFont ?? style.Font, defaultFontSize, scalePercent);
        var cellLineLow = style.RunFont is null ? font.LineLow : fonts.ResolveCellFont(style.Font, defaultFontSize, scalePercent).LineLow;
        return new CellTextStyle(font, cellLineLow, ResolvePadding(style, font, scalePercent), (int)(style.Alignment.Indent * IndentSpaces * profile.PrintSpaceWidth));
    }

    private int ResolvePadding(ReportCellStyle style, CellFont font, int scalePercent)
    {
        if (padding is { } value)
        {
            return (int)Math.Round(PrintUnits.ToExactDots(value) * scalePercent / PrintUnits.FullScalePercent, MidpointRounding.AwayFromZero) - CellTextLayout.Origin;
        }

        return (style.RunFont is not null) && (fonts.FindDesign(style.Font) is { } design)
            ? design.Measure(PrintUnits.ToPrintPixelSize(ResolveSize(style.Font), scalePercent)).CellPadding
            : font.Padding;
    }

    private double ResolveSize(ReportFont font) => font.Size <= 0 ? defaultFontSize : font.Size;

    //--------------------------------------------------------------------------------
    // Row baseline
    //--------------------------------------------------------------------------------

    public int ResolveLow(ReportCellStyle style)
    {
        if (!lows.TryGetValue(style, out var low))
        {
            low = style.Alignment is { Vertical: VerticalAlignment.Bottom, Direction: TextDirection.Horizontal }
                ? Math.Max(MeasureLow(style.Font), style.RunFont is null ? 0 : MeasureLow(style.RunFont))
                : 0;
            lows[style] = low;
        }

        return low;
    }

    private int MeasureLow(ReportFont font)
    {
        if (fonts.FindDesign(font) is not { } design)
        {
            return 0;
        }

        var pixelSize = PrintUnits.ToScreenPixelSize(ResolveSize(font));
        var low = FontLineMetrics.CreateScreen(design.Measure(pixelSize), pixelSize).Low;
        return font.Underline is UnderlineStyle.SingleAccounting or UnderlineStyle.DoubleAccounting
            ? Math.Max(RowBaseline.MinLow, low) + (AccountingUnderlines * design.MeasureUnderline(pixelSize, font.Underline == UnderlineStyle.DoubleAccounting))
            : low;
    }
}
