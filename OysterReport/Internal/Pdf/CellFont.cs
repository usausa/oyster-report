namespace OysterReport.Internal.Pdf;

using System.Text;

internal readonly record struct TextExtent(int Width, double Spacing, bool HasMissingGlyph);

internal readonly record struct TextRule(int Top, int Thickness);

internal sealed class CellFont
{
    private const int AccountingUnderlines = 3;
    private const int OverhangRatio = 5;
    private const int ZeroWidthNoBreakSpace = 0xFEFF;
    private const int WordJoiner = 0x2060;

    private const double SpacingTolerance = 1d;

    private const double TypicalInkMargin = 0.05d;
    private const double TypicalInkAscent = 0.83d;
    private const double TypicalInkDescent = 0.07d;

    private readonly uint unitsPerEm;
    private readonly int fullWidth;
    private readonly int boldAdvance;

    public TrueTypeFont Face { get; }

    public PdfColor Color { get; }

    public bool SimulateBold { get; }

    public bool SimulateItalic { get; }

    public int PixelSize { get; }

    public int Padding { get; }

    public int DigitWidth { get; }

    public int Overhang { get; }

    public int Ascent { get; }

    public int Descent { get; }

    public int RotatedAscent { get; }

    public int DrawnAscent { get; }

    public int DrawnDescent { get; }

    public FontLineMetrics Line { get; }

    public int LinePitch { get; }

    public int LineBaseline { get; }

    public int LineLow { get; }

    public double WidthScale => (double)fullWidth / PixelSize;

    public UnderlineStyle Underline { get; }

    public bool Strikeout { get; }

    public bool IsAccounting => Underline is UnderlineStyle.SingleAccounting or UnderlineStyle.DoubleAccounting;

    public CellFont(ReportFont source, PdfFont font, FontDesign? design, int scalePercent)
    {
        Face = font.Face;
        Color = PdfGenerator.ToColor(source.ColorHex);
        SimulateBold = font.SimulateBold;
        SimulateItalic = font.SimulateItalic;
        PixelSize = Math.Max(1, PrintUnits.ToPrintPixelSize(font.Size, scalePercent));

        var drawn = Face.Design.Measure(PixelSize);
        DrawnAscent = drawn.Ascent;
        DrawnDescent = drawn.Descent;
        DigitWidth = Math.Max(1, drawn.MaxDigitWidth + (font.SimulateBold ? 1 : 0));

        design ??= font.SimulateBold ? Face.Design with { IsEmboldened = true } : Face.Design;
        var metrics = design.Measure(PixelSize);
        Padding = metrics.CellPadding;
        Overhang = source.Italic ? metrics.Ascent / OverhangRatio : 0;
        Ascent = metrics.Ascent;
        Descent = metrics.Descent;
        RotatedAscent = design.MeasureRotatedAscent(PixelSize);
        unitsPerEm = (uint)Face.UnitsPerEm;
        boldAdvance = SimulateBold ? 1 : 0;
        fullWidth = Face.IsMonospaced ? (PixelSize + 1) / 2 * 2 : PixelSize;

        Underline = source.Underline;
        Strikeout = source.Strikeout;
        Line = CreateLine(design.IsEastAsian, metrics, PixelSize);

        var fullSize = PrintUnits.ToPrintPixelSize(font.Size, PrintUnits.FullScalePercent);
        var full = CreateLine(design.IsEastAsian, design.Measure(fullSize), fullSize);
        LinePitch = Math.Max(1, PrintUnits.ScaleDots(full.Height, scalePercent));
        LineBaseline = LinePitch - PrintUnits.ScaleDots(full.Height - full.Baseline, scalePercent);
        LineLow = PrintUnits.ScaleDots(full.Low + FontLineMetrics.PrintRowPadding, scalePercent);
    }

    private FontLineMetrics CreateLine(bool isEastAsian, FontPixelMetrics metrics, int pixelSize)
    {
        var line = FontLineMetrics.CreatePrint(metrics, pixelSize, isEastAsian);
        if (!IsAccounting)
        {
            return line;
        }

        var (first, second) = CreateUnderline(pixelSize, Face.Design.Measure(pixelSize).Descent);
        var extra = Underline == UnderlineStyle.SingleAccounting ? AccountingUnderlines * first.Thickness : second.Top + second.Thickness - first.Top;
        return line with { Low = line.Low + extra, Height = line.Height + extra };
    }

    //--------------------------------------------------------------------------------
    // Width
    //--------------------------------------------------------------------------------

    public static bool IsInvisible(int codePoint) =>
        (codePoint < ' ') || (codePoint is ZeroWidthNoBreakSpace or WordJoiner);

    public int MeasureCharacter(int codePoint) =>
        IsInvisible(codePoint) ? 0 : ToDots(Face.GetAdvanceWidth(Face.GetGlyphId(codePoint))) + boldAdvance;

    public int MeasureRotatedCharacter(int codePoint) =>
        IsInvisible(codePoint) ? 0 : ToRotatedDots(Face.GetAdvanceWidth(Face.GetGlyphId(codePoint))) + boldAdvance;

    public bool TryMeasureVertical(int codePoint, out double height)
    {
        var glyphId = Face.GetVerticalGlyphId(codePoint);
        height = (double)Face.GetAdvanceHeight(glyphId) * fullWidth / unitsPerEm;
        return glyphId != Face.GetGlyphId(codePoint);
    }

    public bool TryMeasureInk(Rune rune, bool isStacked, out TextBox ink)
    {
        if (Face.IsCompactFont)
        {
            var margin = TypicalInkMargin * PixelSize;
            ink = new TextBox(margin, -TypicalInkAscent * PixelSize, MeasureCharacter(rune.Value) - margin, TypicalInkDescent * PixelSize);
            return !IsInvisible(rune.Value) && !Rune.IsWhiteSpace(rune);
        }

        var hasOutline = Face.TryGetGlyphBounds(isStacked ? Face.GetVerticalGlyphId(rune.Value) : Face.GetGlyphId(rune.Value), out var bounds);
        var scale = (double)fullWidth / unitsPerEm;
        ink = new TextBox(bounds.Left * scale, bounds.Top * scale, bounds.Right * scale, bounds.Bottom * scale);
        return hasOutline && !IsInvisible(rune.Value);
    }

    public TextExtent Measure(ReadOnlySpan<char> text) => Measure(text, false);

    public TextExtent MeasureRotated(ReadOnlySpan<char> text) => Measure(text, true);

    private TextExtent Measure(ReadOnlySpan<char> text, bool isRotated)
    {
        var width = 0;
        var units = 0L;
        var count = 0;
        var hasMissingGlyph = false;
        foreach (var rune in text.EnumerateRunes())
        {
            if (IsInvisible(rune.Value))
            {
                continue;
            }

            hasMissingGlyph |= !Face.TryGetGlyphId(rune.Value, out var glyphId);
            var advance = Face.GetAdvanceWidth(glyphId);
            units += advance;
            width += isRotated ? ToRotatedDots(advance) : ToDots(advance);
            count++;
        }

        width += boldAdvance * count;
        var rest = width - ((double)units * (isRotated ? PixelSize : fullWidth) / unitsPerEm);
        return new TextExtent(width, Math.Abs(rest) < SpacingTolerance ? 0d : rest / count, hasMissingGlyph);
    }

    private int ToDots(int advance) =>
        advance == unitsPerEm ? fullWidth : (int)(((2u * (uint)advance * (uint)PixelSize) + unitsPerEm) / (2u * unitsPerEm));

    private int ToRotatedDots(int advance)
    {
        var width = ((2L * FontDesign.RotatedPrecision * advance * PixelSize) + unitsPerEm) / (2L * unitsPerEm);
        return (int)((width + (FontDesign.RotatedPrecision / 2)) / FontDesign.RotatedPrecision);
    }

    //--------------------------------------------------------------------------------
    // Rule
    //--------------------------------------------------------------------------------

    public (TextRule First, TextRule Second) CreateUnderline() => CreateUnderline(PixelSize, DrawnDescent);

    private (TextRule First, TextRule Second) CreateUnderline(int pixelSize, int descent)
    {
        var top = Scale(-Face.UnderlinePosition, pixelSize);
        var thickness = Scale(Face.UnderlineThickness, pixelSize);
        if (Underline is UnderlineStyle.Double or UnderlineStyle.DoubleAccounting)
        {
            var interval = 2 * thickness;
            if (top + interval + thickness > descent)
            {
                thickness = 2 * descent / 7;
                interval = (2 * thickness) + 1;
                top = descent - interval - thickness;
            }

            top = Underline == UnderlineStyle.DoubleAccounting ? descent : top;
            return (new TextRule(top, thickness), new TextRule(top + interval, thickness));
        }

        if (top + thickness > descent)
        {
            thickness = descent / 4;
            top = descent - 1 - thickness;
        }

        return (new TextRule(Underline == UnderlineStyle.SingleAccounting ? descent : top, thickness), default);
    }

    public TextRule CreateStrikeout()
    {
        var thickness = Scale(Face.StrikeoutSize, PixelSize);
        return new TextRule(Scale(-Face.StrikeoutPosition, PixelSize) - (thickness / 2), thickness);
    }

    private int Scale(int value, int pixelSize) => (int)Math.Floor(((double)value * pixelSize / unitsPerEm) + 0.5d);
}
