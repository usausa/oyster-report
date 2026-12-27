namespace OysterReport.Internal.Pdf;

using System.Text;

internal readonly record struct TextExtent(int Width, double Spacing, bool HasMissingGlyph);

internal readonly record struct TextRule(int Top, int Thickness);

internal sealed class CellFont
{
    private const int AccountingUnderlines = 3;
    private const int EmboldenedSizeStep = 50;
    private const int WidthScaleBits = 16;
    private const uint LinearWidthRounding = 1u << 15;
    private const uint InstructedWidthRounding = LinearWidthRounding + (1u << 9);
    private const int OverhangRatio = 5;
    private const int ZeroWidthNoBreakSpace = 0xFEFF;
    private const int WordJoiner = 0x2060;

    private const double SpacingTolerance = 1d;

    private const double TypicalInkMargin = 0.05d;
    private const double TypicalInkAscent = 0.83d;
    private const double TypicalInkDescent = 0.07d;

    private readonly uint unitsPerEm;
    private readonly int boldAdvance;
    private readonly int deviceWidths;
    private readonly uint linearScale;
    private readonly uint instructedScale;
    private readonly bool isEastAsian;
    private readonly FontPixelMetrics metrics;

    public TrueTypeFont Face { get; }

    public PdfColor Color { get; }

    public bool SimulateBold { get; }

    public bool SimulateItalic { get; }

    public int PixelSize { get; }

    public int FullWidth { get; }

    public int Padding => metrics.CellPadding;

    public int DigitWidth { get; }

    public int Overhang { get; }

    public int Ascent => metrics.Ascent;

    public int Descent => metrics.Descent;

    public int RotatedAscent { get; }

    public int DrawnAscent { get; }

    public int DrawnDescent { get; }

    public FontLineMetrics Line { get; }

    public int LinePitch { get; }

    public int LineBaseline { get; }

    public int LineLow { get; }

    public double WidthScale => (double)FullWidth / PixelSize;

    public UnderlineStyle Underline { get; }

    public bool Strikeout { get; }

    public bool HasRule => (Underline != UnderlineStyle.None) || Strikeout;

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

        design ??= font.SimulateBold ? Face.Design with { IsEmboldened = true } : Face.Design;
        isEastAsian = design.IsEastAsian;
        metrics = design.Measure(PixelSize);
        Overhang = source.Italic ? metrics.Ascent / OverhangRatio : 0;
        RotatedAscent = design.MeasureRotatedAscent(PixelSize);
        unitsPerEm = (uint)Face.UnitsPerEm;
        boldAdvance = SimulateBold ? 1 : 0;
        FullWidth = Face.IsMonospaced ? (PixelSize + 1) / 2 * 2 : PixelSize;
        deviceWidths = Face.FindDeviceWidths(PixelSize);
        linearScale = CreateWidthScale(PixelSize);
        instructedScale = SimulateBold ? CreateWidthScale(PixelSize - ((PixelSize - 1) / EmboldenedSizeStep)) : linearScale;
        DigitWidth = MeasureDigit();

        Underline = source.Underline;
        Strikeout = source.Strikeout;
        Line = CreateLine(metrics, PixelSize);

        var fullSize = PrintUnits.ToPrintPixelSize(font.Size, PrintUnits.FullScalePercent);
        var full = CreateLine(design.Measure(fullSize), fullSize);
        LinePitch = Math.Max(1, PrintUnits.ScaleDots(full.Height, scalePercent));
        LineBaseline = LinePitch - PrintUnits.ScaleDots(full.Height - full.Baseline, scalePercent);
        LineLow = PrintUnits.ScaleDots(full.Low + FontLineMetrics.PrintRowPadding, scalePercent);
    }

    public (int Baseline, int Low) MeasureSuperscript(CellFont script, int rise)
    {
        var line = FontLineMetrics.CreatePrint(script.metrics with { ExternalLeading = metrics.ExternalLeading }, script.PixelSize, isEastAsian);
        return (Math.Max(Line.Baseline, line.Baseline + rise), Math.Max(Line.Low, line.Low - rise));
    }

    public (int Baseline, int Low) MeasureSubscript(CellFont script, int drop)
    {
        var leading = Math.Max(0, ((metrics.ExternalLeading + 1) / 2) - FontLineMetrics.PrintRowPadding);
        var low = Math.Max(Line.Low, script.Descent + drop + leading);
        return (leading > 0 ? PixelSize + low - Descent : Line.Baseline, low);
    }

    private FontLineMetrics CreateLine(FontPixelMetrics pixelMetrics, int pixelSize)
    {
        var line = FontLineMetrics.CreatePrint(pixelMetrics, pixelSize, isEastAsian);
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
        IsInvisible(codePoint) ? 0 : ToDots(Face.GetGlyphId(codePoint)) + boldAdvance;

    public bool IsFullWidth(char value) =>
        !IsInvisible(value) && (Face.GetAdvanceWidth(Face.GetGlyphId(value)) == unitsPerEm);

    public int MeasureRotatedCharacter(int codePoint) =>
        IsInvisible(codePoint) ? 0 : ToRotatedDots(Face.GetAdvanceWidth(Face.GetGlyphId(codePoint))) + boldAdvance;

    public bool TryMeasureVertical(int codePoint, out double height)
    {
        var glyphId = Face.GetVerticalGlyphId(codePoint);
        var hasForm = glyphId != Face.GetGlyphId(codePoint);
        height = hasForm ? (double)Face.GetAdvanceHeight(glyphId) * FullWidth / unitsPerEm : 0d;
        return hasForm;
    }

    public bool FitsInk(ReadOnlySpan<char> text, TextBox room)
    {
        var horizontal = (double)unitsPerEm / FullWidth;
        var vertical = (double)unitsPerEm / PixelSize;
        room = new TextBox(room.Left * horizontal, room.Top * vertical, room.Right * horizontal, room.Bottom * vertical);
        foreach (var rune in text.EnumerateRunes())
        {
            var glyphId = Face.GetGlyphId(rune.Value);
            if (!IsInvisible(rune.Value) && Face.TryGetGlyphBounds(glyphId, out var bounds) && !room.Contains(bounds with { Right = bounds.Right - Face.GetAdvanceWidth(glyphId) }))
            {
                return false;
            }
        }

        return true;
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
        var scale = (double)FullWidth / unitsPerEm;
        ink = new TextBox(bounds.Left * scale, bounds.Top * scale, bounds.Right * scale, bounds.Bottom * scale);
        return hasOutline && !IsInvisible(rune.Value);
    }

    public bool HasMissingGlyph(ReadOnlySpan<char> text)
    {
        foreach (var rune in text.EnumerateRunes())
        {
            if (!IsInvisible(rune.Value) && !Face.HasGlyph(rune.Value))
            {
                return true;
            }
        }

        return false;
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
            width += isRotated ? ToRotatedDots(advance) : ToDots(glyphId, advance);
            count++;
        }

        return CreateExtent(width + (boldAdvance * count), units, count, isRotated ? PixelSize : FullWidth, hasMissingGlyph);
    }

    public TextExtent MeasureLine(ReadOnlySpan<char> text, int availableWidth, out int length)
    {
        var width = 0;
        var units = 0L;
        var count = 0;
        var hasMissingGlyph = false;
        length = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            var advance = 0;
            var next = width;
            if (!IsInvisible(rune.Value))
            {
                hasMissingGlyph |= !Face.TryGetGlyphId(rune.Value, out var glyphId);
                advance = Face.GetAdvanceWidth(glyphId);
                next += ToDots(glyphId, advance) + boldAdvance;
                count++;
            }

            if ((next > availableWidth) && !TextBreaker.IsSpace(text[length]))
            {
                count -= IsInvisible(rune.Value) ? 0 : 1;
                break;
            }

            width = next;
            units += advance;
            length += rune.Utf16SequenceLength;
        }

        return CreateExtent(width, units, count, FullWidth, hasMissingGlyph);
    }

    private TextExtent CreateExtent(int width, long units, int count, int size, bool hasMissingGlyph)
    {
        var rest = width - ((double)units * size / unitsPerEm);
        return new TextExtent(width, Math.Abs(rest) < SpacingTolerance ? 0d : rest / count, hasMissingGlyph);
    }

    private int MeasureDigit()
    {
        var width = 1;
        for (var digit = '0'; digit <= '9'; digit++)
        {
            width = Math.Max(width, MeasureCharacter(digit));
        }

        return width;
    }

    private uint CreateWidthScale(int pixelSize) =>
        (((uint)pixelSize << (WidthScaleBits + 1)) + unitsPerEm) / (2u * unitsPerEm);

    private int ToDots(int glyphId) => ToDots(glyphId, Face.GetAdvanceWidth(glyphId));

    private int ToDots(int glyphId, int advance)
    {
        if (deviceWidths >= 0)
        {
            return Face.GetDeviceWidth(deviceWidths, glyphId);
        }

        if (Face.HasNonlinearWidths && (PixelSize < Face.GetLinearSize(glyphId)))
        {
            return (int)((((ulong)(uint)advance * instructedScale) + InstructedWidthRounding) >> WidthScaleBits);
        }

        return advance == unitsPerEm ? FullWidth : (int)((((ulong)(uint)advance * linearScale) + LinearWidthRounding) >> WidthScaleBits);
    }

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
