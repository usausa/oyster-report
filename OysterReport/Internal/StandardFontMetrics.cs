namespace OysterReport.Internal;

internal readonly record struct FontPixelMetrics(int Ascent, int Descent, int ExternalLeading, int MaxDigitWidth)
{
    public int CellPadding => (MaxDigitWidth + 3) / 4;
}

internal readonly record struct FontLineMetrics(int Baseline, int Low, int Height)
{
    public const int ScreenRowPadding = 1;
    public const int PrintRowPadding = 8;

    private const int EastAsianPrintLeading = 2;

    public static FontLineMetrics CreateScreen(FontPixelMetrics metrics, int pixelSize)
    {
        var leading = metrics.ExternalLeading / 2;
        var overhang = metrics.Ascent - pixelSize + leading;
        return new FontLineMetrics(
            leading + metrics.Ascent,
            Math.Max((metrics.ExternalLeading - 1) / 2, overhang) + metrics.Descent,
            Math.Max(pixelSize, leading + metrics.Ascent + overhang) + metrics.Descent + ScreenRowPadding);
    }

    public static FontLineMetrics CreatePrint(FontPixelMetrics metrics, int pixelSize, bool isEastAsian)
    {
        var leading = metrics.ExternalLeading / 2;
        var overhang = metrics.Ascent - pixelSize + leading;
        var body = leading + metrics.Ascent + overhang;
        var extended = metrics.Ascent + (isEastAsian ? EastAsianPrintLeading : metrics.ExternalLeading);
        var margin = (metrics.ExternalLeading + 1) / 2;
        if (extended > body)
        {
            return new FontLineMetrics(extended, metrics.Descent, extended + metrics.Descent + Math.Max(PrintRowPadding, margin));
        }

        var baseline = Math.Max(leading + metrics.Ascent, pixelSize + margin - PrintRowPadding);
        return new FontLineMetrics(baseline, overhang + metrics.Descent, baseline + metrics.Descent + Math.Max(overhang + PrintRowPadding, margin));
    }
}

internal sealed record StandardFontMetrics(int MaxDigitWidth, int PrintMaxDigitWidth, double RowHeight, int PrintRowHeight, int Low, int PrintLow, int PrintSpaceWidth)
{
    public double LowRatio => (double)(PrintLow + FontLineMetrics.PrintRowPadding) / (Low + FontLineMetrics.ScreenRowPadding);

    public static StandardFontMetrics Create(double fontSize, FontDesign design)
    {
        var screenSize = PrintUnits.ToScreenPixelSize(fontSize);
        var screen = design.Measure(screenSize);
        var screenLine = FontLineMetrics.CreateScreen(screen, screenSize);

        var printSize = PrintUnits.ToPrintPixelSize(fontSize, PrintUnits.FullScalePercent);
        var print = design.Measure(printSize);
        var printLine = FontLineMetrics.CreatePrint(print, printSize, design.IsEastAsian);

        return new StandardFontMetrics(
            screen.MaxDigitWidth,
            print.MaxDigitWidth,
            PrintUnits.ToPointFromPixels(screenLine.Height),
            printLine.Height,
            screenLine.Low,
            printLine.Low,
            design.MeasureSpace(printSize));
    }
}
