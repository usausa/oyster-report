namespace OysterReport.Internal;

internal static class PrintUnits
{
    public const double DotsPerPixel = DotsPerInch / PixelsPerInch;
    public const int FullScalePercent = 100;

    private const double PointsPerInch = 72d;
    private const double PixelsPerInch = 96d;
    private const double DotsPerInch = 600d;
    private const double TwipsPerPoint = 20d;
    private const double SubpixelsPerPixel = 4d;
    private const double PointsPerSubpixel = PointsPerInch / PixelsPerInch / SubpixelsPerPixel;

    private const double ColumnWidthGranularity = 256d;
    private const double ColumnWidthRoundingOffset = 128d;
    private const double DefaultColumnPixelGranularity = 8d;
    private const double TwipTolerance = 1e-6;

    public static double ToPoint(double dots) => dots * PointsPerInch / DotsPerInch;

    public static double ToExactDots(double points) => points * DotsPerInch / PointsPerInch;

    public static int ToDots(double points) => (int)Math.Round(ToExactDots(points), MidpointRounding.AwayFromZero);

    public static double ToPointFromPixels(double pixels) => pixels * PointsPerInch / PixelsPerInch;

    public static int ToScreenPixelSize(double points) => (int)Math.Round(points * PixelsPerInch / PointsPerInch, MidpointRounding.AwayFromZero);

    public static int ToPrintPixelSize(double points, int scalePercent)
    {
        var twips = Math.Round(points * TwipsPerPoint * scalePercent / FullScalePercent, MidpointRounding.AwayFromZero);
        return (int)Math.Round(twips * DotsPerInch / (PointsPerInch * TwipsPerPoint), MidpointRounding.AwayFromZero);
    }

    public static int ScaleDots(int dots, int scalePercent) => ((dots * scalePercent) + (FullScalePercent / 2)) / FullScalePercent;

    public static double ToMarginPoint(double inches) => ToPoint(Math.Floor(inches * DotsPerInch));

    public static double ToColumnWidthPoint(double width, ReportMeasurementProfile profile)
    {
        var characters = ((ColumnWidthGranularity * width) + Math.Floor(ColumnWidthRoundingOffset / profile.MaxDigitWidth)) / ColumnWidthGranularity;
        return ToColumnWidthPointFromPixels(Math.Floor(characters * profile.MaxDigitWidth), profile);
    }

    public static double ToDefaultColumnWidthPoint(double baseColumnWidth, ReportMeasurementProfile profile)
    {
        var padding = (2d * Math.Ceiling(profile.MaxDigitWidth / 4d)) + 1d;
        var pixels = (baseColumnWidth * profile.MaxDigitWidth) + padding;
        return ToColumnWidthPointFromPixels(Math.Ceiling(pixels / DefaultColumnPixelGranularity) * DefaultColumnPixelGranularity, profile);
    }

    private static double ToColumnWidthPointFromPixels(double pixels, ReportMeasurementProfile profile) =>
        ToPoint(Math.Round(Math.Max(0d, pixels) * profile.PrintMaxDigitWidth / profile.MaxDigitWidth * profile.ColumnWidthAdjustment, MidpointRounding.AwayFromZero));

    public static double ToColumnOffsetPoint(double pixels, ReportMeasurementProfile profile) =>
        ToPoint(pixels * profile.PrintMaxDigitWidth / profile.MaxDigitWidth * profile.ColumnWidthAdjustment);

    public static double ToRowOffsetPoint(double points, ReportMeasurementProfile profile) =>
        ToPoint(points * profile.PrintRowHeight / profile.RowHeight);

    public static double ToRowHeightPoint(double height, ReportMeasurementProfile profile)
    {
        var twips = Math.Floor((Math.Max(0d, height) * TwipsPerPoint) + TwipTolerance);
        var points = Math.Round(twips / (PointsPerSubpixel * TwipsPerPoint), MidpointRounding.AwayFromZero) * PointsPerSubpixel;
        var subdots = Math.Round(points * profile.PrintRowHeight * SubpixelsPerPixel / profile.RowHeight, MidpointRounding.AwayFromZero);
        return ToPoint(Math.Floor(subdots / SubpixelsPerPixel));
    }
}
