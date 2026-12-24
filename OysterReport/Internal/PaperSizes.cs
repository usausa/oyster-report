namespace OysterReport.Internal;

internal static class PaperSizes
{
    private const double PointsPerInch = 72d;
    private const double MillimetersPerInch = 25.4d;

    public static readonly Func<PaperSize, (double Width, double Height)> DefaultResolver = Resolve;

    public static bool IsSupported(PaperSize paperSize) => TryGetSize(paperSize, out _);

    private static (double Width, double Height) Resolve(PaperSize paperSize) =>
        TryGetSize(paperSize, out var size) ? size : Millimeters(210d, 297d);

    private static bool TryGetSize(PaperSize paperSize, out (double Width, double Height) size)
    {
        size = (int)paperSize switch
        {
            0 or 9 or 10 or 55 => Millimeters(210d, 297d),
            1 or 2 or 18 or 54 => Inches(8.5d, 11d),
            3 or 17 => Inches(11d, 17d),
            4 => Inches(17d, 11d),
            5 => Inches(8.5d, 14d),
            6 => Inches(5.5d, 8.5d),
            7 => Inches(7.25d, 10.5d),
            8 or 67 => Millimeters(297d, 420d),
            11 or 61 => Millimeters(148d, 210d),
            12 => Millimeters(257d, 364d),
            13 or 62 => Millimeters(182d, 257d),
            14 or 41 => Inches(8.5d, 13d),
            15 => Millimeters(215d, 275d),
            16 => Inches(10d, 14d),
            19 => Inches(3.875d, 8.875d),
            20 => Inches(4.125d, 9.5d),
            21 => Inches(4.5d, 10.375d),
            22 => Inches(4.75d, 11d),
            23 => Inches(5d, 11.5d),
            24 => Inches(17d, 22d),
            25 => Inches(22d, 34d),
            26 => Inches(34d, 44d),
            27 => Millimeters(110d, 220d),
            28 => Millimeters(162d, 229d),
            29 => Millimeters(324d, 458d),
            30 => Millimeters(229d, 324d),
            31 => Millimeters(114d, 162d),
            32 => Millimeters(114d, 229d),
            33 or 42 => Millimeters(250d, 353d),
            34 => Millimeters(176d, 250d),
            35 => Millimeters(125d, 176d),
            36 => Millimeters(110d, 230d),
            37 => Inches(3.875d, 7.5d),
            38 => Inches(3.625d, 6.5d),
            39 => Inches(14.875d, 11d),
            40 => Inches(8.5d, 12d),
            43 => Millimeters(100d, 148d),
            44 => Inches(9d, 11d),
            45 => Inches(10d, 11d),
            46 => Inches(11d, 15d),
            47 => Millimeters(220d, 220d),
            50 or 56 => Inches(9.5d, 12d),
            51 => Inches(9.5d, 15d),
            52 => Inches(11.69d, 18d),
            53 => Inches(9.27d, 12.69d),
            57 => Millimeters(227d, 356d),
            58 => Millimeters(305d, 487d),
            59 => Inches(8.5d, 12.69d),
            60 => Millimeters(210d, 330d),
            63 or 68 => Millimeters(322d, 445d),
            64 => Millimeters(174d, 235d),
            65 => Millimeters(201d, 276d),
            66 => Millimeters(420d, 594d),
            69 => Millimeters(200d, 148d),
            70 => Millimeters(105d, 148d),
            71 => Millimeters(240d, 332d),
            72 => Millimeters(216d, 277d),
            73 => Millimeters(120d, 235d),
            74 => Millimeters(90d, 205d),
            75 => Inches(11d, 8.5d),
            76 => Millimeters(420d, 297d),
            77 => Millimeters(297d, 210d),
            78 => Millimeters(210d, 148d),
            79 => Millimeters(364d, 257d),
            80 => Millimeters(257d, 182d),
            81 => Millimeters(148d, 100d),
            82 => Millimeters(148d, 200d),
            83 => Millimeters(148d, 105d),
            84 => Millimeters(332d, 240d),
            85 => Millimeters(277d, 216d),
            86 => Millimeters(235d, 120d),
            87 => Millimeters(205d, 90d),
            88 => Millimeters(128d, 182d),
            89 => Millimeters(182d, 128d),
            90 => Inches(12d, 11d),
            91 => Millimeters(105d, 235d),
            92 => Millimeters(235d, 105d),
            _ => default
        };
        return size != default;
    }

    private static (double Width, double Height) Inches(double width, double height) =>
        (ToPoint(width), ToPoint(height));

    private static (double Width, double Height) Millimeters(double width, double height) =>
        (ToPoint(width / MillimetersPerInch), ToPoint(height / MillimetersPerInch));

    private static double ToPoint(double inches) => Math.Round(inches * PointsPerInch, 2);
}
