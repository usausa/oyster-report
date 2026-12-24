namespace OysterReport.Internal;

internal static class StandardFontTable
{
    private static readonly FontDesign MsProportional = new(256, 220, 36, 0, 128, 78, 17, 19, true);

    private static readonly FontDesign MsFixed = MsProportional with { SpaceWidth = 128 };

    private static readonly FontDesign MsProportionalMincho = MsProportional with { UnderlineTop = 24, UnderlineThickness = 12 };

    private static readonly FontDesign MsFixedMincho = MsFixed with { UnderlineTop = 24, UnderlineThickness = 12 };

    private static readonly FontDesign Meiryo = new(2048, 2171, 901, 0, 1272, 696, 205, 102, true);

    private static readonly FontDesign MeiryoUi = new(2048, 2171, 430, 0, 1272, 696, 205, 102, true);

    private static readonly FontDesign YuGothic = new(2048, 2017, 619, 645, 1139, 584, 205, 104, true);

    private static readonly FontDesign YuGothicBold = new(2048, 2024, 612, 645, 1174, 584, 205, 104, true);

    private static readonly FontDesign YuGothicLight = new(2048, 2026, 610, 645, 1098, 584, 205, 104, true);

    private static readonly FontDesign YuGothicMedium = new(2048, 2028, 608, 645, 1137, 584, 205, 104, true);

    private static readonly FontDesign YuMincho = new(2048, 2038, 598, 645, 1110, 532, 205, 104, true);

    private static readonly FontDesign BizFixed = new(2048, 1802, 246, 0, 1024, 1024, 246, 102, true);

    private static readonly FontDesign BizProportionalGothic = new(2048, 1802, 246, 0, 1556, 683, 246, 102, true);

    private static readonly FontDesign BizProportionalMincho = new(2048, 1802, 246, 0, 1393, 683, 246, 102, true);

    private static readonly FontDesign SegoeUi = new(2048, 2210, 514, 0, 1104, 561, 178, 119, false);

    private static readonly FontDesign YuGothicUi = SegoeUi with { UnderlineTop = 205, UnderlineThickness = 104, IsEastAsian = true };

    private static readonly FontDesign AptosNarrow = new(2048, 2068, 563, 0, 1038, 463, 100, 50, false);

    private static readonly FontDesign Calibri = new(2048, 1950, 550, 0, 1038, 463, 232, 134, false);

    private static readonly FontDesign Cambria = new(2048, 1946, 455, 0, 1134, 451, 125, 116, false);

    private static readonly FontDesign Tahoma = new(2048, 2049, 423, 0, 1118, 640, 170, 130, false);

    private static readonly FontDesign Arial = new(2048, 1854, 434, 67, 1139, 569, 217, 150, false);

    private static readonly FontDesign TimesNewRoman = new(2048, 1825, 443, 87, 1024, 512, 223, 100, false);

    private static readonly FontDesign Verdana = new(2048, 2059, 430, 0, 1302, 720, 180, 120, false);

    private static readonly FontDesign Century = new(2048, 2019, 442, 1, 1139, 569, 205, 102, false);

    private static readonly DeviceSize[] SegoeUiSizes =
    [
        new(8d, 6, 36, 10.5d, 102, 2, 22),
        new(9d, 6, 40, 12d, 114, 3, 25),
        new(10d, 7, 45, 14.25d, 124, 4, 27),
        new(10.5d, 8, 47, 15.75d, 130, 5, 28),
        new(11d, 8, 50, 16.5d, 138, 5, 31),
        new(12d, 9, 54, 17.25d, 148, 5, 33),
        new(14d, 10, 63, 20.25d, 171, 6, 38)
    ];

    private static readonly Dictionary<string, StandardFont> Fonts = new(StringComparer.OrdinalIgnoreCase)
    {
        ["ＭＳ Ｐゴシック"] = new(MsProportional),
        ["MS PGothic"] = new(MsProportional),
        ["ＭＳ ゴシック"] = new(MsFixed),
        ["MS Gothic"] = new(MsFixed),
        ["MS UI Gothic"] = new(MsProportional),
        ["ＭＳ Ｐ明朝"] = new(MsProportionalMincho),
        ["MS PMincho"] = new(MsProportionalMincho),
        ["ＭＳ 明朝"] = new(MsFixedMincho),
        ["MS Mincho"] = new(MsFixedMincho),
        ["游ゴシック"] = new(YuGothic) { Bold = YuGothicBold },
        ["Yu Gothic"] = new(YuGothic) { Bold = YuGothicBold },
        ["游ゴシック Light"] = new(YuGothicLight) { Bold = YuGothicLight, Sizes = [new(10d, 7, 45, 16.5d, 140, 6, 37)] },
        ["Yu Gothic Light"] = new(YuGothicLight) { Bold = YuGothicLight, Sizes = [new(10d, 7, 45, 16.5d, 140, 6, 37)] },
        ["游ゴシック Medium"] = new(YuGothicMedium) { Bold = YuGothicMedium },
        ["Yu Gothic Medium"] = new(YuGothicMedium) { Bold = YuGothicMedium },
        ["游明朝"] = new(YuMincho) { Bold = YuMincho },
        ["Yu Mincho"] = new(YuMincho) { Bold = YuMincho },
        ["Yu Gothic UI"] = new(YuGothicUi) { Bold = YuGothicUi with { MaxDigitWidth = 1180 }, Sizes = SegoeUiSizes, HasDeviceMetrics = true },
        ["メイリオ"] = new(Meiryo) { Bold = Meiryo with { MaxDigitWidth = 1386 } },
        ["Meiryo"] = new(Meiryo) { Bold = Meiryo with { MaxDigitWidth = 1386 } },
        ["Meiryo UI"] = new(MeiryoUi) { Bold = MeiryoUi with { MaxDigitWidth = 1386 }, Sizes = [new(9d, 7, 47, 12d, 109, 3, 21)], HasDeviceMetrics = true },
        ["BIZ UDゴシック"] = new(BizFixed) { Bold = BizFixed },
        ["BIZ UDGothic"] = new(BizFixed) { Bold = BizFixed },
        ["BIZ UDPゴシック"] = new(BizProportionalGothic) { Bold = BizProportionalGothic },
        ["BIZ UDPGothic"] = new(BizProportionalGothic) { Bold = BizProportionalGothic },
        ["BIZ UD明朝 Medium"] = new(BizFixed),
        ["BIZ UDMincho Medium"] = new(BizFixed),
        ["BIZ UDP明朝 Medium"] = new(BizProportionalMincho),
        ["BIZ UDPMincho Medium"] = new(BizProportionalMincho),
        ["Aptos Narrow"] = new(AptosNarrow) { Bold = AptosNarrow, Sizes = [new(11d, 7, 47, 15d, 127, 4, 26)] },
        ["Calibri"] = new(Calibri) { Bold = Calibri, Sizes = [new(11d, 7, 47, 15d, 121, 4, 25)] },
        ["Cambria"] = new(Cambria) { Bold = Cambria with { MaxDigitWidth = 1213, UnderlineTop = 105, UnderlineThickness = 156 } },
        ["Segoe UI"] = new(SegoeUi) { Bold = SegoeUi with { MaxDigitWidth = 1178 }, Sizes = SegoeUiSizes, HasDeviceMetrics = true },
        ["Tahoma"] = new(Tahoma) { Bold = Tahoma with { MaxDigitWidth = 1304, UnderlineTop = 144, UnderlineThickness = 201 } },
        ["Arial"] = new(Arial)
        {
            Bold = Arial with { UnderlineThickness = 215 },
            Sizes =
            [
                new(8d, 6, 37, 11.25d, 85, 3, 15),
                new(9d, 7, 42, 12d, 93, 3, 16),
                new(10d, 7, 46, 12.75d, 103, 3, 18),
                new(10.5d, 8, 49, 13.5d, 110, 3, 20),
                new(11d, 8, 51, 14.25d, 114, 3, 20),
                new(12d, 9, 56, 15d, 123, 3, 22),
                new(14d, 11, 65, 18d, 143, 4, 26)
            ],
            HasDeviceMetrics = true
        },
        ["Times New Roman"] = new(TimesNewRoman)
        {
            Bold = TimesNewRoman with { UnderlineThickness = 195 },
            Sizes =
            [
                new(8d, 6, 34, 11.25d, 87, 3, 16),
                new(9d, 6, 38, 12d, 96, 3, 18),
                new(10d, 6, 42, 12.75d, 106, 3, 20),
                new(10.5d, 7, 44, 13.5d, 112, 3, 21),
                new(11d, 7, 46, 15d, 116, 4, 22),
                new(12d, 8, 50, 15.75d, 126, 4, 24),
                new(14d, 9, 59, 18.75d, 145, 5, 28)
            ],
            HasDeviceMetrics = true
        },
        ["Verdana"] = new(Verdana)
        {
            Bold = Verdana with { MaxDigitWidth = 1456, UnderlineTop = 139, UnderlineThickness = 211 },
            Sizes =
            [
                new(8d, 7, 43, 10.5d, 88, 2, 13),
                new(9d, 8, 48, 11.25d, 100, 2, 16),
                new(11d, 10, 58, 14.25d, 122, 3, 21),
                new(12d, 10, 64, 15d, 129, 3, 21),
                new(14d, 12, 74, 18d, 150, 4, 25)
            ],
            HasDeviceMetrics = true
        },
        ["Century"] = new(Century)
        {
            Sizes =
            [
                new(8d, 6, 37, 12.75d, 88, 4, 14),
                new(9d, 7, 42, 13.5d, 98, 4, 16),
                new(12d, 9, 56, 15.75d, 128, 4, 22)
            ],
            HasDeviceMetrics = true
        }
    };

    public static StandardFontMetrics? Find(string fontFamilyName, double fontSizePoints)
    {
        if (!Fonts.TryGetValue(fontFamilyName, out var font))
        {
            return null;
        }

        var metrics = StandardFontMetrics.Create(fontSizePoints, font.Regular);
        foreach (var size in font.Sizes)
        {
            if (size.FontSize.Equals(fontSizePoints))
            {
                return new StandardFontMetrics(size.MaxDigitWidth, size.PrintMaxDigitWidth, size.RowHeight, size.PrintRowHeight, size.Low, size.PrintLow, metrics.PrintSpaceWidth);
            }
        }

        return metrics;
    }

    public static StandardFont? FindFont(string fontFamilyName) => Fonts.GetValueOrDefault(fontFamilyName);
}

internal sealed record StandardFont(FontDesign Regular)
{
    public FontDesign Bold { get; init; } = Regular with { IsEmboldened = true };

    public DeviceSize[] Sizes { get; init; } = [];

    public bool HasDeviceMetrics { get; init; }
}

internal readonly record struct DeviceSize(double FontSize, int MaxDigitWidth, int PrintMaxDigitWidth, double RowHeight, int PrintRowHeight, int Low, int PrintLow);
