namespace OysterReport.Internal.OpenXml;

using System.Globalization;

internal static class JapaneseCalendarNames
{
    private static readonly Era[] Eras =
    [
        new(43586, 2018, ["R", "令", "令和"]),
        new(32516, 1988, ["H", "平", "平成"]),
        new(9856, 1925, ["S", "昭", "昭和"]),
        new(4595, 1911, ["T", "大", "大正"]),
        new(0, 1867, ["M", "明", "明治"])
    ];

    public static DateTimeFormatInfo Names { get; } = new()
    {
        DayNames = ["日曜日", "月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日"],
        AbbreviatedDayNames = ["日", "月", "火", "水", "木", "金", "土"],
        MonthNames = ["1月", "2月", "3月", "4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月", string.Empty],
        AbbreviatedMonthNames = ["1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12", string.Empty],
        AMDesignator = "午前",
        PMDesignator = "午後"
    };

    public static Era ResolveEra(int serial)
    {
        foreach (var era in Eras)
        {
            if (serial >= era.Serial)
            {
                return era;
            }
        }

        return Eras[^1];
    }

    internal sealed record Era(int Serial, int YearOffset, string[] EraNames)
    {
        public string GetName(int length) => EraNames[Math.Min(length, EraNames.Length) - 1];
    }
}
