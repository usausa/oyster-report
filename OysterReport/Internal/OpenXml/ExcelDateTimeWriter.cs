namespace OysterReport.Internal.OpenXml;

using System.Runtime.CompilerServices;

internal static class ExcelDateTimeWriter
{
    private const long SecondsPerMinute = 60;
    private const long SecondsPerHour = 3600;
    private const long SecondsPerDay = 86400;

    private const int MaxSerial = 2958465;
    private const int Date1904Offset = 1462;
    private const int LeapDaySerial = 60;
    private const int DayNumberOffset = 693593;

    public static bool TryWrite(ref DefaultInterpolatedStringHandler builder, double value, bool isNegative, bool date1904, ExcelFormatSection section)
    {
        var unit = section.SecondDecimals switch
        {
            0 => 1,
            1 => 10,
            2 => 100,
            _ => 1000
        };
        var days = Math.Floor(value);
        var units = (days * SecondsPerDay * unit) + Math.Round((value - days) * SecondsPerDay * unit, MidpointRounding.AwayFromZero);
        var offset = date1904 ? Date1904Offset : 0;
        if (units >= (MaxSerial + 1L - offset) * SecondsPerDay * unit)
        {
            return false;
        }

        if (isNegative)
        {
            builder.AppendLiteral("-");
        }

        var seconds = (long)(units / unit);
        var time = seconds % SecondsPerDay;
        var hour = (int)(time / SecondsPerHour);
        var serial = (int)(seconds / SecondsPerDay) + offset;
        var (year, month, day) = ResolveDate(serial);
        foreach (var token in section.Tokens)
        {
            switch (token.Type)
            {
                case ExcelFormatTokenType.Year:
                    WriteNumber(ref builder, token.Length == 2 ? year % 100 : year, token.Length, section.Numeral);
                    break;
                case ExcelFormatTokenType.Month:
                    WriteNumber(ref builder, month, token.Length, section.Numeral);
                    break;
                case ExcelFormatTokenType.MonthName:
                    var monthName = token.Length == 3 ? section.Names.GetAbbreviatedMonthName(month) : section.Names.GetMonthName(month);
                    builder.AppendFormatted(token.Length == 5 ? monthName.AsSpan(0, 1) : monthName);
                    break;
                case ExcelFormatTokenType.Day:
                    WriteNumber(ref builder, day, token.Length, section.Numeral);
                    break;
                case ExcelFormatTokenType.DayName or ExcelFormatTokenType.JapaneseDayName:
                    var names = token.Type == ExcelFormatTokenType.DayName ? section.Names : JapaneseCalendarNames.Names;
                    var dayOfWeek = (DayOfWeek)((serial + 6) % 7);
                    builder.AppendLiteral(token.Length == 3 ? names.GetAbbreviatedDayName(dayOfWeek) : names.GetDayName(dayOfWeek));
                    break;
                case ExcelFormatTokenType.Era:
                    builder.AppendLiteral(JapaneseCalendarNames.ResolveEra(serial).GetName(token.Length));
                    break;
                case ExcelFormatTokenType.EraYear:
                    var eraYear = year - JapaneseCalendarNames.ResolveEra(serial).YearOffset;
                    if ((eraYear == 1) && !String.IsNullOrEmpty(token.Text))
                    {
                        builder.AppendLiteral(token.Text);
                    }
                    else
                    {
                        WriteNumber(ref builder, eraYear, token.Length, section.Numeral);
                    }
                    break;
                case ExcelFormatTokenType.Hour:
                    WriteNumber(ref builder, section.HasAmPm ? ((hour + 11) % 12) + 1 : hour, token.Length, section.Numeral);
                    break;
                case ExcelFormatTokenType.Minute:
                    WriteNumber(ref builder, (time / SecondsPerMinute) % 60, token.Length, section.Numeral);
                    break;
                case ExcelFormatTokenType.Second:
                    WriteNumber(ref builder, time % SecondsPerMinute, token.Length, section.Numeral);
                    break;
                case ExcelFormatTokenType.SecondFraction:
                    builder.AppendLiteral(".");
                    WriteNumber(ref builder, (long)units % unit, token.Length, section.Numeral);
                    break;
                case ExcelFormatTokenType.ElapsedHour:
                    WriteNumber(ref builder, seconds / SecondsPerHour, token.Length, section.Numeral);
                    break;
                case ExcelFormatTokenType.ElapsedMinute:
                    WriteNumber(ref builder, seconds / SecondsPerMinute, token.Length, section.Numeral);
                    break;
                case ExcelFormatTokenType.ElapsedSecond:
                    WriteNumber(ref builder, seconds, token.Length, section.Numeral);
                    break;
                case ExcelFormatTokenType.AmPm:
                    builder.AppendFormatted(hour < 12 ? token.Text.AsSpan(0, token.Length) : token.Text.AsSpan(token.Length + 1));
                    break;
                default:
                    builder.AppendLiteral(token.Text);
                    break;
            }
        }

        return true;
    }

    private static (int Year, int Month, int Day) ResolveDate(int serial)
    {
        if (serial is 0 or LeapDaySerial)
        {
            return serial == 0 ? (1900, 1, 0) : (1900, 2, 29);
        }

        var (year, month, day) = DateOnly.FromDayNumber(DayNumberOffset + serial + (serial < LeapDaySerial ? 1 : 0));
        return (year, month, day);
    }

    private static void WriteNumber(ref DefaultInterpolatedStringHandler builder, long value, int width, ExcelNumeralType numeral)
    {
        if (numeral == ExcelNumeralType.None)
        {
            ExcelNumberWriter.WritePadded(ref builder, value, width);
        }
        else
        {
            JapaneseNumeral.WriteDateNumber(ref builder, value, width, numeral);
        }
    }
}
