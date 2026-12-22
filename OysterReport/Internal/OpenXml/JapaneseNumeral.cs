namespace OysterReport.Internal.OpenXml;

using System.Globalization;
using System.Runtime.CompilerServices;

internal static class JapaneseNumeral
{
    private const int GroupLength = 4;

    private static readonly NumeralSet Kanji = new("〇一二三四五六七八九", "十百千", "万億兆京", true);
    private static readonly NumeralSet Daiji = new("〇壱弐参四伍六七八九", "拾百阡", "萬億兆京", false);
    private static readonly NumeralSet FullWidth = new("０１２３４５６７８９", "十百千", "万億兆京", true);

    public static void WriteDigit(ref DefaultInterpolatedStringHandler builder, char digit, ExcelNumeralType type) =>
        builder.AppendFormatted(ResolveSet(type).Digits.AsSpan(digit - '0', 1));

    public static void WriteDateNumber(ref DefaultInterpolatedStringHandler builder, long value, int width, ExcelNumeralType type)
    {
        if ((width < 4) && (type != ExcelNumeralType.FullWidth))
        {
            if ((width == 2) && (value < 10) && (value > 0))
            {
                WriteDigit(ref builder, '0', type);
            }
            WritePositional(ref builder, value, type);
            if ((width == 2) && (value == 0))
            {
                WriteDigit(ref builder, '0', type);
            }
            return;
        }

        Span<char> buffer = stackalloc char[20];
        value.TryFormat(buffer, out var written, width == 2 ? "D2" : default, CultureInfo.InvariantCulture);
        foreach (var digit in buffer[..written])
        {
            WriteDigit(ref builder, digit, type);
        }
    }

    public static void WritePositional(ref DefaultInterpolatedStringHandler builder, long value, ExcelNumeralType type)
    {
        if (value == 0)
        {
            WriteDigit(ref builder, '0', type);
            return;
        }

        var set = ResolveSet(type);
        Span<char> buffer = stackalloc char[20];
        value.TryFormat(buffer, out var written, default, CultureInfo.InvariantCulture);
        var hasDigit = false;
        for (var i = 0; i < written; i++)
        {
            var place = written - 1 - i;
            var unit = place % GroupLength;
            if (buffer[i] != '0')
            {
                hasDigit = true;
                if ((buffer[i] != '1') || (unit == 0) || !set.OmitsOne)
                {
                    WriteDigit(ref builder, buffer[i], type);
                }
                if (unit > 0)
                {
                    builder.AppendFormatted(set.Units.AsSpan(unit - 1, 1));
                }
            }

            if ((unit == 0) && (place > 0) && hasDigit)
            {
                builder.AppendFormatted(set.Groups.AsSpan((place / GroupLength) - 1, 1));
                hasDigit = false;
            }
        }
    }

    private static NumeralSet ResolveSet(ExcelNumeralType type) => type switch
    {
        ExcelNumeralType.Kanji => Kanji,
        ExcelNumeralType.Daiji => Daiji,
        _ => FullWidth
    };

    private sealed record NumeralSet(string Digits, string Units, string Groups, bool OmitsOne);
}
