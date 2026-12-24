namespace OysterReport.Internal.OpenXml;

using System.Globalization;
using System.Runtime.CompilerServices;

internal static class ExcelNumberWriter
{
    private const int GeneralLength = 11;
    private const int GeneralDecimals = 9;
    private const int GeneralSignificantDigits = 6;
    private const int MinExponentLength = 5;
    private const int MinGeneralPoint = -3;

    private const double FractionTolerance = 1E-9;

    //--------------------------------------------------------------------------------
    // Number
    //--------------------------------------------------------------------------------

    public static bool TryWrite(ref DefaultInterpolatedStringHandler builder, double value, bool isNegative, ExcelFormatSection section)
    {
        if (section.Type == ExcelFormatSectionType.Fraction)
        {
            return TryWriteFraction(ref builder, value, isNegative, section);
        }

        var source = new DecimalNumber(value);
        var number = source;
        number.Shift(section.Scale);

        var exponent = 0;
        if (section.Type == ExcelFormatSectionType.Exponent)
        {
            exponent = number.Normalize(Math.Max(section.IntegerDigits, 1), section.DecimalDigits);
        }
        else
        {
            number.Round(section.DecimalDigits);
            if (isNegative && (number.Count == 0) && (section.IntegerDigits + section.DecimalDigits > 0))
            {
                return false;
            }
        }

        if (isNegative)
        {
            builder.AppendLiteral("-");
        }

        var position = Math.Max(section.IntegerDigits, number.Point);
        var remaining = section.IntegerDigits;
        var index = number.Point;
        var isDecimal = false;
        foreach (var token in section.Tokens)
        {
            switch (token.Type)
            {
                case ExcelFormatTokenType.General:
                    WriteGeneral(ref builder, source, section.Numeral);
                    break;
                case ExcelFormatTokenType.Digit when !isDecimal:
                    foreach (var placeholder in token.Text)
                    {
                        remaining--;
                        position = WriteInteger(ref builder, number, position, remaining, placeholder, section.HasGrouping, section.Numeral);
                    }
                    break;
                case ExcelFormatTokenType.Digit:
                    foreach (var placeholder in token.Text)
                    {
                        WriteDecimal(ref builder, number, index, placeholder, section.Numeral);
                        index++;
                    }
                    break;
                case ExcelFormatTokenType.DecimalPoint:
                    position = WriteInteger(ref builder, number, position, 0, '#', section.HasGrouping, section.Numeral);
                    builder.AppendLiteral(".");
                    isDecimal = true;
                    break;
                case ExcelFormatTokenType.Exponent:
                    WriteExponent(ref builder, exponent, token.Length, token.Text);
                    break;
                default:
                    builder.AppendLiteral(token.Text);
                    break;
            }
        }

        return true;
    }

    private static int WriteInteger(ref DefaultInterpolatedStringHandler builder, in DecimalNumber number, int position, int end, char placeholder, bool hasGrouping, ExcelNumeralType numeral)
    {
        while (position > end)
        {
            position--;

            var isPadding = position >= number.Point;
            if (isPadding && (placeholder == '#'))
            {
                continue;
            }

            var isSpace = isPadding && (placeholder == '?');
            if (isSpace)
            {
                builder.AppendLiteral(LayoutMarks.BlankDigit);
            }
            else
            {
                WriteDigit(ref builder, number[number.Point - 1 - position], numeral);
            }

            if (hasGrouping && (position > 0) && (position % 3 == 0))
            {
                builder.AppendLiteral(isSpace ? LayoutMarks.BlankComma : ",");
            }
        }

        return position;
    }

    private static void WriteDecimal(ref DefaultInterpolatedStringHandler builder, in DecimalNumber number, int index, char placeholder, ExcelNumeralType numeral)
    {
        if ((index < number.Count) || (placeholder == '0'))
        {
            WriteDigit(ref builder, number[index], numeral);
        }
        else if (placeholder == '?')
        {
            builder.AppendLiteral(LayoutMarks.BlankDigit);
        }
    }

    private static void WriteDigit(ref DefaultInterpolatedStringHandler builder, char digit, ExcelNumeralType numeral)
    {
        if (numeral == ExcelNumeralType.None)
        {
            builder.AppendFormatted(new ReadOnlySpan<char>(in digit));
        }
        else
        {
            JapaneseNumeral.WriteDigit(ref builder, digit, numeral);
        }
    }

    private static void WriteExponent(ref DefaultInterpolatedStringHandler builder, int exponent, int width, string symbol)
    {
        builder.AppendFormatted(symbol.AsSpan(0, 1));
        if (exponent < 0)
        {
            builder.AppendLiteral("-");
        }
        else if (symbol[1] == '+')
        {
            builder.AppendLiteral("+");
        }
        WritePadded(ref builder, Math.Abs(exponent), width);
    }

    public static void WritePadded(ref DefaultInterpolatedStringHandler builder, long value, int width)
    {
        Span<char> buffer = stackalloc char[20];
        value.TryFormat(buffer, out var written, default, CultureInfo.InvariantCulture);
        for (var i = written; i < width; i++)
        {
            builder.AppendLiteral("0");
        }
        builder.AppendFormatted(buffer[..written]);
    }

    //--------------------------------------------------------------------------------
    // General
    //--------------------------------------------------------------------------------

    public static void WriteGeneral(ref DefaultInterpolatedStringHandler builder, double value)
    {
        if (value < 0)
        {
            builder.AppendLiteral("-");
        }
        TryWriteGeneral(ref builder, Math.Abs(value), GeneralLength);
    }

    public static bool TryWriteGeneral(ref DefaultInterpolatedStringHandler builder, double value, int maxLength) =>
        TryWriteGeneral(ref builder, new DecimalNumber(value), Math.Min(maxLength, GeneralLength));

    private static void WriteGeneral(ref DefaultInterpolatedStringHandler builder, DecimalNumber number, ExcelNumeralType numeral)
    {
        if (numeral == ExcelNumeralType.None)
        {
            TryWriteGeneral(ref builder, number, GeneralLength);
            return;
        }

        JapaneseNumeral.WritePositional(ref builder, number.ToInt64(), numeral);
        WriteDecimals(ref builder, number, numeral);
    }

    private static bool TryWriteGeneral(ref DefaultInterpolatedStringHandler builder, DecimalNumber number, int maxLength)
    {
        if (maxLength <= 0)
        {
            return false;
        }

        var decimals = Math.Clamp(maxLength - 1 - Math.Max(number.Point, 1), 0, GeneralDecimals);
        var isTiny = number.Point switch
        {
            < MinGeneralPoint => number.Count - number.Point > decimals,
            MinGeneralPoint => (decimals < -MinGeneralPoint) || ((decimals == -MinGeneralPoint) && (number[0] < '5')),
            _ => false
        };
        if (!isTiny && (number.Point <= maxLength))
        {
            number.Round(decimals);
        }

        if (isTiny || (number.Point > maxLength))
        {
            if (TryWriteGeneralExponent(ref builder, number, maxLength))
            {
                return true;
            }
            if (!isTiny)
            {
                return false;
            }

            number = default;
        }

        WriteInteger(ref builder, number, Math.Max(number.Point, 1), 0, '0', false, ExcelNumeralType.None);
        WriteDecimals(ref builder, number, ExcelNumeralType.None);
        return true;
    }

    private static bool TryWriteGeneralExponent(ref DefaultInterpolatedStringHandler builder, DecimalNumber number, int maxLength)
    {
        var exponentLength = Math.Abs(number.Point - 1) < 99 ? MinExponentLength : MinExponentLength + 1;
        if (maxLength < exponentLength)
        {
            return false;
        }

        var digits = Math.Clamp(maxLength - exponentLength, 1, GeneralSignificantDigits - (exponentLength - MinExponentLength));
        var exponent = number.Normalize(1, digits - 1);
        WriteDigit(ref builder, number[0], ExcelNumeralType.None);
        WriteDecimals(ref builder, number, ExcelNumeralType.None);
        WriteExponent(ref builder, exponent, 2, "E+");
        return true;
    }

    private static void WriteDecimals(ref DefaultInterpolatedStringHandler builder, in DecimalNumber number, ExcelNumeralType numeral)
    {
        if (number.Count > number.Point)
        {
            builder.AppendLiteral(".");
            for (var i = number.Point; i < number.Count; i++)
            {
                WriteDigit(ref builder, number[i], numeral);
            }
        }
    }

    //--------------------------------------------------------------------------------
    // Fraction
    //--------------------------------------------------------------------------------

    private static bool TryWriteFraction(ref DefaultInterpolatedStringHandler builder, double value, bool isNegative, ExcelFormatSection section)
    {
        var numeratorText = Array.Find(section.Tokens, static x => x.Type == ExcelFormatTokenType.Numerator).Text;
        var denominatorText = Array.Find(section.Tokens, static x => x.Type == ExcelFormatTokenType.Denominator).Text;

        var hasInteger = section.IntegerDigits > 0;
        var integer = hasInteger ? Math.Floor(value) : 0;
        var (numerator, denominator) = ResolveFraction(value - integer, denominatorText);
        if (hasInteger && (numerator == denominator))
        {
            integer++;
            numerator = 0;
        }
        if (isNegative && !hasInteger && (numerator == 0))
        {
            return false;
        }

        if (isNegative)
        {
            builder.AppendLiteral("-");
        }

        var isBlank = hasInteger && (numerator == 0) && !numeratorText.Contains('0', StringComparison.Ordinal);
        var number = new DecimalNumber(integer);
        if (isBlank && (number.Count == 0))
        {
            number.Point = 1;
        }

        var remaining = section.IntegerDigits;
        var position = Math.Max(remaining, number.Point);
        foreach (var token in section.Tokens)
        {
            switch (token.Type)
            {
                case ExcelFormatTokenType.Digit:
                    foreach (var placeholder in token.Text)
                    {
                        remaining--;
                        position = WriteInteger(ref builder, number, position, remaining, placeholder, section.HasGrouping, ExcelNumeralType.None);
                    }
                    break;
                case ExcelFormatTokenType.Numerator or ExcelFormatTokenType.Denominator when isBlank:
                    WriteSpaces(ref builder, token.Length);
                    builder.AppendLiteral(token.Type == ExcelFormatTokenType.Numerator ? LayoutMarks.BlankSlash : string.Empty);
                    break;
                case ExcelFormatTokenType.Numerator:
                    WriteSpaces(ref builder, token.Text.Contains('?', StringComparison.Ordinal) ? token.Length - CountDigits(numerator) : 0);
                    WritePadded(ref builder, numerator, token.Text.Contains('0', StringComparison.Ordinal) ? token.Length : 1);
                    builder.AppendLiteral("/");
                    break;
                case ExcelFormatTokenType.Denominator:
                    WritePadded(ref builder, denominator, token.Text[0] == '0' ? token.Length : 1);
                    WriteSpaces(ref builder, token.Text.Contains('?', StringComparison.Ordinal) ? token.Length - CountDigits(denominator) : 0);
                    break;
                default:
                    builder.AppendLiteral(token.Text);
                    break;
            }
        }

        return true;
    }

    private static (long Numerator, long Denominator) ResolveFraction(double value, string denominatorText)
    {
        if (Int64.TryParse(denominatorText, NumberStyles.None, CultureInfo.InvariantCulture, out var fixedDenominator) && (fixedDenominator > 0))
        {
            var number = new DecimalNumber(value * fixedDenominator);
            number.Round(0);
            return (number.ToInt64(), fixedDenominator);
        }

        var limit = Math.Pow(10, denominatorText.Length);
        var (previousNumerator, previousDenominator, numerator, denominator) = (0L, 1L, 1L, 0L);
        while (true)
        {
            var integer = (long)value;
            var nextDenominator = (integer * denominator) + previousDenominator;
            if (nextDenominator >= limit)
            {
                break;
            }

            (previousNumerator, numerator) = (numerator, (integer * numerator) + previousNumerator);
            (previousDenominator, denominator) = (denominator, nextDenominator);
            value -= integer;
            if (value < FractionTolerance)
            {
                break;
            }
            value = 1 / value;
        }

        return (numerator, denominator);
    }

    private static int CountDigits(long value)
    {
        var count = 1;
        while (value >= 10)
        {
            value /= 10;
            count++;
        }

        return count;
    }

    private static void WriteSpaces(ref DefaultInterpolatedStringHandler builder, int count)
    {
        for (var i = 0; i < count; i++)
        {
            builder.AppendLiteral(LayoutMarks.BlankDigit);
        }
    }

    //--------------------------------------------------------------------------------
    // Digits
    //--------------------------------------------------------------------------------

    [InlineArray(BufferLength)]
    private struct DigitBuffer
    {
        public const int BufferLength = 24;

        private char element;
    }

    private struct DecimalNumber
    {
        private const double MaxInteger = 1E15;
        private const double DecimalScale = 1E6;
        private const int ScaledDecimals = 6;
        private const int SignificantDigits = 15;

        private DigitBuffer digits;

        public int Count { get; private set; }

        public int Point { get; set; }

        public readonly char this[int index] => (uint)index < (uint)Count ? digits[index] : '0';

        public DecimalNumber(double value)
        {
            Span<char> buffer = digits;
            var (scale, decimals) = Double.IsInteger(value) ? (1d, 0) : (DecimalScale, ScaledDecimals);
            var scaled = Math.Round(value * scale);
            if ((scaled < MaxInteger) && value.Equals(scaled / scale))
            {
                ((long)scaled).TryFormat(buffer, out var written, default, CultureInfo.InvariantCulture);
                Count = written;
                Point = written - decimals;
            }
            else
            {
                value.TryFormat(buffer, out var written, "E14", CultureInfo.InvariantCulture);
                Point = Int32.Parse(buffer[(SignificantDigits + 2)..written], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture) + 1;
                buffer.Slice(2, SignificantDigits - 1).CopyTo(buffer[1..]);
                Count = SignificantDigits;
            }

            TrimZeros();
        }

        public readonly long ToInt64()
        {
            var value = 0L;
            for (var i = 0; i < Point; i++)
            {
                value = (value * 10) + (this[i] - '0');
            }

            return value;
        }

        public void Shift(int scale)
        {
            if (Count > 0)
            {
                Point += scale;
            }
        }

        public void Round(int decimals)
        {
            var length = Point + decimals;
            if (length >= Count)
            {
                return;
            }

            var isRoundUp = (length >= 0) && (digits[length] >= '5');
            Count = Math.Max(length, 0);
            if (!isRoundUp)
            {
                TrimZeros();
                return;
            }

            while ((Count > 0) && (digits[Count - 1] == '9'))
            {
                Count--;
            }

            if (Count > 0)
            {
                digits[Count - 1]++;
            }
            else
            {
                digits[0] = '1';
                Count = 1;
                Point++;
            }
        }

        public int Normalize(int integerDigits, int decimalDigits)
        {
            if (Count == 0)
            {
                Point = integerDigits;
                return 0;
            }

            var exponent = (int)Math.Floor((Point - 1) / (double)integerDigits) * integerDigits;
            Point -= exponent;
            Round(decimalDigits);
            if (Point > integerDigits)
            {
                Point -= integerDigits;
                exponent += integerDigits;
            }

            return exponent;
        }

        private void TrimZeros()
        {
            while ((Count > 0) && (digits[Count - 1] == '0'))
            {
                Count--;
            }

            if (Count == 0)
            {
                Point = 0;
            }
        }
    }
}
