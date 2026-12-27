namespace OysterReport.Internal.OpenXml;

using System.Globalization;
using System.Text;

internal sealed class ExcelFormatParser
{
    private const int MaxSections = 4;
    private const int MaxSecondDecimals = 3;

    private const int MaxColors = 56;
    private const int ColorOffset = 7;

    private const string GeneralKeyword = "General";
    private const string NumeralKeyword = "DBNum";
    private const string ColorKeyword = "Color";

    private const int JapaneseLanguage = 0x0411;
    private const int EnglishLanguage = 0x0009;
    private const int LanguageMask = 0xFFFF;
    private const int PrimaryLanguageMask = 0x03FF;

    private const string FirstEraYear = "元";

    private static readonly string[] AmPmKeywords = ["AM/PM", "A/P"];
    private static readonly string[] ColorNames = ["Black", "White", "Red", "Green", "Blue", "Yellow", "Magenta", "Cyan"];

    private readonly List<ExcelFormatToken> tokens = [];
    private readonly StringBuilder literal = new();

    private ExcelFormatSectionType type;
    private ArgbColor color;
    private ExcelFormatCondition? condition;
    private ExcelNumeralType numeral;
    private string locale = string.Empty;

    private int integerDigits;
    private int decimalDigits;
    private int secondDecimals;
    private int scale;
    private int commas;
    private bool isDecimal;
    private bool hasGrouping;
    private bool hasAmPm;
    private bool hasMarks;

    public static ExcelFormatSection[] Parse(string code)
    {
        var sections = new List<ExcelFormatSection>(MaxSections);
        var parser = new ExcelFormatParser();
        var remaining = code.AsSpan();
        while (!remaining.IsEmpty)
        {
            if (remaining[0] == ';')
            {
                sections.Add(parser.Build());
                parser = new ExcelFormatParser();
                remaining = remaining[1..];
            }
            else
            {
                remaining = remaining[parser.Read(remaining)..];
            }
        }

        sections.Add(parser.Build());
        return [.. sections];
    }

    //--------------------------------------------------------------------------------
    // Read
    //--------------------------------------------------------------------------------

    private int Read(ReadOnlySpan<char> code)
    {
        switch (code[0])
        {
            case '"':
                return ReadQuoted(code);
            case '\\' when code.Length > 1:
                literal.Append(code[1]);
                return 2;
            case '_' when code.Length > 1:
                return AddMark(LayoutMarks.Blank, code[1]);
            case '*' when code.Length > 1:
                return AddMark(LayoutMarks.Fill, code[1]);
            case '[':
                return ReadBracket(code);
            case '0' or '#' or '?':
                return ReadDigits(code);
            case '.':
                return ReadPoint(code);
            case ',' when IsLast(ExcelFormatTokenType.Digit):
                commas++;
                return 1;
            case '/' when IsLast(ExcelFormatTokenType.Digit) && (code.Length > 1) && IsDenominator(code[1]):
                return ReadDenominator(code);
            case '%':
                scale += 2;
                literal.Append('%');
                return 1;
            case '@':
                Add(ExcelFormatTokenType.Text, 1);
                return 1;
            default:
                return ReadKeyword(code);
        }
    }

    private int AddMark(char mark, char value)
    {
        literal.Append(mark).Append(value);
        hasMarks |= (mark == LayoutMarks.Fill) || (value != ' ');
        return 2;
    }

    private int ReadQuoted(ReadOnlySpan<char> code)
    {
        var length = CountUntil(code[1..], '"');
        literal.Append(code.Slice(1, length));
        return Math.Min(length + 2, code.Length);
    }

    private int ReadBracket(ReadOnlySpan<char> code)
    {
        var length = CountUntil(code[1..], ']');
        var inner = code.Slice(1, length);
        if (inner.StartsWith('$'))
        {
            var symbolLength = CountUntil(inner, '-');
            literal.Append(inner[1..symbolLength]);
            locale = symbolLength < length ? inner[(symbolLength + 1)..].ToString() : locale;
        }
        else if (inner.StartsWith(NumeralKeyword, StringComparison.OrdinalIgnoreCase))
        {
            numeral = inner[^1] switch
            {
                '1' => ExcelNumeralType.Kanji,
                '2' => ExcelNumeralType.Daiji,
                '3' => ExcelNumeralType.FullWidth,
                _ => ExcelNumeralType.None
            };
        }
        else if (IsRepeated(inner, 'h'))
        {
            Add(ExcelFormatTokenType.ElapsedHour, length);
        }
        else if (IsRepeated(inner, 'm'))
        {
            Add(ExcelFormatTokenType.ElapsedMinute, length);
        }
        else if (IsRepeated(inner, 's'))
        {
            Add(ExcelFormatTokenType.ElapsedSecond, length);
        }
        else if (FindColorIndex(inner) is var index and >= 0)
        {
            color = ColorResolver.GetIndexedColor(index);
        }
        else
        {
            condition = ParseCondition(inner) ?? condition;
        }

        return Math.Min(length + 2, code.Length);
    }

    private static int FindColorIndex(ReadOnlySpan<char> code)
    {
        if (code.StartsWith(ColorKeyword, StringComparison.OrdinalIgnoreCase))
        {
            var isNumber = Int32.TryParse(code[ColorKeyword.Length..], NumberStyles.AllowLeadingWhite, CultureInfo.InvariantCulture, out var number);
            return isNumber && (number is > 0 and <= MaxColors) ? number + ColorOffset : -1;
        }

        for (var i = 0; i < ColorNames.Length; i++)
        {
            if (code.Equals(ColorNames[i], StringComparison.OrdinalIgnoreCase))
            {
                return i;
            }
        }

        return -1;
    }

    private static ExcelFormatCondition? ParseCondition(ReadOnlySpan<char> code)
    {
        var (comparison, length) = code switch
        {
            ['<', '=', ..] => (ExcelConditionOperator.LessThanOrEqual, 2),
            ['<', '>', ..] => (ExcelConditionOperator.NotEqual, 2),
            ['<', ..] => (ExcelConditionOperator.LessThan, 1),
            ['>', '=', ..] => (ExcelConditionOperator.GreaterThanOrEqual, 2),
            ['>', ..] => (ExcelConditionOperator.GreaterThan, 1),
            ['=', ..] => (ExcelConditionOperator.Equal, 1),
            _ => default
        };
        return Double.TryParse(code[length..], NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? new ExcelFormatCondition(comparison, value)
            : null;
    }

    private int ReadDigits(ReadOnlySpan<char> code)
    {
        var length = CountPlaceholders(code);
        if (isDecimal)
        {
            decimalDigits += length;
        }
        else
        {
            integerDigits += length;
            hasGrouping |= commas > 0;
        }
        commas = 0;
        hasMarks |= code[..length].Contains('?');

        Add(ExcelFormatTokenType.Digit, length, code[..length].ToString());
        return length;
    }

    private int ReadPoint(ReadOnlySpan<char> code)
    {
        if (IsLast(ExcelFormatTokenType.Second) || IsLast(ExcelFormatTokenType.ElapsedSecond))
        {
            var length = CountPlaceholders(code[1..]);
            if (length > 0)
            {
                secondDecimals = Math.Min(length, MaxSecondDecimals);
                Add(ExcelFormatTokenType.SecondFraction, secondDecimals);
                return length + 1;
            }
        }

        ApplyCommas();
        Add(ExcelFormatTokenType.DecimalPoint, 1, ".");
        isDecimal = true;
        return 1;
    }

    private int ReadDenominator(ReadOnlySpan<char> code)
    {
        var length = 1;
        while ((length < code.Length) && IsDenominator(code[length]))
        {
            length++;
        }

        integerDigits -= tokens[^1].Length;
        tokens[^1] = tokens[^1] with { Type = ExcelFormatTokenType.Numerator };
        Add(ExcelFormatTokenType.Denominator, length - 1, code[1..length].ToString());
        return length;
    }

    private int ReadKeyword(ReadOnlySpan<char> code)
    {
        if (code.StartsWith(GeneralKeyword, StringComparison.OrdinalIgnoreCase))
        {
            Add(ExcelFormatTokenType.General, 1);
            return GeneralKeyword.Length;
        }

        if (code is ['E' or 'e', '+' or '-', ..])
        {
            var width = CountPlaceholders(code[2..]);
            Add(ExcelFormatTokenType.Exponent, width, code[..2].ToString());
            return width + 2;
        }

        foreach (var keyword in AmPmKeywords)
        {
            if (code.StartsWith(keyword, StringComparison.OrdinalIgnoreCase))
            {
                Add(ExcelFormatTokenType.AmPm, keyword.IndexOf('/', StringComparison.Ordinal), code[..keyword.Length].ToString());
                hasAmPm = true;
                return keyword.Length;
            }
        }

        return ReadLetters(code);
    }

    private int ReadLetters(ReadOnlySpan<char> code)
    {
        var letter = Char.ToLowerInvariant(code[0]);
        var count = code.IndexOfAnyExcept(letter, Char.ToUpperInvariant(letter));
        count = count < 0 ? code.Length : count;
        switch (letter)
        {
            case 'y':
                Add(ExcelFormatTokenType.Year, count <= 2 ? 2 : 4);
                break;
            case 'm':
                Add(count <= 2 ? ExcelFormatTokenType.Month : ExcelFormatTokenType.MonthName, count);
                break;
            case 'd':
                Add(count <= 2 ? ExcelFormatTokenType.Day : ExcelFormatTokenType.DayName, count);
                break;
            case 'a' when count >= 3:
                Add(ExcelFormatTokenType.JapaneseDayName, count);
                break;
            case 'g':
                Add(ExcelFormatTokenType.Era, count);
                break;
            case 'e':
                Add(ExcelFormatTokenType.EraYear, Math.Min(count, 2));
                break;
            case 'r':
                if (count > 1)
                {
                    Add(ExcelFormatTokenType.Era, 3);
                }
                Add(ExcelFormatTokenType.EraYear, 2);
                break;
            case 'h':
                Add(ExcelFormatTokenType.Hour, Math.Min(count, 2));
                break;
            case 's':
                Add(ExcelFormatTokenType.Second, Math.Min(count, 2));
                break;
            default:
                literal.Append(code[..count]);
                break;
        }

        return count;
    }

    private static int CountUntil(ReadOnlySpan<char> code, char terminator)
    {
        var length = code.IndexOf(terminator);
        return length < 0 ? code.Length : length;
    }

    private static int CountPlaceholders(ReadOnlySpan<char> code)
    {
        var length = code.IndexOfAnyExcept('0', '#', '?');
        return length < 0 ? code.Length : length;
    }

    private static bool IsRepeated(ReadOnlySpan<char> code, char letter) =>
        !code.IsEmpty && (code.IndexOfAnyExcept(letter, Char.ToUpperInvariant(letter)) < 0);

    private static bool IsDenominator(char c) => Char.IsAsciiDigit(c) || (c is '#' or '?');

    private bool IsLast(ExcelFormatTokenType tokenType) =>
        (literal.Length == 0) && (tokens.Count > 0) && (tokens[^1].Type == tokenType);

    private void Add(ExcelFormatTokenType tokenType, int length, string text = "")
    {
        FlushLiteral();
        tokens.Add(new ExcelFormatToken(tokenType, length, text));
        type = tokenType switch
        {
            ExcelFormatTokenType.Text => ExcelFormatSectionType.Text,
            ExcelFormatTokenType.Exponent => ExcelFormatSectionType.Exponent,
            ExcelFormatTokenType.Denominator => ExcelFormatSectionType.Fraction,
            >= ExcelFormatTokenType.Year => ExcelFormatSectionType.DateTime,
            _ => type
        };
    }

    private void FlushLiteral()
    {
        if (literal.Length > 0)
        {
            tokens.Add(new ExcelFormatToken(ExcelFormatTokenType.Literal, literal.Length, literal.ToString()));
            literal.Clear();
        }
    }

    private void ApplyCommas()
    {
        scale -= commas * 3;
        commas = 0;
    }

    //--------------------------------------------------------------------------------
    // Build
    //--------------------------------------------------------------------------------

    private ExcelFormatSection Build()
    {
        FlushLiteral();
        ApplyCommas();
        if (!hasMarks)
        {
            RemoveMarks();
        }

        var names = DateTimeFormatInfo.InvariantInfo;
        if (type == ExcelFormatSectionType.DateTime)
        {
            var language = ResolveLanguage();
            names = ResolveNames(language);
            ResolveMinutes();
            ResolveCalendar(language, names);
        }

        return new ExcelFormatSection
        {
            Type = type,
            Tokens = [.. tokens],
            HasMarks = hasMarks || (type == ExcelFormatSectionType.Fraction),
            Color = color,
            Condition = condition,
            Numeral = numeral,
            IntegerDigits = integerDigits,
            DecimalDigits = decimalDigits,
            HasGrouping = hasGrouping,
            Scale = scale,
            Names = names,
            HasDate = tokens.Exists(static x => x.Type is >= ExcelFormatTokenType.Year and <= ExcelFormatTokenType.EraYear),
            SecondDecimals = secondDecimals,
            HasAmPm = hasAmPm
        };
    }

    private void RemoveMarks()
    {
        for (var i = 0; i < tokens.Count; i++)
        {
            if (LayoutMarks.HasMarks(tokens[i].Text))
            {
                tokens[i] = tokens[i] with { Text = LayoutMarks.Remove(tokens[i].Text) };
            }
        }
    }

    private int ResolveLanguage()
    {
        if (Int32.TryParse(locale, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var id))
        {
            return id & LanguageMask;
        }

        return locale.StartsWith("ja", StringComparison.OrdinalIgnoreCase) ? JapaneseLanguage : 0;
    }

    private static DateTimeFormatInfo ResolveNames(int language)
    {
        if (language == JapaneseLanguage)
        {
            return JapaneseCalendarNames.Names;
        }
        if ((language & PrimaryLanguageMask) is 0 or EnglishLanguage)
        {
            return DateTimeFormatInfo.InvariantInfo;
        }

        try
        {
            return CultureInfo.GetCultureInfo(language).DateTimeFormat;
        }
        catch (CultureNotFoundException)
        {
            return DateTimeFormatInfo.InvariantInfo;
        }
    }

    private void ResolveMinutes()
    {
        var isTime = false;
        var hasMinute = false;
        for (var i = 0; i < tokens.Count; i++)
        {
            switch (tokens[i].Type)
            {
                case ExcelFormatTokenType.Hour or ExcelFormatTokenType.ElapsedHour or ExcelFormatTokenType.Second or ExcelFormatTokenType.ElapsedSecond:
                    isTime = true;
                    break;
                case ExcelFormatTokenType.ElapsedMinute:
                    hasMinute = true;
                    break;
                case ExcelFormatTokenType.Month when (isTime && !hasMinute) || IsBeforeSecond(i):
                    tokens[i] = tokens[i] with { Type = ExcelFormatTokenType.Minute };
                    hasMinute = true;
                    break;
            }
        }
    }

    private bool IsBeforeSecond(int index)
    {
        var next = tokens.FindIndex(index + 1, static x => (x.Type >= ExcelFormatTokenType.Year) && (x.Type != ExcelFormatTokenType.AmPm));
        return (next >= 0) && (tokens[next].Type == ExcelFormatTokenType.Second);
    }

    private void ResolveCalendar(int language, DateTimeFormatInfo names)
    {
        var isJapanese = language is 0 or JapaneseLanguage;
        var isFirstYearNamed = (numeral == ExcelNumeralType.None) && locale.Contains("gannen", StringComparison.OrdinalIgnoreCase);
        var eraLength = 0;
        for (var i = 0; i < tokens.Count; i++)
        {
            var token = tokens[i];
            switch (token.Type)
            {
                case ExcelFormatTokenType.AmPm when names != DateTimeFormatInfo.InvariantInfo:
                    tokens[i] = token with { Length = names.AMDesignator.Length, Text = $"{names.AMDesignator}/{names.PMDesignator}" };
                    break;
                case ExcelFormatTokenType.JapaneseDayName when !isJapanese:
                    tokens[i] = token with { Type = ExcelFormatTokenType.DayName };
                    break;
                case ExcelFormatTokenType.Era when !isJapanese:
                    tokens[i] = new ExcelFormatToken(ExcelFormatTokenType.Literal, 0, string.Empty);
                    break;
                case ExcelFormatTokenType.EraYear when !isJapanese:
                    tokens[i] = token with { Type = ExcelFormatTokenType.Year, Length = 4 };
                    break;
                case ExcelFormatTokenType.Era:
                    eraLength = token.Length;
                    break;
                case ExcelFormatTokenType.EraYear when isFirstYearNamed && (eraLength > 1):
                    tokens[i] = token with { Text = FirstEraYear };
                    break;
                case ExcelFormatTokenType.Year when eraLength > 0:
                    tokens[i] = token with { Type = ExcelFormatTokenType.EraYear, Length = 2 };
                    break;
            }
        }
    }
}
