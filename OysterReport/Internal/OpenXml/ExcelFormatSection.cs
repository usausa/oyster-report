namespace OysterReport.Internal.OpenXml;

using System.Globalization;

internal enum ExcelFormatSectionType
{
    Number,
    Exponent,
    Fraction,
    DateTime,
    Text
}

internal enum ExcelFormatTokenType
{
    Literal,
    General,
    Text,
    Digit,
    DecimalPoint,
    Exponent,
    Numerator,
    Denominator,
    Year,
    Month,
    MonthName,
    Day,
    DayName,
    JapaneseDayName,
    Era,
    EraYear,
    Hour,
    Minute,
    Second,
    SecondFraction,
    ElapsedHour,
    ElapsedMinute,
    ElapsedSecond,
    AmPm
}

internal enum ExcelNumeralType
{
    None,
    Kanji,
    Daiji,
    FullWidth
}

internal enum ExcelConditionOperator
{
    LessThan,
    LessThanOrEqual,
    Equal,
    NotEqual,
    GreaterThan,
    GreaterThanOrEqual
}

internal readonly record struct ExcelFormatToken(ExcelFormatTokenType Type, int Length, string Text);

internal readonly record struct ExcelFormattedText(string Text, ArgbColor Color, string? LayoutText = null);

internal sealed record ExcelFormatCondition(ExcelConditionOperator Operator, double Value)
{
    public bool IsNegativeOnly => Operator switch
    {
        ExcelConditionOperator.LessThan => Value <= 0,
        ExcelConditionOperator.LessThanOrEqual or ExcelConditionOperator.Equal => Value < 0,
        _ => false
    };

    public bool IsRestNegativeOnly => Operator switch
    {
        ExcelConditionOperator.GreaterThan or ExcelConditionOperator.GreaterThanOrEqual => Value <= 0,
        ExcelConditionOperator.LessThan or ExcelConditionOperator.LessThanOrEqual => IsNegativeOnly,
        ExcelConditionOperator.NotEqual => true,
        _ => false
    };

    public bool IsMatch(double value) => Operator switch
    {
        ExcelConditionOperator.LessThan => value < Value,
        ExcelConditionOperator.LessThanOrEqual => value <= Value,
        ExcelConditionOperator.Equal => value.Equals(Value),
        ExcelConditionOperator.NotEqual => !value.Equals(Value),
        ExcelConditionOperator.GreaterThan => value > Value,
        _ => value >= Value
    };
}

internal sealed record ExcelFormatSection
{
    public required ExcelFormatSectionType Type { get; init; }

    public required ExcelFormatToken[] Tokens { get; init; }

    public bool IsValueOnly => Tokens is [{ Type: ExcelFormatTokenType.General or ExcelFormatTokenType.Text }];

    public bool HasGeneral => (Numeral == ExcelNumeralType.None) && Array.Exists(Tokens, static x => x.Type == ExcelFormatTokenType.General);

    public bool HasMarks { get; init; }

    public ArgbColor Color { get; init; }

    public ExcelFormatCondition? Condition { get; init; }

    public bool HasSign { get; init; }

    public ExcelNumeralType Numeral { get; init; }

    public int IntegerDigits { get; init; }

    public int DecimalDigits { get; init; }

    public bool HasGrouping { get; init; }

    public int Scale { get; init; }

    public DateTimeFormatInfo Names { get; init; } = DateTimeFormatInfo.InvariantInfo;

    public bool HasDate { get; init; }

    public int SecondDecimals { get; init; }

    public bool HasAmPm { get; init; }
}
