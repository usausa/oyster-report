namespace OysterReport.Internal.OpenXml;

using System.Globalization;
using System.Runtime.CompilerServices;

internal sealed class ExcelFormatCode
{
    private const string GeneralCode = "General";

    private const int MaxNumberSections = 3;

    private readonly ExcelFormatSection[] numberSections;
    private readonly ExcelFormatSection? textSection;

    public bool IsDateTime { get; }

    private ExcelFormatCode(ExcelFormatSection[] numberSections, ExcelFormatSection? textSection)
    {
        this.numberSections = numberSections;
        this.textSection = textSection;
        IsDateTime = Array.Exists(numberSections, static x => x.Type == ExcelFormatSectionType.DateTime);
    }

    //--------------------------------------------------------------------------------
    // Parse
    //--------------------------------------------------------------------------------

    public static ExcelFormatCode Parse(string code)
    {
        var sections = ExcelFormatParser.Parse(String.IsNullOrEmpty(code) ? GeneralCode : code);
        var hasText = (sections.Length > MaxNumberSections) || (sections[^1].Type == ExcelFormatSectionType.Text);
        return hasText
            ? new ExcelFormatCode(ResolveSections(sections[..^1]), sections[^1])
            : new ExcelFormatCode(ResolveSections(sections), sections[0].IsValueOnly ? sections[0] : null);
    }

    private static ExcelFormatSection[] ResolveSections(ExcelFormatSection[] sections)
    {
        if (sections is [{ Condition: not null }])
        {
            sections = [.. sections, .. ExcelFormatParser.Parse(GeneralCode)];
        }

        if (sections.Length > 1)
        {
            var isZeroFirst = (sections.Length == 2) && (sections[1].Condition is null);
            var positive = new ExcelFormatCondition(isZeroFirst ? ExcelConditionOperator.GreaterThanOrEqual : ExcelConditionOperator.GreaterThan, 0);
            sections[0] = sections[0] with { Condition = sections[0].Condition ?? positive };
        }
        if (sections.Length > 2)
        {
            sections[1] = sections[1] with { Condition = sections[1].Condition ?? new ExcelFormatCondition(ExcelConditionOperator.LessThan, 0) };
        }

        for (var i = 0; i < sections.Length; i++)
        {
            var hasSign = (sections[i].Condition, i) switch
            {
                ({ } condition, _) => !condition.IsNegativeOnly,
                (null, 1) => !sections[0].Condition!.IsRestNegativeOnly,
                _ => true
            };
            sections[i] = sections[i] with { HasSign = hasSign };
        }

        return sections;
    }

    //--------------------------------------------------------------------------------
    // Format
    //--------------------------------------------------------------------------------

    [SkipLocalsInit]
    public ExcelFormattedText Format(double value, bool date1904 = false)
    {
        if (!Double.IsFinite(value))
        {
            return new ExcelFormattedText(value.ToString(CultureInfo.InvariantCulture), default);
        }

        var builder = new DefaultInterpolatedStringHandler(0, 0, CultureInfo.InvariantCulture, stackalloc char[256]);
        var section = Write(ref builder, value, date1904);
        if (section is null)
        {
            ExcelNumberWriter.WriteGeneral(ref builder, value);
        }

        return new ExcelFormattedText(builder.ToStringAndClear(), section?.Color ?? default);
    }

    private ExcelFormatSection? Write(ref DefaultInterpolatedStringHandler builder, double value, bool date1904)
    {
        foreach (var section in numberSections)
        {
            if ((section.Condition is not null) && !section.Condition.IsMatch(value))
            {
                continue;
            }

            var absolute = Math.Abs(value);
            var isNegative = section.HasSign && (value < 0);
            if (section.Type == ExcelFormatSectionType.DateTime)
            {
                var hasValue = date1904 || (value >= 0) || !section.HasDate;
                return hasValue && ExcelDateTimeWriter.TryWrite(ref builder, absolute, isNegative, date1904, section) ? section : null;
            }

            return ExcelNumberWriter.TryWrite(ref builder, absolute, isNegative, section) ? section : Write(ref builder, absolute, date1904);
        }

        return null;
    }

    public ExcelFormattedText Format(string value)
    {
        if (textSection is null)
        {
            return new ExcelFormattedText(value, default);
        }

        return new ExcelFormattedText(textSection.IsValueOnly ? value : WriteText(textSection, value), textSection.Color);
    }

    [SkipLocalsInit]
    private static string WriteText(ExcelFormatSection section, string value)
    {
        var builder = new DefaultInterpolatedStringHandler(0, 0, CultureInfo.InvariantCulture, stackalloc char[256]);
        foreach (var token in section.Tokens)
        {
            builder.AppendLiteral(token.Type is ExcelFormatTokenType.General or ExcelFormatTokenType.Text ? value : token.Text);
        }

        return builder.ToStringAndClear();
    }
}
