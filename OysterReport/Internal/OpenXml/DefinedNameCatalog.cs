namespace OysterReport.Internal.OpenXml;

using DocumentFormat.OpenXml.Spreadsheet;

internal sealed record PrintNames
{
    public static PrintNames Empty { get; } = new();

    public IReadOnlyList<ReportPrintArea> Areas { get; init; } = [];

    public ReportRange? TitleRows { get; init; }

    public ReportRange? TitleColumns { get; init; }

    public IReadOnlyList<ReportUnsupportedSetting> UnsupportedSettings { get; init; } = [];
}

internal sealed class DefinedNameCatalog
{
    private const string BuiltInPrefix = "_xlnm.";
    private const string PrintAreaName = "Print_Area";
    private const string PrintTitlesName = "Print_Titles";
    private const string ReferenceError = "#REF!";

    private const string UnresolvedAreaMessage = "Print area cannot be resolved; the whole sheet is printed.";
    private const string UnresolvedTitlesMessage = "Print titles cannot be resolved; they are not repeated.";

    private const int WorkbookScope = -1;
    private const int MaxDepth = 16;

    private readonly List<string> sheetNames;
    private readonly Dictionary<int, Dictionary<string, string>> formulasByScope = [];

    private enum Resolution
    {
        Resolved,
        Invalid,
        Unsupported
    }

    private DefinedNameCatalog(List<string> sheetNames)
    {
        this.sheetNames = sheetNames;
    }

    public static DefinedNameCatalog Load(Workbook workbook)
    {
        var catalog = new DefinedNameCatalog(workbook.Sheets?.Elements<Sheet>().Select(static x => x.Name?.Value ?? string.Empty).ToList() ?? []);
        foreach (var definedName in workbook.DefinedNames?.Elements<DefinedName>() ?? [])
        {
            if (definedName.Name?.Value is not { } name)
            {
                continue;
            }

            var scope = (int?)definedName.LocalSheetId?.Value ?? WorkbookScope;
            if (!catalog.formulasByScope.TryGetValue(scope, out var formulas))
            {
                formulas = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                catalog.formulasByScope[scope] = formulas;
            }

            formulas.TryAdd(name, definedName.Text.Trim());
        }

        return catalog;
    }

    //--------------------------------------------------------------------------------
    // Print names
    //--------------------------------------------------------------------------------

    public PrintNames ResolvePrintNames(int sheetIndex)
    {
        if (!formulasByScope.ContainsKey(sheetIndex))
        {
            return PrintNames.Empty;
        }

        var unsupportedSettings = new List<ReportUnsupportedSetting>();
        var areas = ResolvePrintName(PrintAreaName, UnresolvedAreaMessage, sheetIndex, unsupportedSettings);
        var titles = ResolvePrintName(PrintTitlesName, UnresolvedTitlesMessage, sheetIndex, unsupportedSettings);

        ReportRange? titleRows = null;
        ReportRange? titleColumns = null;
        foreach (var title in titles)
        {
            if (title.CoversAllColumns)
            {
                titleRows = title;
            }
            else
            {
                titleColumns = title;
            }
        }

        return new PrintNames
        {
            Areas = areas.ConvertAll(static x => new ReportPrintArea { Range = x }),
            TitleRows = titleRows,
            TitleColumns = titleColumns,
            UnsupportedSettings = unsupportedSettings
        };
    }

    private List<ReportRange> ResolvePrintName(string name, string unresolvedMessage, int sheetIndex, List<ReportUnsupportedSetting> unsupportedSettings)
    {
        if (FindFormula(BuiltInPrefix + name, sheetIndex) is not { Length: > 0 } formula)
        {
            return [];
        }

        var ranges = new List<ReportRange>();
        var resolution = Resolve(formula, sheetIndex, 0, ranges);
        if ((resolution == Resolution.Resolved) && ((name != PrintTitlesName) || IsTitles(ranges)))
        {
            return ranges;
        }

        if (resolution != Resolution.Invalid)
        {
            unsupportedSettings.Add(new ReportUnsupportedSetting { Name = name, Message = $"{unresolvedMessage} formula=[{formula}]" });
        }

        return [];
    }

    private static bool IsTitles(List<ReportRange> ranges) =>
        ranges.TrueForAll(static x => x.CoversAllRows != x.CoversAllColumns) &&
        (ranges.Count(static x => x.CoversAllRows) <= 1) &&
        (ranges.Count(static x => x.CoversAllColumns) <= 1);

    private string? FindFormula(string name, int scope) =>
        formulasByScope.TryGetValue(scope, out var formulas) ? formulas.GetValueOrDefault(name) : null;

    //--------------------------------------------------------------------------------
    // Reference
    //--------------------------------------------------------------------------------

    private Resolution Resolve(string formula, int sheetIndex, int depth, List<ReportRange> ranges)
    {
        if (formula.Contains(ReferenceError, StringComparison.Ordinal))
        {
            return Resolution.Invalid;
        }

        if ((depth > MaxDepth) || ContainsExpression(formula))
        {
            return Resolution.Unsupported;
        }

        foreach (var area in SplitOutsideQuotes(formula, ','))
        {
            List<ReportRange>? intersection = null;
            foreach (var operand in SplitOutsideQuotes(area, ' ').Where(static x => x.Length > 0))
            {
                var operandRanges = new List<ReportRange>();
                var resolution = ResolveOperand(operand, sheetIndex, depth, operandRanges);
                if (resolution != Resolution.Resolved)
                {
                    return resolution;
                }

                intersection = intersection is null ? operandRanges : Intersect(intersection, operandRanges);
            }

            if (intersection is null)
            {
                return Resolution.Unsupported;
            }

            if (intersection.Count == 0)
            {
                return Resolution.Invalid;
            }

            ranges.AddRange(intersection);
        }

        return Resolution.Resolved;
    }

    private static bool ContainsExpression(string formula)
    {
        var quoted = false;
        foreach (var character in formula)
        {
            if (character == '\'')
            {
                quoted = !quoted;
            }
            else if (!quoted && (character is '(' or ')' or '{' or '"'))
            {
                return true;
            }
        }

        return false;
    }

    private static IEnumerable<string> SplitOutsideQuotes(string text, char separator)
    {
        var start = 0;
        var quoted = false;
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] == '\'')
            {
                quoted = !quoted;
            }
            else if (!quoted && (text[i] == separator))
            {
                yield return text[start..i];
                start = i + 1;
            }
        }

        yield return text[start..];
    }

    private static List<ReportRange> Intersect(List<ReportRange> left, List<ReportRange> right)
    {
        var results = new List<ReportRange>();
        foreach (var x in left)
        {
            foreach (var y in right.Where(x.Intersects))
            {
                results.Add(new ReportRange
                {
                    StartRow = Math.Max(x.StartRow, y.StartRow),
                    StartColumn = Math.Max(x.StartColumn, y.StartColumn),
                    EndRow = Math.Min(x.EndRow, y.EndRow),
                    EndColumn = Math.Min(x.EndColumn, y.EndColumn)
                });
            }
        }

        return results;
    }

    private Resolution ResolveOperand(string operand, int sheetIndex, int depth, List<ReportRange> ranges)
    {
        var reference = operand;
        var referenceSheet = sheetIndex;
        var separator = FindSheetSeparator(operand);
        if (separator >= 0)
        {
            var sheetName = operand[..separator].Trim('\'').Replace("''", "'", StringComparison.Ordinal);
            if (sheetName.Contains(':', StringComparison.Ordinal))
            {
                return Resolution.Unsupported;
            }

            reference = operand[(separator + 1)..];
            referenceSheet = sheetNames.FindIndex(x => String.Equals(x, sheetName, StringComparison.OrdinalIgnoreCase));
            if (referenceSheet < 0)
            {
                return Resolution.Invalid;
            }
        }

        if (TryParseRange(reference, out var range))
        {
            if (referenceSheet != sheetIndex)
            {
                return Resolution.Invalid;
            }

            ranges.Add(range);
            return Resolution.Resolved;
        }

        var formula = (separator < 0 ? null : FindFormula(reference, referenceSheet)) ?? FindFormula(reference, WorkbookScope);
        return formula is null ? Resolution.Unsupported : Resolve(formula, sheetIndex, depth + 1, ranges);
    }

    private static int FindSheetSeparator(string operand)
    {
        var quoted = false;
        for (var i = 0; i < operand.Length; i++)
        {
            if (operand[i] == '\'')
            {
                quoted = !quoted;
            }
            else if (!quoted && (operand[i] == '!'))
            {
                return i;
            }
        }

        return -1;
    }

    private static bool TryParseRange(string reference, out ReportRange range)
    {
        range = default;
        var separator = reference.IndexOf(':', StringComparison.Ordinal);
        var first = separator < 0 ? reference : reference[..separator];
        var second = separator < 0 ? reference : reference[(separator + 1)..];
        if (!TryParseCorner(first, out var row1, out var column1) || !TryParseCorner(second, out var row2, out var column2) ||
            ((row1 is null) != (row2 is null)) || ((column1 is null) != (column2 is null)))
        {
            return false;
        }

        if ((separator < 0) && ((row1 is null) || (column1 is null)))
        {
            return false;
        }

        range = new ReportRange
        {
            StartRow = Math.Min(row1 ?? 1, row2 ?? 1),
            StartColumn = Math.Min(column1 ?? 1, column2 ?? 1),
            EndRow = Math.Max(row1 ?? AddressHelper.MaxRow, row2 ?? AddressHelper.MaxRow),
            EndColumn = Math.Max(column1 ?? AddressHelper.MaxColumn, column2 ?? AddressHelper.MaxColumn)
        };
        return true;
    }

    private static bool TryParseCorner(string text, out int? row, out int? column)
    {
        row = null;
        column = null;
        var index = 0;
        if ((index < text.Length) && (text[index] == '$'))
        {
            index++;
        }

        while ((index < text.Length) && Char.IsAsciiLetter(text[index]))
        {
            column = ((column ?? 0) * 26) + (Char.ToUpperInvariant(text[index]) - 'A' + 1);
            if (column > AddressHelper.MaxColumn)
            {
                return false;
            }

            index++;
        }

        if ((column is not null) && (index < text.Length) && (text[index] == '$'))
        {
            index++;
        }

        while ((index < text.Length) && Char.IsAsciiDigit(text[index]))
        {
            row = ((row ?? 0) * 10) + (text[index] - '0');
            if (row > AddressHelper.MaxRow)
            {
                return false;
            }

            index++;
        }

        return (index == text.Length) && (row != 0) && ((row is not null) || (column is not null));
    }
}
