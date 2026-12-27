namespace OysterReport.Internal;

using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.CompilerServices;

internal static class PlaceholderReplacer
{
    public static int ReplaceInRows(ReportSheet sheet, int startRow, int endRow, IReadOnlyDictionary<string, string?> values)
    {
        if (values.Count == 0)
        {
            return 0;
        }

        var lookup = EnsureOrdinalLookup(values);
        var replacedKeys = new List<string>();
        var count = 0;
        foreach (var cell in sheet.CellsInStorageOrder)
        {
            if ((cell.Row < startRow) || (cell.Row > endRow))
            {
                continue;
            }

            var text = cell.DisplayText;
            if (!text.Contains("{{", StringComparison.Ordinal))
            {
                continue;
            }

            replacedKeys.Clear();
            var replaced = ReplaceText(text, lookup, replacedKeys);
            if (replacedKeys.Count > 0)
            {
                TemplateSheet.SetCellText(cell, replaced);
                count += replacedKeys.Count;
            }
        }

        return count;
    }

    public static int ReplaceSequentially(ReportSheet sheet, int startRow, int endRow, IEnumerable<IReadOnlyDictionary<string, string?>> rows)
    {
        Dictionary<string, SequentialTarget>? targets = null;
        List<(int Row, int Column)>? sharedCells = null;
        List<string>? replacedKeys = null;
        var rowIndex = 0;
        var count = 0;
        foreach (var entry in rows)
        {
            targets ??= new Dictionary<string, SequentialTarget>(entry.Count, StringComparer.Ordinal);
            sharedCells?.Clear();
            foreach (var (key, value) in entry)
            {
                if (!targets.TryGetValue(key, out var target))
                {
                    target = FindSequentialTarget(sheet, startRow, endRow, key, targets);
                    targets[key] = target;
                }

                if (target.Text is null)
                {
                    continue;
                }

                var row = target.Row + rowIndex;
                var cell = sheet.FindCell(row, target.Column);
                var text = cell is null ? string.Empty : cell.DisplayText;
                var isBlank = String.IsNullOrWhiteSpace(text);
                string replaced;
                if ((target.Text.Length == key.Length + 4) && (isBlank || String.Equals(text, target.Text, StringComparison.Ordinal)))
                {
                    replaced = value ?? string.Empty;
                    count++;
                }
                else
                {
                    sharedCells ??= [];
                    if (sharedCells.Contains((row, target.Column)))
                    {
                        continue;
                    }

                    sharedCells.Add((row, target.Column));
                    replacedKeys ??= [];
                    replacedKeys.Clear();
                    replaced = ReplaceText(isBlank ? target.Text : text, EnsureOrdinalLookup(entry), replacedKeys);
                    if (replacedKeys.Count == 0)
                    {
                        throw new InvalidOperationException($"Cell to fill already has a value. Insert rows with InsertCopyBelow before filling. sheet=[{sheet.Name}], cell=[{AddressHelper.ToAddress(row, target.Column)}]");
                    }

                    count += replacedKeys.Count;
                }

                TemplateSheet.SetCellText(cell ?? sheet.GetOrAddCell(row, target.Column), replaced);
            }

            rowIndex++;
        }

        return count;
    }

    private static SequentialTarget FindSequentialTarget(ReportSheet sheet, int startRow, int endRow, string marker, Dictionary<string, SequentialTarget> targets)
    {
        var placeholder = "{{" + marker + "}}";
        var found = default(SequentialTarget);
        foreach (var cell in sheet.Cells)
        {
            if ((cell.Row >= startRow) && (cell.Row <= endRow) && cell.DisplayText.Contains(placeholder, StringComparison.Ordinal))
            {
                found = new SequentialTarget(cell.Row, cell.Column, cell.DisplayText);
                break;
            }
        }

        // The markers of the filled cells are already replaced
        foreach (var (_, target) in targets)
        {
            if ((target.Text is not null) && target.Text.Contains(placeholder, StringComparison.Ordinal) &&
                ((found.Text is null) || ((target.Row, target.Column).CompareTo((found.Row, found.Column)) <= 0)))
            {
                found = target;
            }
        }

        return found;
    }

    public static int ReplaceWithImageInRows(ReportSheet sheet, int startRow, int endRow, string marker, ReadOnlyMemory<byte> imageBytes, ReportImageFit fit)
    {
        var placeholder = "{{" + marker + "}}";
        var count = 0;
        foreach (var cell in sheet.CellsInStorageOrder)
        {
            if ((cell.Row < startRow) || (cell.Row > endRow))
            {
                continue;
            }

            var text = cell.DisplayText;
            if (!text.Contains(placeholder, StringComparison.Ordinal))
            {
                continue;
            }

            TemplateSheet.SetCellText(cell, text.Replace(placeholder, string.Empty, StringComparison.Ordinal));
            TemplateSheet.AddCellImage(sheet, cell.Row, cell.Column, cell.Merge, marker, imageBytes, fit);
            count++;
        }

        return count;
    }

    public static int ReplaceInHeaderFooter(ReportSheet sheet, string marker, string value)
    {
        if (!ContainsPlaceholder(sheet.HeaderFooter))
        {
            return 0;
        }

        return ReplaceInHeaderFooter(sheet, new Dictionary<string, string?>(StringComparer.Ordinal) { [marker] = value });
    }

    public static int ReplaceInHeaderFooter(ReportSheet sheet, IReadOnlyDictionary<string, string?> values)
    {
        var headerFooter = sheet.HeaderFooter;
        if ((values.Count == 0) || !ContainsPlaceholder(headerFooter))
        {
            return 0;
        }

        var escaped = new Dictionary<string, string?>(values.Count, StringComparer.Ordinal);
        foreach (var (key, value) in values)
        {
            escaped[key] = value?.Replace("&", "&&", StringComparison.Ordinal);
        }

        var replacedKeys = new List<string>();
        var count = 0;
        sheet.HeaderFooter = headerFooter with
        {
            OddHeader = Replace(headerFooter.OddHeader),
            OddFooter = Replace(headerFooter.OddFooter),
            EvenHeader = Replace(headerFooter.EvenHeader),
            EvenFooter = Replace(headerFooter.EvenFooter),
            FirstHeader = Replace(headerFooter.FirstHeader),
            FirstFooter = Replace(headerFooter.FirstFooter)
        };

        return count;

        string? Replace(string? text)
        {
            if (!ContainsPlaceholder(text))
            {
                return text;
            }

            replacedKeys.Clear();
            var replaced = ReplaceText(text, escaped, replacedKeys);
            count += replacedKeys.Count;
            return replaced;
        }
    }

    private static bool ContainsPlaceholder(ReportHeaderFooter headerFooter) =>
        ContainsPlaceholder(headerFooter.OddHeader) || ContainsPlaceholder(headerFooter.OddFooter) ||
        ContainsPlaceholder(headerFooter.EvenHeader) || ContainsPlaceholder(headerFooter.EvenFooter) ||
        ContainsPlaceholder(headerFooter.FirstHeader) || ContainsPlaceholder(headerFooter.FirstFooter);

    private static bool ContainsPlaceholder([NotNullWhen(true)] string? text) => (text is not null) && text.Contains("{{", StringComparison.Ordinal);

    // Keeps the ordinal marker comparison used by the single-key replacement API
    private static Dictionary<string, string?> EnsureOrdinalLookup(IReadOnlyDictionary<string, string?> values)
    {
        if ((values is Dictionary<string, string?> dictionary) &&
            (ReferenceEquals(dictionary.Comparer, EqualityComparer<string>.Default) ||
             ReferenceEquals(dictionary.Comparer, StringComparer.Ordinal)))
        {
            return dictionary;
        }

        var copy = new Dictionary<string, string?>(values.Count, StringComparer.Ordinal);
        foreach (var (key, value) in values)
        {
            copy[key] = value;
        }

        return copy;
    }

    [SkipLocalsInit]
    private static string ReplaceText(string text, Dictionary<string, string?> values, List<string> replacedKeys)
    {
        var lookup = values.GetAlternateLookup<ReadOnlySpan<char>>();
        var builder = new DefaultInterpolatedStringHandler(0, 0, CultureInfo.InvariantCulture, stackalloc char[256]);
        var copiedUpTo = 0;
        var searchPos = 0;

        while (true)
        {
            var open = text.IndexOf("{{", searchPos, StringComparison.Ordinal);
            if (open < 0)
            {
                break;
            }

            var close = text.IndexOf("}}", open + 2, StringComparison.Ordinal);
            if (close < 0)
            {
                break;
            }

            var name = text.AsSpan(open + 2, close - open - 2);
            if (lookup.TryGetValue(name, out var key, out var value))
            {
                builder.AppendFormatted(text.AsSpan(copiedUpTo, open - copiedUpTo));
                builder.AppendFormatted(value);
                copiedUpTo = close + 2;
                searchPos = close + 2;
                AddDistinct(replacedKeys, key);
            }
            else
            {
                // Unknown marker: keep it and continue right after the first opening brace
                // so overlapping candidates (e.g. "{{A{{B}}") are still found
                searchPos = open + 1;
            }
        }

        if (replacedKeys.Count == 0)
        {
            builder.ToStringAndClear();
            return text;
        }

        builder.AppendFormatted(text.AsSpan(copiedUpTo));
        return builder.ToStringAndClear();
    }

    private static void AddDistinct(List<string> keys, string key)
    {
        foreach (var existing in keys)
        {
            if (String.Equals(existing, key, StringComparison.Ordinal))
            {
                return;
            }
        }

        keys.Add(key);
    }

    private readonly record struct SequentialTarget(int Row, int Column, string? Text);
}
