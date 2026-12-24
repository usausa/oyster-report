namespace OysterReport.Internal;

internal sealed class CellRegions
{
    private readonly Dictionary<int, List<int>> rows = [];
    private readonly Dictionary<int, List<int>> columns = [];
    private readonly Dictionary<int, List<(int StartRow, int EndRow)>> spans = [];
    private readonly List<ReportRange> merges = [];

    public CellRegions(ReportSheet sheet, IReadOnlyList<ReportCell> cells)
    {
        foreach (var cell in cells)
        {
            if (cell.Value.Kind != CellValueKind.Blank)
            {
                GetLine(rows, cell.Row).Add(cell.Column);
                GetLine(columns, cell.Column).Add(cell.Row);
            }
        }

        foreach (var range in sheet.MergedRanges.Select(static x => x.Range))
        {
            if (HasValue(rows, range.StartRow, range.StartColumn, range.StartColumn))
            {
                merges.Add(range);
            }
        }

        foreach (var cell in cells)
        {
            if ((cell.Value.Kind != CellValueKind.Blank) && !IsCovered(cell.Row, cell.Column))
            {
                AddRegion(cell.Row, cell.Column);
            }
        }
    }

    private static List<T> GetLine<T>(Dictionary<int, List<T>> lines, int key)
    {
        if (!lines.TryGetValue(key, out var line))
        {
            line = [];
            lines[key] = line;
        }

        return line;
    }

    private static bool HasValue(Dictionary<int, List<int>> lines, int key, int first, int last)
    {
        if (!lines.TryGetValue(key, out var line))
        {
            return false;
        }

        var index = line.BinarySearch(first);
        index = index < 0 ? ~index : index;
        return (index < line.Count) && (line[index] <= last);
    }

    private bool IsCovered(int row, int column) =>
        spans.TryGetValue(column, out var line) && (line[^1].EndRow >= row);

    private void AddRegion(int row, int column)
    {
        var range = Expand(row, column);
        for (var i = column; (i <= range.EndColumn) && !IsCovered(row, i); i++)
        {
            GetLine(spans, i).Add((row, range.EndRow));
        }
    }

    private ReportRange Expand(int row, int column)
    {
        var (top, left, bottom, right) = (row, column, row, column);
        bool isExpanded;
        do
        {
            isExpanded = false;
            while (HasValue(rows, bottom + 1, left - 1, right + 1))
            {
                bottom++;
                isExpanded = true;
            }

            while (HasValue(rows, top - 1, left - 1, right + 1))
            {
                top--;
                isExpanded = true;
            }

            while (HasValue(columns, right + 1, top - 1, bottom + 1))
            {
                right++;
                isExpanded = true;
            }

            while (HasValue(columns, left - 1, top - 1, bottom + 1))
            {
                left--;
                isExpanded = true;
            }

            foreach (var range in merges)
            {
                if ((range.StartRow <= bottom + 1) && (range.EndRow >= top - 1) && (range.StartColumn <= right + 1) && (range.EndColumn >= left - 1) &&
                    ((range.StartRow < top) || (range.EndRow > bottom) || (range.StartColumn < left) || (range.EndColumn > right)))
                {
                    top = Math.Min(top, range.StartRow);
                    left = Math.Min(left, range.StartColumn);
                    bottom = Math.Max(bottom, range.EndRow);
                    right = Math.Max(right, range.EndColumn);
                    isExpanded = true;
                }
            }
        }
        while (isExpanded);

        return new ReportRange { StartRow = top, StartColumn = left, EndRow = bottom, EndColumn = right };
    }

    public int FindFirstColumn(ReportRange window)
    {
        for (var column = window.StartColumn; column <= window.EndColumn; column++)
        {
            if (spans.TryGetValue(column, out var line))
            {
                var index = ~line.BinarySearch((window.EndRow, Int32.MaxValue)) - 1;
                if ((index >= 0) && (line[index].EndRow >= window.StartRow))
                {
                    return column;
                }
            }
        }

        return window.EndColumn + 1;
    }
}
