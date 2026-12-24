namespace OysterReport.Internal;

internal sealed class RowBaseline
{
    public const int MinLow = 2;

    private readonly ReportSheet sheet;
    private readonly PrintLayout layout;
    private readonly CellTextStyles styles;
    private readonly int defaultLow;
    private readonly List<(int First, int Last, int Low)> bands = [];
    private readonly int[] offsets;

    public RowBaseline(ReportSheet sheet, PrintLayout layout, CellTextStyles styles)
    {
        this.sheet = sheet;
        this.layout = layout;
        this.styles = styles;
        offsets = new int[layout.Rows.Last + 1];

        var remaining = AddressHelper.MaxColumn;
        foreach (var band in sheet.ColumnBands)
        {
            remaining -= band.EndColumn - band.StartColumn + 1;
        }

        defaultLow = remaining > 0 ? Math.Max(MinLow, styles.ResolveLow(sheet.DefaultCellStyle)) : MinLow;
        foreach (var band in sheet.ColumnBands)
        {
            var low = styles.ResolveLow(band.Style);
            if (low > defaultLow)
            {
                bands.Add((band.StartColumn, band.EndColumn, low));
            }
        }
    }

    public int GetOffset(int row)
    {
        ref var offset = ref offsets[row];
        if (offset == 0)
        {
            var low = (int)Math.Round(ResolveLow(row) * styles.LowRatio, MidpointRounding.AwayFromZero);
            offset = PrintUnits.ScaleDots(low + FontLineMetrics.PrintRowPadding, styles.ScalePercent);
        }

        return offset;
    }

    private int ResolveLow(int row)
    {
        var rowStyle = sheet.GetRowDefinition(row)?.Style;
        var low = rowStyle is null ? defaultLow : Math.Max(MinLow, styles.ResolveLow(rowStyle));

        var cells = layout.Cells;
        var start = layout.FindFirstCellIndex(row);
        var end = start;
        ReportCellStyle? previous = null;
        for (; (end < cells.Count) && (cells[end].Row == row); end++)
        {
            var cell = cells[end];
            if (!ReferenceEquals(cell.Style, previous) && ((cell.Merge is null) || (cell.Merge.Range.StartRow == cell.Merge.Range.EndRow)))
            {
                previous = cell.Style;
                low = Math.Max(low, styles.ResolveLow(previous));
            }
        }

        if (rowStyle is null)
        {
            foreach (var (first, last, bandLow) in bands)
            {
                if ((bandLow > low) && HasUndefinedColumn(start, end, first, last))
                {
                    low = bandLow;
                }
            }
        }

        return low;
    }

    private bool HasUndefinedColumn(int start, int end, int first, int last)
    {
        var count = 0;
        for (var i = start; i < end; i++)
        {
            var column = layout.Cells[i].Column;
            count += (column >= first) && (column <= last) ? 1 : 0;
        }

        return count <= last - first;
    }
}
