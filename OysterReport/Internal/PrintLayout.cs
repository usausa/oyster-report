namespace OysterReport.Internal;

internal readonly record struct PrintFrame(int Left, int Top, int Width, int Height)
{
    public const int Reserve = 8;

    private const int FitReserve = Reserve + 1;

    public int Right => Left + Width;

    public int Bottom => Top + Height;

    public int AvailableWidth => Width - Reserve;

    public int AvailableHeight => Height - Reserve;

    public int FitWidth => Width - FitReserve;

    public int FitHeight => Height - FitReserve;

    public static PrintFrame Create(ReportRect pageBounds, ReportThickness margins)
    {
        var left = PrintUnits.ToDots(margins.Left);
        var top = PrintUnits.ToDots(margins.Top);
        return new PrintFrame(
            left,
            top,
            PrintUnits.ToDots(pageBounds.Width) - left - PrintUnits.ToDots(margins.Right),
            PrintUnits.ToDots(pageBounds.Height) - top - PrintUnits.ToDots(margins.Bottom));
    }
}

internal readonly record struct PrintPage(PrintSpan Rows, PrintSpan Columns);

internal sealed class PrintLayout
{
    private const int FullPercent = 100;
    private const int MinScalePercent = 10;
    private const int MaxScalePercent = 400;

    private static readonly ReportRange WholeSheet = new() { StartRow = 1, StartColumn = 1, EndRow = AddressHelper.MaxRow, EndColumn = AddressHelper.MaxColumn };

    private readonly ReportSheet sheet;
    private readonly List<ReportRange> contentRanges;
    private readonly List<ReportRange> printRanges;
    private readonly ReportRange titleRows;
    private readonly ReportRange titleColumns;

    public ReportRect PageBounds { get; }

    public PrintFrame Frame { get; }

    public ReportRect PrintableBounds =>
        new()
        {
            X = PrintUnits.ToPoint(Frame.Left),
            Y = PrintUnits.ToPoint(Frame.Top),
            Width = PrintUnits.ToPoint(Frame.Width),
            Height = PrintUnits.ToPoint(Frame.Height)
        };

    public IReadOnlyList<ReportCell> Cells { get; }

    public IReadOnlyList<ReportImage> Images { get; }

    public IReadOnlyList<ReportDrawing> UnsupportedDrawings { get; }

    public PrintAxis Rows { get; }

    public PrintAxis Columns { get; }

    public int ScalePercent { get; }

    public CellTextStyles? TextStyles { get; }

    public int TextEndColumn { get; }

    public IReadOnlyList<PrintPage> Pages { get; }

    private int SetupScalePercent => Math.Clamp(sheet.PageSetup.ScalePercent, MinScalePercent, MaxScalePercent);

    public PrintLayout(ReportSheet sheet, ReportRect pageBounds, Func<int, CellTextStyles>? createStyles = null)
    {
        this.sheet = sheet;
        PageBounds = pageBounds;
        Frame = PrintFrame.Create(pageBounds, sheet.PageSetup.Margins);
        Cells = sheet.GetSortedCells();
        contentRanges = sheet.Tables.Select(static x => x.Range).ToList();
        Images = CollectDrawings(sheet.Images);
        UnsupportedDrawings = CollectDrawings(sheet.UnsupportedDrawings);
        var contentRange = FindContentRange(WholeSheet);
        if ((createStyles is not null) && ((sheet.PrintAreas.Count == 0) || sheet.PrintAreas.Any(static x => x.Range.EndColumn == AddressHelper.MaxColumn)))
        {
            TextStyles = createStyles(sheet.PageSetup.FitToPage ? FullPercent : SetupScalePercent);
            var reachedColumn = AddTextRanges(TextStyles);
            if (reachedColumn >= contentRange.EndColumn)
            {
                TextEndColumn = Cells.All(x => x.Column < reachedColumn) ? reachedColumn : 0;
                contentRange = contentRange with { EndColumn = reachedColumn };
            }
        }

        printRanges = ResolvePrintRanges(contentRange);
        titleRows = sheet.TitleRows ?? default;
        titleColumns = sheet.TitleColumns ?? default;

        var fullRows = PrintAxis.CreateRows(sheet, FindLast(contentRange, titleRows, static x => x.EndRow) + 1);
        var fullColumns = PrintAxis.CreateColumns(sheet, FindLast(contentRange, titleColumns, static x => x.EndColumn) + 1);
        ScalePercent = ResolveScalePercent(fullRows, fullColumns);
        TextStyles = TextStyles?.ScalePercent == ScalePercent ? TextStyles : createStyles?.Invoke(ScalePercent);
        Rows = fullRows.Scale(ScalePercent);
        Columns = sheet.PageSetup.FitToPage ? fullColumns.Scale(ScalePercent) : fullColumns.Scale(ScalePercent).Limit(Math.Max(0, Frame.Width));
        Pages = CreatePages();
    }

    private List<T> CollectDrawings<T>(IReadOnlyList<T> drawings)
        where T : ReportDrawing
    {
        if (drawings.Count == 0)
        {
            return [];
        }

        var lastRow = sheet.GetLastVisibleRow();
        var lastColumn = sheet.GetLastVisibleColumn();
        var results = new List<T>(drawings.Count);
        foreach (var drawing in drawings)
        {
            if (DrawingPlacement.ResolveRange(sheet, drawing, lastRow, lastColumn) is { } range)
            {
                contentRanges.Add(range);
                results.Add(drawing);
            }
        }

        return results;
    }

    private int FindLast(ReportRange contentRange, ReportRange titleRange, Func<ReportRange, int> selector) =>
        printRanges.Append(contentRange).Append(titleRange).Max(selector);

    //--------------------------------------------------------------------------------
    // Text
    //--------------------------------------------------------------------------------

    private int AddTextRanges(CellTextStyles styles)
    {
        var reachedColumn = 0;
        for (var end = Cells.Count; end > 0;)
        {
            var row = Cells[end - 1].Row;
            var start = FindFirstCellIndex(row);
            var index = end - 1;
            while ((index >= start) && !StopsText(Cells[index]))
            {
                index--;
            }

            if (index >= start)
            {
                var column = FindReachedColumn(index, end, styles);
                if ((column > Cells[index].Column) && (sheet.GetPrintedRowHeightPoint(row) > 0d))
                {
                    contentRanges.Add(new ReportRange { StartRow = row, StartColumn = Cells[index].Column, EndRow = row, EndColumn = column });
                    reachedColumn = Math.Max(reachedColumn, column);
                }
            }

            end = start;
        }

        return reachedColumn;
    }

    private bool StopsText(ReportCell cell) =>
        ((cell.Merge is not null) || (cell.Value.Kind != CellValueKind.Blank)) && (sheet.GetPrintedColumnWidthPoint(cell.Column) > 0d);

    private int FindReachedColumn(int index, int end, CellTextStyles styles)
    {
        var cell = Cells[index];
        var column = CellTextLayout.ResolveEndColumn(Cells, index, end);
        if (!CellTextLayout.CanOverflow(cell))
        {
            return column;
        }

        var right = 0;
        for (var i = cell.Column; i <= column; i++)
        {
            right += GetColumnSize(i, styles.ScalePercent);
        }

        var reach = CellTextLayout.MeasureReach(cell, styles.Resolve(cell.Style), right);
        if (reach <= right)
        {
            return column;
        }

        var last = AddressHelper.MaxColumn;
        foreach (var range in sheet.MergedRanges.Select(static x => x.Range))
        {
            if ((range.StartColumn > column) && (range.StartColumn <= last) && (range.StartRow <= cell.Row) && (range.EndRow >= cell.Row))
            {
                last = range.StartColumn - 1;
            }
        }

        while ((reach > right) && (column < last))
        {
            column++;
            right += GetColumnSize(column, styles.ScalePercent);
        }

        return column;
    }

    public int GetTextWidth(int first, int last)
    {
        var width = Columns.GetLength(first, Math.Min(last, Columns.Last));
        for (var i = Columns.Last + 1; i <= last; i++)
        {
            width += GetColumnSize(i, ScalePercent);
        }

        return width;
    }

    private int GetColumnSize(int column, int scalePercent) =>
        PrintUnits.ScaleDots(PrintUnits.ToDots(sheet.GetPrintedColumnWidthPoint(column)), scalePercent);

    //--------------------------------------------------------------------------------
    // Range
    //--------------------------------------------------------------------------------

    private ReportRange FindContentRange(ReportRange area)
    {
        var endRow = 0;
        var endColumn = 0;
        for (var i = FindFirstCellIndex(area.StartRow); (i < Cells.Count) && (Cells[i].Row <= area.EndRow); i++)
        {
            var cell = Cells[i];
            if (((cell.Row > endRow) || (cell.Column > endColumn)) && area.Contains(cell.Row, cell.Column) && cell.HasContent && IsVisible(cell))
            {
                endRow = Math.Max(endRow, cell.Row);
                endColumn = Math.Max(endColumn, cell.Column);
            }
        }

        foreach (var range in contentRanges.Where(area.Intersects))
        {
            endRow = Math.Max(endRow, Math.Min(range.EndRow, area.EndRow));
            endColumn = Math.Max(endColumn, Math.Min(range.EndColumn, area.EndColumn));
        }

        return area with { EndRow = endRow, EndColumn = endColumn };
    }

    private bool IsVisible(ReportCell cell) =>
        (sheet.GetPrintedRowHeightPoint(cell.Row) > 0d) && (sheet.GetPrintedColumnWidthPoint(cell.Column) > 0d);

    private List<ReportRange> ResolvePrintRanges(ReportRange contentRange)
    {
        if (sheet.PrintAreas.Count == 0)
        {
            return contentRange.EndRow > 0 ? [contentRange] : [];
        }

        var ranges = new List<ReportRange>();
        foreach (var area in sheet.PrintAreas.Select(static x => x.Range))
        {
            if ((area.HasOpenEnd ? area.CloseEnds(FindContentRange(area)) : area) is { } range)
            {
                ranges.Add(range);
            }
        }

        return ranges;
    }

    public int FindFirstCellIndex(int row)
    {
        var low = 0;
        var high = Cells.Count;
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (Cells[middle].Row < row)
            {
                low = middle + 1;
            }
            else
            {
                high = middle;
            }
        }

        return low;
    }

    //--------------------------------------------------------------------------------
    // Scale
    //--------------------------------------------------------------------------------

    private int ResolveScalePercent(PrintAxis fullRows, PrintAxis fullColumns)
    {
        var setup = sheet.PageSetup;
        if (!setup.FitToPage)
        {
            return SetupScalePercent;
        }

        var percent = FullPercent;
        foreach (var range in printRanges)
        {
            if (setup.FitToPagesWide is { } wide)
            {
                percent = Math.Min(percent, fullColumns.GetFitPercent(range.StartColumn, range.EndColumn, (long)wide * Frame.FitWidth));
            }

            if (setup.FitToPagesTall is { } tall)
            {
                percent = Math.Min(percent, fullRows.GetFitPercent(range.StartRow, range.EndRow, (long)tall * Frame.FitHeight));
            }
        }

        while ((percent > MinScalePercent) && !Fits(fullRows.Scale(percent), fullColumns.Scale(percent)))
        {
            percent--;
        }

        return Math.Max(percent, MinScalePercent);
    }

    private bool Fits(PrintAxis rows, PrintAxis columns)
    {
        var setup = sheet.PageSetup;
        return printRanges.TrueForAll(x =>
            ((setup.FitToPagesWide is not { } wide) || columns.Fits(x.StartColumn, x.EndColumn, Frame.FitWidth, wide, titleColumns.StartColumn, titleColumns.EndColumn)) &&
            ((setup.FitToPagesTall is not { } tall) || rows.Fits(x.StartRow, x.EndRow, Frame.FitHeight, tall, titleRows.StartRow, titleRows.EndRow)));
    }

    //--------------------------------------------------------------------------------
    // Page
    //--------------------------------------------------------------------------------

    private List<PrintPage> CreatePages()
    {
        var setup = sheet.PageSetup;
        var rowBreaks = CreateBreaks(sheet.HorizontalPageBreaks, setup.FitToPage && (setup.FitToPagesTall is not null));
        var columnBreaks = CreateBreaks(sheet.VerticalPageBreaks, setup.FitToPage && (setup.FitToPagesWide is not null));

        var pages = new List<PrintPage>();
        foreach (var range in printRanges)
        {
            var rowSpans = Rows.Split(range.StartRow, range.EndRow, Frame.AvailableHeight, rowBreaks, titleRows.StartRow, titleRows.EndRow);
            var columnSpans = Columns.Split(range.StartColumn, range.EndColumn, Frame.AvailableWidth, columnBreaks, titleColumns.StartColumn, titleColumns.EndColumn);
            pages.AddRange(setup.PrintsOverThenDown
                ? rowSpans.SelectMany(x => columnSpans.Select(y => new PrintPage(x, y)))
                : columnSpans.SelectMany(x => rowSpans.Select(y => new PrintPage(y, x))));
        }

        if (sheet.PrintAreas.Count == 0)
        {
            while ((pages.Count > 0) && !pages[^1].Rows.HasTitle && !pages[^1].Columns.HasTitle && (FindContentRange(ToRange(pages[^1])).EndRow == 0))
            {
                pages.RemoveAt(pages.Count - 1);
            }
        }

        return pages;
    }

    private static HashSet<int>? CreateBreaks(IReadOnlyList<ReportPageBreak> pageBreaks, bool isIgnored) =>
        isIgnored || (pageBreaks.Count == 0) ? null : [.. pageBreaks.Select(static x => x.Index)];

    private static ReportRange ToRange(PrintPage page) =>
        new()
        {
            StartRow = page.Rows.First,
            StartColumn = page.Columns.First,
            EndRow = page.Rows.Last,
            EndColumn = page.Columns.Last
        };
}
