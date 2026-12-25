namespace OysterReport.Internal;

using System.Buffers;

internal sealed class PdfPageComposer : IDisposable
{
    private const int FrameInset = CellTextLayout.Origin;

    private readonly ReportSheet sheet;
    private readonly PrintLayout layout;
    private readonly PrintAxis rows;
    private readonly PrintAxis columns;
    private readonly double scale;
    private readonly double pointsPerDot;
    private readonly CellTextLayout textLayout;

    private readonly IReadOnlyList<ReportCell> cells;
    private readonly List<ReportRange> splitMerges;
    private readonly Dictionary<ReportRange, CellText?> splitTexts = [];
    private readonly List<(ReportImage Image, ReportRect Bounds)> images;
    private readonly List<(string Name, ReportRect Bounds)> unsupportedDrawings;

    private CellText?[] texts;
    private CellRegions? regions;

    public PdfPageComposer(ReportSheet sheet, PrintLayout layout, CellTextStyles styles, ReportRenderOption renderOption)
    {
        this.sheet = sheet;
        this.layout = layout;
        rows = layout.Rows;
        columns = layout.Columns;
        scale = layout.ScalePercent / 100d;
        pointsPerDot = PrintUnits.ToPoint(1d) / scale;
        textLayout = new CellTextLayout(styles, new RowBaseline(sheet, layout, styles), renderOption);

        cells = layout.Cells;
        texts = ArrayPool<CellText?>.Shared.Rent(cells.Count);
        splitMerges = CollectSplitMerges();
        images = layout.Images.Select(x => (x, ResolveBounds(x))).ToList();
        unsupportedDrawings = renderOption.OnRenderWarning is null ? [] : layout.UnsupportedDrawings.Select(x => (x.Name, ResolveBounds(x))).ToList();
    }

    public void Dispose()
    {
        textLayout.Dispose();
        var array = texts;
        texts = [];
        if (array.Length > 0)
        {
            ArrayPool<CellText?>.Shared.Return(array, true);
        }
    }

    private ReportRect ResolveBounds(ReportDrawing drawing) =>
        DrawingPlacement.ResolveBounds(drawing, rows, columns, scale);

    private List<ReportRange> CollectSplitMerges()
    {
        if (sheet.MergedRanges.Count == 0)
        {
            return [];
        }

        var rowStarts = CollectBandStarts(layout.Pages.Select(static x => x.Rows));
        var columnStarts = CollectBandStarts(layout.Pages.Select(static x => x.Columns));
        var results = new List<ReportRange>();
        foreach (var range in sheet.MergedRanges.Select(static x => x.Range))
        {
            if ((range.StartRow <= rows.Last) && (range.StartColumn <= columns.Last) &&
                ((rows.GetSize(range.StartRow) == 0) || (columns.GetSize(range.StartColumn) == 0) ||
                 rowStarts.Exists(x => (x > range.StartRow) && (x <= range.EndRow)) ||
                 columnStarts.Exists(x => (x > range.StartColumn) && (x <= range.EndColumn))))
            {
                results.Add(range);
            }
        }

        return results;
    }

    private static List<int> CollectBandStarts(IEnumerable<PrintSpan> spans) =>
        spans.SelectMany(static x => x.HasTitle ? new[] { x.TitleFirst, x.First } : [x.First]).Distinct().ToList();

    //--------------------------------------------------------------------------------
    // Page
    //--------------------------------------------------------------------------------

    public void Compose(PrintPage page, PooledList<PdfCellRenderInfo> pageCells, List<PdfImageRenderInfo> pageImages)
    {
        pageCells.Clear();
        pageImages.Clear();

        var setup = sheet.PageSetup;
        var frame = layout.Frame;
        var rowBands = CreateBands(rows, page.Rows, frame.Top, frame.Height, setup.CenterVertically);
        var columnBands = CreateBands(columns, page.Columns, frame.Left, frame.Width, setup.CenterHorizontally);

        foreach (var rowBand in rowBands)
        {
            foreach (var columnBand in columnBands)
            {
                AddSplitMerges(pageCells, rowBand, columnBand);
                AddImages(pageImages, rowBand, columnBand);
            }

            AddCells(pageCells, rowBand, columnBands);
        }
    }

    private static PrintBand[] CreateBands(PrintAxis axis, PrintSpan span, int origin, int frameLength, bool isCentered)
    {
        var length = axis.GetLength(span);
        var start = origin + (isCentered && (length <= frameLength) ? ((frameLength - length) / 2) - PrintFrame.Reserve : 0);
        if (!span.HasTitle)
        {
            return [new PrintBand(span.First, span.Last, start - axis.GetStart(span.First))];
        }

        var titleLength = axis.GetLength(span.TitleFirst, span.TitleLast);
        return
        [
            new PrintBand(span.TitleFirst, span.TitleLast, start - axis.GetStart(span.TitleFirst)),
            new PrintBand(span.First, span.Last, start + titleLength - axis.GetStart(span.First))
        ];
    }

    private static ReportRange ToRange(PrintBand rowBand, PrintBand columnBand) =>
        new() { StartRow = rowBand.First, StartColumn = columnBand.First, EndRow = rowBand.Last, EndColumn = columnBand.Last };

    private ReportRect ToBounds(int startRow, int startColumn, int endRow, int endColumn, PrintBand rowBand, PrintBand columnBand)
    {
        var top = rows.GetStart(startRow);
        var left = columns.GetStart(startColumn);
        return new ReportRect
        {
            X = (left + columnBand.Shift) * pointsPerDot,
            Y = (top + rowBand.Shift) * pointsPerDot,
            Width = (columns.GetEnd(endColumn) - left) * pointsPerDot,
            Height = (rows.GetEnd(endRow) - top) * pointsPerDot
        };
    }

    //--------------------------------------------------------------------------------
    // Cell
    //--------------------------------------------------------------------------------

    private void AddCells(PooledList<PdfCellRenderInfo> results, PrintBand rowBand, PrintBand[] columnBands)
    {
        var start = layout.FindFirstCellIndex(rowBand.First);
        while ((start < cells.Count) && (cells[start].Row <= rowBand.Last))
        {
            var row = cells[start].Row;
            var end = start + 1;
            while ((end < cells.Count) && (cells[end].Row == row))
            {
                end++;
            }

            if (rows.GetSize(row) > 0)
            {
                foreach (var columnBand in columnBands)
                {
                    AddRowCells(results, new RowCells(row, start, end), rowBand, columnBand);
                }
            }

            start = end;
        }
    }

    private void AddRowCells(PooledList<PdfCellRenderInfo> results, RowCells rowCells, PrintBand rowBand, PrintBand columnBand)
    {
        var index = rowCells.Start;
        while ((index < rowCells.End) && (cells[index].Column < columnBand.First))
        {
            index++;
        }

        AddPrecedingText(results, rowCells, index, rowBand, columnBand);

        for (; (index < rowCells.End) && (cells[index].Column <= columnBand.Last); index++)
        {
            var cell = cells[index];
            if (columns.GetSize(cell.Column) == 0)
            {
                continue;
            }

            if (cell.Merge is { } merge)
            {
                if ((merge.Range.StartRow == cell.Row) && (merge.Range.StartColumn == cell.Column))
                {
                    AddMergedCell(results, cell, merge.Range, texts[index] ??= CreateMergedText(cell, merge.Range), rowBand, columnBand);
                }

                continue;
            }

            if ((cell.DisplayText.Length == 0) && !cell.Style.HasVisibleFormat && (sheet.Tables.Count == 0))
            {
                continue;
            }

            var text = GetText(rowCells, index);
            results.Add(new PdfCellRenderInfo
            {
                Cell = cell,
                BackgroundColorHex = ResolveBackgroundColor(cell, sheet.Tables),
                OuterBounds = ToBounds(cell.Row, cell.Column, cell.Row, cell.Column, rowBand, columnBand),
                Text = text,
                TextLeft = columns.GetStart(cell.Column) + columnBand.Shift,
                TextTop = rows.GetStart(cell.Row) + rowBand.Shift,
                TextClip = text is null ? null : ResolveTextClip(rowCells, index, text, columnBand)
            });
        }

        AddFollowingText(results, rowCells, index, rowBand, columnBand);
    }

    private static string ResolveBackgroundColor(ReportCell cell, IReadOnlyList<ReportTable> tables)
    {
        var hex = cell.Style.Fill.BackgroundColorHex;
        if (!hex.StartsWith("#00", StringComparison.Ordinal))
        {
            return hex;
        }

        for (var i = tables.Count - 1; i >= 0; i--)
        {
            var table = tables[i];
            if (!table.ShowRowStripes || String.IsNullOrEmpty(table.StripeColorHex))
            {
                continue;
            }

            var firstDataRow = table.Range.StartRow + (table.ShowHeader ? 1 : 0);
            var lastDataRow = table.Range.EndRow - (table.ShowTotals ? 1 : 0);
            if ((cell.Row < firstDataRow) || (cell.Row > lastDataRow) ||
                (((cell.Row - firstDataRow) % 2) != 0) ||
                (cell.Column < table.Range.StartColumn) || (cell.Column > table.Range.EndColumn))
            {
                continue;
            }

            return table.StripeColorHex;
        }

        return hex;
    }

    //--------------------------------------------------------------------------------
    // Merged cell
    //--------------------------------------------------------------------------------

    private void AddSplitMerges(PooledList<PdfCellRenderInfo> results, PrintBand rowBand, PrintBand columnBand)
    {
        var window = ToRange(rowBand, columnBand);
        foreach (var range in splitMerges)
        {
            var isOwnerOnPage = window.Contains(range.StartRow, range.StartColumn) && (rows.GetSize(range.StartRow) > 0) && (columns.GetSize(range.StartColumn) > 0);
            if (!isOwnerOnPage && window.Intersects(range) && (sheet.FindCell(range.StartRow, range.StartColumn) is { } owner))
            {
                if (!splitTexts.TryGetValue(range, out var text))
                {
                    text = CreateMergedText(owner, range);
                    splitTexts[range] = text;
                }

                AddMergedCell(results, owner, range, text, rowBand, columnBand);
            }
        }
    }

    private CellText? CreateMergedText(ReportCell cell, ReportRange range) =>
        textLayout.Create(
            cell,
            columns.GetLength(range.StartColumn, Math.Min(range.EndColumn, columns.LastUsed)),
            rows.GetLength(range.StartRow, Math.Min(range.EndRow, rows.LastUsed)));

    private void AddMergedCell(PooledList<PdfCellRenderInfo> results, ReportCell cell, ReportRange range, CellText? text, PrintBand rowBand, PrintBand columnBand)
    {
        var startRow = Math.Max(range.StartRow, rowBand.First);
        var startColumn = Math.Max(range.StartColumn, columnBand.First);
        var endRow = Math.Min(range.EndRow, rowBand.Last);
        var endColumn = Math.Min(range.EndColumn, columnBand.Last);
        if ((rows.GetLength(startRow, endRow) == 0) || (columns.GetLength(startColumn, endColumn) == 0))
        {
            return;
        }

        var cutSides =
            ((startColumn > range.StartColumn) || (columns.GetSize(range.StartColumn) == 0) ? PdfCellSides.Left : PdfCellSides.None) |
            ((startRow > range.StartRow) || (rows.GetSize(range.StartRow) == 0) ? PdfCellSides.Top : PdfCellSides.None) |
            ((endColumn < range.EndColumn) || (columns.GetSize(range.EndColumn) == 0) ? PdfCellSides.Right : PdfCellSides.None) |
            ((endRow < range.EndRow) || (rows.GetSize(range.EndRow) == 0) ? PdfCellSides.Bottom : PdfCellSides.None);

        var left = columns.GetStart(range.StartColumn);
        var top = rows.GetStart(range.StartRow);
        var frame = new TextBox(
            startColumn > range.StartColumn ? columns.GetStart(startColumn) - left + FrameInset : 0d,
            startRow > range.StartRow ? rows.GetStart(startRow) - top + FrameInset : 0d,
            endColumn < range.EndColumn ? columns.GetEnd(endColumn) - left + FrameInset : columns.GetEnd(endColumn) - left,
            endRow < range.EndRow ? rows.GetEnd(endRow) - top + FrameInset : rows.GetEnd(endRow) - top);
        var textBounds = text?.GetBounds() ?? default;
        results.Add(new PdfCellRenderInfo
        {
            Cell = cell,
            BackgroundColorHex = ResolveBackgroundColor(cell, sheet.Tables),
            OuterBounds = ToBounds(startRow, startColumn, endRow, endColumn, rowBand, columnBand),
            Text = textBounds.Intersects(frame) ? text : null,
            TextLeft = left + columnBand.Shift,
            TextTop = top + rowBand.Shift,
            TextClip = (text is null) || frame.Contains(textBounds) ? null : frame,
            CutSides = cutSides
        });
    }

    //--------------------------------------------------------------------------------
    // Text
    //--------------------------------------------------------------------------------

    private CellText? GetText(RowCells rowCells, int index)
    {
        var cell = cells[index];
        return cell.DisplayText.Length == 0
            ? null
            : texts[index] ??= textLayout.Create(cell, layout.GetTextWidth(cell.Column, CellTextLayout.ResolveEndColumn(cells, index, rowCells.End)), rows.GetSize(cell.Row));
    }

    private TextBox? ResolveTextClip(RowCells rowCells, int index, CellText text, PrintBand columnBand)
    {
        var column = cells[index].Column;
        var origin = columns.GetStart(column);
        var frame = new TextBox(FrameInset, FrameInset, Math.Min(text.Width - FrameInset, columns.GetEnd(columnBand.Last) + FrameInset - origin), text.Height - FrameInset);
        var bounds = text.GetBounds();
        if (frame.Contains(bounds))
        {
            return null;
        }

        if (text.OverflowsLeft && (bounds.Left < frame.Left))
        {
            var stop = FindPrecedingStop(rowCells, column, index - 1, columnBand.First, origin + bounds.Left);
            frame = frame with { Left = columns.GetStart(stop + 1) + FrameInset - origin };
        }

        if (text.OverflowsRight && (bounds.Right > frame.Right))
        {
            var stop = FindFollowingStop(rowCells, column, index + 1, columnBand.Last, origin + bounds.Right);
            frame = frame with { Right = columns.GetStart(stop) + (stop > columnBand.Last ? FrameInset : -FrameInset) - origin };
        }

        return frame.Contains(bounds) || text.FitsInk(frame) ? null : frame;
    }

    private bool StopsText(ReportCell cell) =>
        ((cell.Merge is not null) || (cell.Value.Kind != CellValueKind.Blank)) && (cell.Column <= columns.Last) && (columns.GetSize(cell.Column) > 0);

    private int FindPrecedingStop(RowCells rowCells, int column, int index, int firstColumn, double reach)
    {
        var stop = firstColumn - 1;
        var isContinuous = true;
        var expected = column - 1;
        for (; (index >= rowCells.Start) && (cells[index].Column >= firstColumn) && (columns.GetEnd(cells[index].Column) > reach); index--, expected--)
        {
            isContinuous &= cells[index].Column == expected;
            if (StopsText(cells[index]))
            {
                stop = cells[index].Column;
                break;
            }
        }

        if (isContinuous && (expected <= stop))
        {
            return stop;
        }

        foreach (var range in sheet.MergedRanges.Select(static x => x.Range))
        {
            if ((range.EndColumn > stop) && (range.EndColumn < column) && (range.StartRow <= rowCells.Row) && (range.EndRow >= rowCells.Row))
            {
                stop = range.EndColumn;
            }
        }

        return stop;
    }

    private int FindFollowingStop(RowCells rowCells, int column, int index, int lastColumn, double reach)
    {
        var stop = lastColumn + 1;
        var isContinuous = true;
        var expected = column + 1;
        for (; (index < rowCells.End) && (cells[index].Column <= lastColumn) && (columns.GetStart(cells[index].Column) < reach); index++, expected++)
        {
            isContinuous &= cells[index].Column == expected;
            if (StopsText(cells[index]))
            {
                stop = cells[index].Column;
                break;
            }
        }

        if (isContinuous && (expected >= stop))
        {
            return stop;
        }

        foreach (var range in sheet.MergedRanges.Select(static x => x.Range))
        {
            if ((range.StartColumn > column) && (range.StartColumn < stop) && (range.StartRow <= rowCells.Row) && (range.EndRow >= rowCells.Row))
            {
                stop = range.StartColumn;
            }
        }

        return stop;
    }

    //--------------------------------------------------------------------------------
    // Text from other pages
    //--------------------------------------------------------------------------------

    private void AddPrecedingText(PooledList<PdfCellRenderInfo> results, RowCells rowCells, int next, PrintBand rowBand, PrintBand columnBand)
    {
        var index = next - 1;
        while ((index >= rowCells.Start) && !StopsText(cells[index]))
        {
            index--;
        }

        if ((index < rowCells.Start) || (GetPrecedingText(rowCells, index) is not { } text))
        {
            return;
        }

        var column = cells[index].Column;
        var bounds = text.GetBounds();
        var right = columns.GetStart(column) + (text.OverflowsRight ? bounds.Right : Math.Min(text.Width, bounds.Right));
        if (right <= columns.GetStart(columnBand.First))
        {
            return;
        }

        var hasLines = (text.Runs is [var head, .., var tail]) && (head.Y < tail.Y);
        var first = hasLines ? columnBand.First : FindFirstColumn(rowBand, columnBand);
        if ((first > columnBand.Last) || (right <= columns.GetStart(first)))
        {
            return;
        }

        var stop = FindFollowingStop(rowCells, column, next, columnBand.Last, right);
        if (stop > first)
        {
            AddOverflowText(results, cells[index], text, first, stop - 1, columnBand.First, stop, rowBand, columnBand);
        }
    }

    private CellText? GetPrecedingText(RowCells rowCells, int index)
    {
        if (CellTextLayout.IsCenteredAcross(cells[index]))
        {
            return GetText(rowCells, index);
        }

        return GetOverflowText(rowCells, index) is { OverflowsRight: true } text ? text : null;
    }

    private int FindFirstColumn(PrintBand rowBand, PrintBand columnBand)
    {
        var (startRow, startColumn, endRow) = (rowBand.First, columnBand.First, rowBand.Last);
        while ((startRow < endRow) && (rows.GetSize(startRow) == 0))
        {
            startRow++;
        }

        while ((endRow > startRow) && (rows.GetSize(endRow) == 0))
        {
            endRow--;
        }

        while ((startColumn < columnBand.Last) && (columns.GetSize(startColumn) == 0))
        {
            startColumn++;
        }

        regions ??= new CellRegions(sheet, cells);
        var column = regions.FindFirstColumn(new ReportRange { StartRow = startRow, StartColumn = startColumn, EndRow = endRow, EndColumn = columnBand.Last });
        return layout.TextEndColumn >= columnBand.First ? Math.Min(column, layout.TextEndColumn) : column;
    }

    private void AddFollowingText(PooledList<PdfCellRenderInfo> results, RowCells rowCells, int next, PrintBand rowBand, PrintBand columnBand)
    {
        var index = next;
        while ((index < rowCells.End) && !StopsText(cells[index]))
        {
            index++;
        }

        if ((index == rowCells.End) || (GetOverflowText(rowCells, index) is not { OverflowsLeft: true } text))
        {
            return;
        }

        var column = cells[index].Column;
        var left = columns.GetStart(column) + text.GetBounds().Left;
        if (left >= columns.GetEnd(columnBand.Last))
        {
            return;
        }

        var stop = FindPrecedingStop(rowCells, column, next - 1, columnBand.First, left);
        if (stop < columnBand.Last)
        {
            AddOverflowText(results, cells[index], text, stop + 1, columnBand.Last, stop + 1, columnBand.Last + 1, rowBand, columnBand);
        }
    }

    private CellText? GetOverflowText(RowCells rowCells, int index) =>
        CellTextLayout.CanOverflow(cells[index]) ? GetText(rowCells, index) : null;

    private void AddOverflowText(PooledList<PdfCellRenderInfo> results, ReportCell cell, CellText text, int startColumn, int endColumn, int first, int stop, PrintBand rowBand, PrintBand columnBand)
    {
        var left = columns.GetStart(cell.Column);
        results.Add(new PdfCellRenderInfo
        {
            Cell = cell,
            BackgroundColorHex = string.Empty,
            OuterBounds = ToBounds(cell.Row, startColumn, cell.Row, endColumn, rowBand, columnBand),
            Text = text,
            TextLeft = left + columnBand.Shift,
            TextTop = rows.GetStart(cell.Row) + rowBand.Shift,
            TextClip = new TextBox(
                columns.GetStart(first) + FrameInset - left,
                FrameInset,
                columns.GetStart(stop) + (stop > columnBand.Last ? FrameInset : -FrameInset) - left,
                text.Height - FrameInset),
            IsOverflowText = true
        });
    }

    //--------------------------------------------------------------------------------
    // Drawing
    //--------------------------------------------------------------------------------

    private void AddImages(List<PdfImageRenderInfo> results, PrintBand rowBand, PrintBand columnBand)
    {
        if (images.Count == 0)
        {
            return;
        }

        var window = ToWindow(rowBand, columnBand);
        window = window with
        {
            Width = Math.Min(window.Width, layout.Frame.Right - columnBand.Shift - window.X),
            Height = Math.Min(window.Height, layout.Frame.Bottom - rowBand.Shift - window.Y)
        };
        if ((window.Width <= 0d) || (window.Height <= 0d))
        {
            return;
        }

        foreach (var (image, bounds) in images)
        {
            if ((bounds.X >= window.Right) || (bounds.Right <= window.X) || (bounds.Y >= window.Bottom) || (bounds.Bottom <= window.Y))
            {
                continue;
            }

            var isInside = (bounds.X >= window.X) && (bounds.Right <= window.Right) && (bounds.Y >= window.Y) && (bounds.Bottom <= window.Bottom);
            results.Add(new PdfImageRenderInfo
            {
                Name = image.Name,
                Bounds = ToPageBounds(bounds, rowBand, columnBand),
                ClipBounds = isInside ? null : ToPageBounds(window, rowBand, columnBand),
                Fit = image.Fit,
                InCell = image.InCell,
                ImageBytes = image.ImageBytes
            });
        }
    }

    private ReportRect ToWindow(PrintBand rowBand, PrintBand columnBand) =>
        new()
        {
            X = columns.GetStart(columnBand.First),
            Y = rows.GetStart(rowBand.First),
            Width = columns.GetLength(columnBand.First, columnBand.Last),
            Height = rows.GetLength(rowBand.First, rowBand.Last)
        };

    private ReportRect ToPageBounds(ReportRect bounds, PrintBand rowBand, PrintBand columnBand) =>
        new()
        {
            X = (bounds.X + columnBand.Shift) * pointsPerDot,
            Y = (bounds.Y + rowBand.Shift) * pointsPerDot,
            Width = bounds.Width * pointsPerDot,
            Height = bounds.Height * pointsPerDot
        };

    public IReadOnlyList<string> CollectUnsupportedDrawings()
    {
        if (unsupportedDrawings.Count == 0)
        {
            return [];
        }

        var windows = layout.Pages
            .SelectMany(x => CreateBands(rows, x.Rows, 0, 0, false).SelectMany(y => CreateBands(columns, x.Columns, 0, 0, false).Select(z => ToWindow(y, z))))
            .ToList();
        return unsupportedDrawings
            .Where(x => ((x.Bounds.Width > 0d) || (x.Bounds.Height > 0d)) &&
                        windows.Exists(y => (x.Bounds.X <= y.Right) && (x.Bounds.Right >= y.X) && (x.Bounds.Y <= y.Bottom) && (x.Bounds.Bottom >= y.Y)))
            .Select(static x => x.Name)
            .ToList();
    }

    private readonly record struct RowCells(int Row, int Start, int End);
}
