namespace OysterReport.Internal;

internal static class DrawingPlacement
{
    private const double LengthTolerance = 1e-6;

    //--------------------------------------------------------------------------------
    // Cells
    //--------------------------------------------------------------------------------

    public static ReportRange? ResolveRange(ReportSheet sheet, ReportDrawing drawing, int lastRow, int lastColumn)
    {
        ParseFrom(drawing, out var fromRow, out var fromColumn);
        var top = drawing.Offset.Y;
        var left = drawing.Offset.X;
        if (drawing.FromCellAddress.Length > 0)
        {
            top = Math.Min(top, sheet.GetPrintedRowHeightPoint(fromRow));
            left = Math.Min(left, sheet.GetPrintedColumnWidthPoint(fromColumn));
        }

        var toRow = fromRow;
        var toColumn = fromColumn;
        var bottom = top + drawing.HeightPoint;
        var right = left + drawing.WidthPoint;
        if (drawing.ToCellAddress is { } address)
        {
            AddressHelper.ParseAddress(address, out toRow, out toColumn);
            bottom = Math.Min(drawing.ToOffset.Y, sheet.GetPrintedRowHeightPoint(toRow));
            right = Math.Min(drawing.ToOffset.X, sheet.GetPrintedColumnWidthPoint(toColumn));
        }

        if ((drawing is ReportImage { InCell: false }) && (fromColumn == toColumn) && (right <= left))
        {
            return null;
        }

        if (!TryFindSpan(drawing, fromRow, top, toRow, bottom, sheet.GetPrintedRowHeightPoint, lastRow, out var startRow, out var endRow) ||
            !TryFindSpan(drawing, fromColumn, left, toColumn, right, sheet.GetPrintedColumnWidthPoint, lastColumn, out var startColumn, out var endColumn))
        {
            return null;
        }

        var range = new ReportRange { StartRow = startRow, StartColumn = startColumn, EndRow = endRow, EndColumn = endColumn };
        return IsInCell(drawing) ? range.CloseEnds(range with { EndRow = startRow, EndColumn = startColumn }) : range;
    }

    private static bool TryFindSpan(ReportDrawing drawing, int from, double fromOffset, int to, double toOffset, Func<int, double> getSize, int last, out int start, out int end)
    {
        start = FindCell(from, fromOffset, getSize, last, out _);
        if (IsInCell(drawing))
        {
            end = to;
            return (start <= last) && (start <= end);
        }

        end = FindCell(to, toOffset, getSize, last, out var remaining);
        return (start <= last) && ((start < end) || ((start == end) && ((remaining > LengthTolerance) || ((drawing is not ReportImage) && (getSize(from) > 0d)))));
    }

    private static int FindCell(int start, double offset, Func<int, double> getSize, int last, out double remaining)
    {
        remaining = offset;
        for (var i = start; i <= last; i++)
        {
            var size = getSize(i);
            if (remaining <= size - LengthTolerance)
            {
                return i;
            }

            remaining -= size;
        }

        return last + 1;
    }

    //--------------------------------------------------------------------------------
    // Position
    //--------------------------------------------------------------------------------

    public static ReportRect ResolveBounds(ReportDrawing drawing, PrintAxis rows, PrintAxis columns, double scale)
    {
        ParseFrom(drawing, out var startRow, out var startColumn);
        var isAnchored = drawing.FromCellAddress.Length > 0;
        var left = columns.GetStart(startColumn) + ResolveOffset(drawing.Offset.X * scale, isAnchored ? columns.GetSize(startColumn) : null);
        var top = rows.GetStart(startRow) + ResolveOffset(drawing.Offset.Y * scale, isAnchored ? rows.GetSize(startRow) : null);

        double right;
        double bottom;
        if (drawing.ToCellAddress is { } address)
        {
            AddressHelper.ParseAddress(address, out var endRow, out var endColumn);
            if (IsInCell(drawing))
            {
                right = columns.GetEnd(Math.Min(endColumn, columns.LastUsed));
                bottom = rows.GetEnd(Math.Min(endRow, rows.LastUsed));
            }
            else
            {
                endRow = Math.Min(endRow, rows.Last);
                endColumn = Math.Min(endColumn, columns.Last);
                right = columns.GetStart(endColumn) + ResolveOffset(drawing.ToOffset.X * scale, columns.GetSize(endColumn));
                bottom = rows.GetStart(endRow) + ResolveOffset(drawing.ToOffset.Y * scale, rows.GetSize(endRow));
            }
        }
        else
        {
            right = left + PrintUnits.ToExactDots(drawing.WidthPoint * scale);
            bottom = top + PrintUnits.ToExactDots(drawing.HeightPoint * scale);
        }

        return new ReportRect
        {
            X = left + ((right - left) * drawing.Part.X),
            Y = top + ((bottom - top) * drawing.Part.Y),
            Width = (right - left) * drawing.Part.Width,
            Height = (bottom - top) * drawing.Part.Height
        };
    }

    public static void FixBounds(ReportSheet sheet, ReportDrawing drawing)
    {
        AddressHelper.ParseAddress(drawing.FromCellAddress, out var startRow, out var startColumn);
        AddressHelper.ParseAddress(drawing.ToCellAddress!, out var endRow, out var endColumn);
        var left = Math.Min(drawing.Offset.X, sheet.GetPrintedColumnWidthPoint(startColumn));
        var top = Math.Min(drawing.Offset.Y, sheet.GetPrintedRowHeightPoint(startRow));
        var right = Math.Min(drawing.ToOffset.X, sheet.GetPrintedColumnWidthPoint(endColumn));
        var bottom = Math.Min(drawing.ToOffset.Y, sheet.GetPrintedRowHeightPoint(endRow));

        drawing.WidthPoint = SumSizes(startColumn, endColumn, sheet.GetPrintedColumnWidthPoint) + right - left;
        drawing.HeightPoint = SumSizes(startRow, endRow, sheet.GetPrintedRowHeightPoint) + bottom - top;
        drawing.ToCellAddress = null;
        if (drawing.Placement == ReportDrawingPlacement.Absolute)
        {
            drawing.Offset = new ReportOffset
            {
                X = SumSizes(1, startColumn, sheet.GetPrintedColumnWidthPoint) + left,
                Y = SumSizes(1, startRow, sheet.GetPrintedRowHeightPoint) + top
            };
            drawing.FromCellAddress = string.Empty;
        }
    }

    private static double SumSizes(int start, int end, Func<int, double> getSize)
    {
        var length = 0d;
        for (var i = start; i < end; i++)
        {
            length += getSize(i);
        }

        return length;
    }

    private static double ResolveOffset(double points, int? cellSize)
    {
        var offset = PrintUnits.ToExactDots(points);
        return cellSize is { } size ? Math.Min(offset, size) : offset;
    }

    private static bool IsInCell(ReportDrawing drawing) => drawing is ReportImage { InCell: true };

    private static void ParseFrom(ReportDrawing drawing, out int row, out int column)
    {
        if (drawing.FromCellAddress.Length == 0)
        {
            row = 1;
            column = 1;
            return;
        }

        AddressHelper.ParseAddress(drawing.FromCellAddress, out row, out column);
    }
}
