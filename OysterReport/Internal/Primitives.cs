namespace OysterReport.Internal;

using System.Diagnostics.CodeAnalysis;

[ExcludeFromCodeCoverage]
internal readonly record struct ReportOffset
{
    public double X { get; init; }

    public double Y { get; init; }
}

[ExcludeFromCodeCoverage]
internal readonly record struct ReportThickness
{
    public double Left { get; init; }

    public double Top { get; init; }

    public double Right { get; init; }

    public double Bottom { get; init; }
}

[ExcludeFromCodeCoverage]
internal readonly record struct ReportLine
{
    public double X1 { get; init; }

    public double Y1 { get; init; }

    public double X2 { get; init; }

    public double Y2 { get; init; }
}

[ExcludeFromCodeCoverage]
internal readonly record struct ReportRect
{
    public double X { get; init; }

    public double Y { get; init; }

    public double Width { get; init; }

    public double Height { get; init; }

    public double Right => X + Width;

    public double Bottom => Y + Height;

    public ReportRect Deflate(ReportThickness thickness) =>
        new()
        {
            X = X + thickness.Left,
            Y = Y + thickness.Top,
            Width = Math.Max(0, Width - thickness.Left - thickness.Right),
            Height = Math.Max(0, Height - thickness.Top - thickness.Bottom)
        };
}

[ExcludeFromCodeCoverage]
internal readonly record struct ReportRange
{
    public int StartRow { get; init; }

    public int StartColumn { get; init; }

    public int EndRow { get; init; }

    public int EndColumn { get; init; }

    public bool IsSingleCell => (StartRow == EndRow) && (StartColumn == EndColumn);

    public bool CoversAllRows => (StartRow == 1) && (EndRow == AddressHelper.MaxRow);

    public bool CoversAllColumns => (StartColumn == 1) && (EndColumn == AddressHelper.MaxColumn);

    public bool HasOpenEnd => (EndRow == AddressHelper.MaxRow) || (EndColumn == AddressHelper.MaxColumn);

    public bool Contains(int row, int column) =>
        (row >= StartRow) &&
        (row <= EndRow) &&
        (column >= StartColumn) &&
        (column <= EndColumn);

    public bool Intersects(ReportRange other) =>
        (StartRow <= other.EndRow) &&
        (EndRow >= other.StartRow) &&
        (StartColumn <= other.EndColumn) &&
        (EndColumn >= other.StartColumn);

    public ReportRange? CloseEnds(ReportRange usedRange)
    {
        var range = this with
        {
            EndRow = EndRow == AddressHelper.MaxRow ? usedRange.EndRow : EndRow,
            EndColumn = EndColumn == AddressHelper.MaxColumn ? usedRange.EndColumn : EndColumn
        };
        return (range.StartRow <= range.EndRow) && (range.StartColumn <= range.EndColumn) ? range : null;
    }

    public bool SpansInsertion(int insertAtRow) => (StartRow < insertAtRow) && (EndRow >= insertAtRow);

    public ReportRange InsertRows(int insertAtRow, int count) =>
        this with
        {
            StartRow = StartRow >= insertAtRow ? StartRow + count : StartRow,
            EndRow = (EndRow >= insertAtRow) && (EndRow < AddressHelper.MaxRow) ? EndRow + count : EndRow
        };

    public ReportRange? DeleteRows(int startRow, int endRow)
    {
        var count = endRow - startRow + 1;
        var newStartRow = StartRow > endRow ? StartRow - count : Math.Min(StartRow, startRow);
        var newEndRow = EndRow > endRow ? EndRow - count : Math.Min(EndRow, startRow - 1);
        if (EndRow == AddressHelper.MaxRow)
        {
            newEndRow = EndRow;
        }

        return newEndRow < newStartRow ? null : this with { StartRow = newStartRow, EndRow = newEndRow };
    }

    public override string ToString()
    {
        var startAddress = AddressHelper.ToAddress(StartRow, StartColumn);
        var endAddress = AddressHelper.ToAddress(EndRow, EndColumn);
        return startAddress == endAddress ? startAddress : $"{startAddress}:{endAddress}";
    }
}
