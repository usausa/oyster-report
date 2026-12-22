namespace OysterReport.Internal;

using System.Diagnostics.CodeAnalysis;

// ReportWorkbook
// ├── ReportMetadata                 Template name
// ├── ReportMeasurementProfile       Font metrics for column width calculation
// └── ReportSheet[]
//     ├── ReportRow[]                Row height, visibility, and outline level
//     ├── ReportColumn[]             Column width and visibility
//     ├── ReportCell[]
//     │   ├── ReportCellValue       Typed value
//     │   ├── ReportCellStyle
//     │   │   ├── ReportFont
//     │   │   ├── ReportFill
//     │   │   ├── ReportBorders
//     │   │   └── ReportAlignment
//     │   └── ReportMergeInfo?      Merge owner information
//     ├── ReportMergedRange[]        Merged cell ranges
//     ├── ReportImage[]              Embedded images
//     ├── ReportPageSetup            Paper, margins, and centering
//     ├── ReportHeaderFooter         Header/footer text
//     ├── ReportPrintArea?           Print area
//     └── ReportPageBreak[]          Horizontal/vertical page breaks

// ReSharper disable UseWithExpressionToCopyRecord

//--------------------------------------------------------------------------------
// Metadata
//--------------------------------------------------------------------------------

[ExcludeFromCodeCoverage]
internal sealed record ReportMetadata
{
    public string TemplateName { get; init; } = string.Empty;

    public string FileName { get; init; } = string.Empty;

    public ReportMetadata DeepClone() => this with { };
}

//--------------------------------------------------------------------------------
// Measurement profile
//--------------------------------------------------------------------------------

[ExcludeFromCodeCoverage]
internal sealed record ReportMeasurementProfile
{
    public double MaxDigitWidth { get; init; } = 7d;

    public double ColumnWidthAdjustment { get; init; } = 1d;

    public ReportMeasurementProfile DeepClone() => this with { };
}

//--------------------------------------------------------------------------------
// Cell value and style
//
// The records below (ReportCellValue, ReportCellStyle and its nested Font/Fill/
// Borders/Alignment records, ReportMergeInfo) are immutable and intentionally shared
// across cells, sheets, and workbooks: the loader caches one style per style index,
// CloneCore preserves that sharing, and CopyRowContent shares value/style with the
// source row. Keep every property init-only — an in-place mutation would corrupt every
// cell sharing the instance. Replace the whole record (e.g. SetCellText) instead.
//--------------------------------------------------------------------------------

[ExcludeFromCodeCoverage]
internal sealed record ReportCellValue
{
    public CellValueKind Kind { get; init; } = CellValueKind.Blank;

    // [MEMO]: Use the typed source value when adding value-aware formatting or placeholder features.
    public object? RawValue { get; init; }

    public ArgbColor TextColor { get; init; }

    // RawValue is boxed primitive / string / DateTime / TimeSpan — all immutable, so shared reference is safe.
    public ReportCellValue DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportFont
{
    public string Name { get; init; } = "Arial";

    public double Size { get; init; } = 11d;

    public bool Bold { get; init; }

    public bool Italic { get; init; }

    public bool Underline { get; init; }

    public bool Strikeout { get; init; }

    public string ColorHex { get; init; } = "#FF000000";

    public ReportFont DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportFill
{
    public string BackgroundColorHex { get; init; } = "#00000000";

    public ReportFill DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportBorder
{
    public BorderLineStyle Style { get; init; } = BorderLineStyle.None;

    public string ColorHex { get; init; } = "#FF000000";

    public double Width { get; init; } = 0.5d;

    public ReportBorder DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportBorders
{
    public ReportBorder Left { get; init; } = new();

    public ReportBorder Top { get; init; } = new();

    public ReportBorder Right { get; init; } = new();

    public ReportBorder Bottom { get; init; } = new();

    public ReportBorders DeepClone() => this with
    {
        Left = Left.DeepClone(),
        Top = Top.DeepClone(),
        Right = Right.DeepClone(),
        Bottom = Bottom.DeepClone()
    };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportAlignment
{
    public HorizontalAlignment Horizontal { get; init; } = HorizontalAlignment.General;

    public VerticalAlignment Vertical { get; init; } = VerticalAlignment.Top;

    public ReportAlignment DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportCellStyle
{
    public ReportFont Font { get; init; } = new();

    public ReportFill Fill { get; init; } = new();

    public ReportBorders Borders { get; init; } = new();

    public ReportAlignment Alignment { get; init; } = new();

    public bool WrapText { get; init; }

    public ReportCellStyle DeepClone() => this with
    {
        Font = Font.DeepClone(),
        Fill = Fill.DeepClone(),
        Borders = Borders.DeepClone(),
        Alignment = Alignment.DeepClone()
    };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportMergeInfo
{
    // [MEMO] Retained for debugging and for future features that need to identify the owner from a non-owner merged cell.
    public string OwnerCellAddress { get; init; } = string.Empty;

    public ReportRange Range { get; init; }

    public ReportMergeInfo DeepClone() => this with { };
}

//--------------------------------------------------------------------------------
// Page setup
//--------------------------------------------------------------------------------

[ExcludeFromCodeCoverage]
internal sealed record ReportPageBreak
{
    // [MEMO] Not used by the current single-page rendering flow, but kept for future multipage support together with HorizontalPageBreaks / VerticalPageBreaks.
    public int Index { get; init; }

    public ReportPageBreak DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportPrintArea
{
    public ReportRange Range { get; init; }

    public ReportPrintArea DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportHeaderFooter
{
    // [MEMO]: Apply Excel's header/footer margin alignment rules during PDF rendering.
    public bool AlignWithMargins { get; init; } = true;

    public bool DifferentFirst { get; init; }

    public bool DifferentOddEven { get; init; }

    // [MEMO]: Apply Excel's header/footer scaling rule during PDF rendering.
    public bool ScaleWithDocument { get; init; } = true;

    public string? OddHeader { get; init; }

    public string? OddFooter { get; init; }

    public string? EvenHeader { get; init; }

    public string? EvenFooter { get; init; }

    public string? FirstHeader { get; init; }

    public string? FirstFooter { get; init; }

    public ReportHeaderFooter DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportPageSetup
{
    public PaperSize PaperSize { get; init; } = PaperSize.A4Paper;

    public PageOrientation Orientation { get; init; } = PageOrientation.Default;

    public ReportThickness Margins { get; init; } = new() { Left = 36d, Top = 36d, Right = 36d, Bottom = 36d };

    public double HeaderMarginPoint { get; init; } = 18d;

    public double FooterMarginPoint { get; init; } = 18d;

    // [MEMO]: Apply Excel print scaling when multipage fit/scaling support is implemented.
    public int ScalePercent { get; init; } = 100;

    // [MEMO]: Apply Excel fit-to-page width scaling when multipage fit/scaling support is implemented.
    public int? FitToPagesWide { get; init; }

    // [MEMO]: Apply Excel fit-to-page height scaling when multipage fit/scaling support is implemented.
    public int? FitToPagesTall { get; init; }

    public bool CenterHorizontally { get; init; }

    public bool CenterVertically { get; init; }

    // Page number of the first page (null for Auto); applied to the first sheet of a document only
    public int? FirstPageNumber { get; init; }

    public ReportPageSetup DeepClone() => this with { };
}

//--------------------------------------------------------------------------------
// Sheet structure
//--------------------------------------------------------------------------------

[ExcludeFromCodeCoverage]
internal sealed class ReportRow
{
    public int Index { get; set; }

    public double HeightPoint { get; set; }

    public double TopPoint { get; set; }

    public bool IsHidden { get; init; }

    public int OutlineLevel { get; init; }
}

[ExcludeFromCodeCoverage]
internal sealed class ReportColumn
{
    public int Index { get; set; }

    public double WidthPoint { get; init; }

    public double LeftPoint { get; set; }

    public bool IsHidden { get; init; }

    public int OutlineLevel { get; init; }

    public double OriginalExcelWidth { get; init; }
}

[ExcludeFromCodeCoverage]
internal sealed class ReportMergedRange
{
    public ReportRange Range { get; set; }

    public string OwnerCellAddress => AddressHelper.ToAddress(Range.StartRow, Range.StartColumn);
}

[ExcludeFromCodeCoverage]
internal sealed class ReportTable
{
    public ReportRange Range { get; set; }

    public bool ShowRowStripes { get; init; }

    public bool ShowHeader { get; init; }

    public bool ShowTotals { get; init; }

    public string StripeColorHex { get; init; } = string.Empty;

    public ReportTable DeepClone() => new()
    {
        Range = Range,
        ShowRowStripes = ShowRowStripes,
        ShowHeader = ShowHeader,
        ShowTotals = ShowTotals,
        StripeColorHex = StripeColorHex
    };
}

[ExcludeFromCodeCoverage]
internal sealed class ReportImage
{
    public string Name { get; init; } = string.Empty;

    public string FromCellAddress { get; set; } = string.Empty;

    public string? ToCellAddress { get; set; }

    public ReportOffset Offset { get; init; }

    public double WidthPoint { get; init; }

    public double HeightPoint { get; init; }

    public bool InCell { get; init; }

    public ReportImageFit Fit { get; set; } = ReportImageFit.Fill;

    public ReadOnlyMemory<byte> ImageBytes { get; set; }
}

[ExcludeFromCodeCoverage]
internal sealed class ReportCell
{
    public int Row { get; set; }

    public int Column { get; set; }

    public string Address => AddressHelper.ToAddress(Row, Column);

    public ReportCellValue Value { get; set; } = new();

    public string DisplayText { get; set; } = string.Empty;

    public ReportCellStyle Style { get; set; } = new();

    public ReportMergeInfo? Merge { get; set; }
}

[ExcludeFromCodeCoverage]
internal sealed class ReportSheet
{
    private readonly List<ReportRow> rows = [];
    private readonly List<ReportColumn> columns = [];
    private readonly List<ReportCell> cells = [];

    private readonly Dictionary<(int Row, int Column), ReportCell> cellIndex = [];
    private readonly Dictionary<int, ReportRow> rowIndex = [];
    private readonly List<ReportMergedRange> mergedRanges = [];
    private readonly List<ReportTable> tables = [];
    private readonly List<ReportImage> images = [];
    private readonly List<ReportPageBreak> horizontalPageBreaks = [];
    private readonly List<ReportPageBreak> verticalPageBreaks = [];

    private bool layoutDirty;
    private bool rowIndexDirty;

    public string Name { get; set; } = string.Empty;

    public ReportRange UsedRange { get; set; } = new() { StartRow = 1, StartColumn = 1, EndRow = 1, EndColumn = 1 };

    public IReadOnlyList<ReportRow> Rows
    {
        get
        {
            EnsureLayout();
            return rows;
        }
    }

    public IReadOnlyList<ReportColumn> Columns
    {
        get
        {
            EnsureLayout();
            return columns;
        }
    }

    public IReadOnlyList<ReportCell> Cells
    {
        get
        {
            EnsureLayout();
            return cells;
        }
    }

    public IReadOnlyList<ReportCell> CellsInStorageOrder => cells;

    public IReadOnlyList<ReportMergedRange> MergedRanges => mergedRanges;

    public IReadOnlyList<ReportTable> Tables => tables;

    public IReadOnlyList<ReportImage> Images => images;

    public ReportPageSetup PageSetup { get; set; } = new();

    public ReportHeaderFooter HeaderFooter { get; set; } = new();

    public ReportPrintArea? PrintArea { get; set; }

    public IReadOnlyList<ReportPageBreak> HorizontalPageBreaks => horizontalPageBreaks;

    public IReadOnlyList<ReportPageBreak> VerticalPageBreaks => verticalPageBreaks;

    public bool ShowGridLines { get; set; }

    public bool IsCellOrderSorted
    {
        get
        {
            EnsureLayout();
            return !field;
        }

        private set => field = !value;
    }

    public double DefaultRowHeightPoint { get; set; } = 15d;

    public void AddRowDefinition(ReportRow row)
    {
        rows.Add(row);
        if (!rowIndexDirty)
        {
            rowIndex.TryAdd(row.Index, row);
        }
    }

    public void AddColumnDefinition(ReportColumn column) => columns.Add(column);

    public void AddCell(ReportCell cell)
    {
        EnsureLayout();
        cells.Add(cell);
        if ((cells.Count > 1) && IsCellOrderSorted)
        {
            var last = cells[^2];
            IsCellOrderSorted = (cell.Row > last.Row) || ((cell.Row == last.Row) && (cell.Column > last.Column));
        }

        cellIndex.TryAdd((cell.Row, cell.Column), cell);
    }

    public void AddMergedRange(ReportMergedRange range) => mergedRanges.Add(range);

    public void AddTable(ReportTable table) => tables.Add(table);

    public void AddImage(ReportImage image) => images.Add(image);

    public int RemoveImages(Predicate<ReportImage> match) => images.RemoveAll(match);

    public void AddHorizontalPageBreak(ReportPageBreak pageBreak) => horizontalPageBreaks.Add(pageBreak);

    public void AddVerticalPageBreak(ReportPageBreak pageBreak) => verticalPageBreaks.Add(pageBreak);

    public void RecalculateLayout()
    {
        rows.Sort(static (a, b) => a.Index.CompareTo(b.Index));
        columns.Sort(static (a, b) => a.Index.CompareTo(b.Index));
        cells.Sort(static (a, b) =>
        {
            var r = a.Row.CompareTo(b.Row);
            return r != 0 ? r : a.Column.CompareTo(b.Column);
        });

        var top = 0d;
        var previousIndex = 0;
        foreach (var row in rows)
        {
            if (row.Index > previousIndex + 1)
            {
                top += (row.Index - previousIndex - 1) * DefaultRowHeightPoint;
            }

            row.TopPoint = top;
            top += row.HeightPoint;
            previousIndex = row.Index;
        }

        var left = 0d;
        foreach (var column in columns)
        {
            column.LeftPoint = left;
            left += column.WidthPoint;
        }

        cellIndex.Clear();
        foreach (var cell in cells)
        {
            cellIndex.TryAdd((cell.Row, cell.Column), cell);
        }

        rowIndex.Clear();
        foreach (var row in rows)
        {
            rowIndex.TryAdd(row.Index, row);
        }

        layoutDirty = false;
        rowIndexDirty = false;
        IsCellOrderSorted = true;
    }

    private void InvalidateLayout()
    {
        layoutDirty = true;
        rowIndexDirty = true;
    }

    private void EnsureLayout()
    {
        if (layoutDirty)
        {
            RecalculateLayout();
        }
    }

    private void EnsureRowIndex()
    {
        if (!rowIndexDirty)
        {
            return;
        }

        rowIndex.Clear();
        foreach (var row in rows)
        {
            rowIndex.TryAdd(row.Index, row);
        }

        rowIndexDirty = false;
    }

    //--------------------------------------------------------------------------------
    // Mutation APIs for templates
    //--------------------------------------------------------------------------------

    public ReportRow? GetRowDefinition(int row)
    {
        EnsureRowIndex();
        return rowIndex.GetValueOrDefault(row);
    }

    public void EnsureRowDefinition(int row)
    {
        if (GetRowDefinition(row) is null)
        {
            AddRowDefinition(new ReportRow
            {
                Index = row,
                HeightPoint = DefaultRowHeightPoint
            });
        }
    }

    public ReportCell? FindCell(int row, int column)
    {
        EnsureLayout();
        return cellIndex.GetValueOrDefault((row, column));
    }

    // Inserts `count` blank rows at `insertAtRow`, shifting existing rows/cells/merges/images/breaks down.
    public void InsertEmptyRowsAt(int insertAtRow, int count)
    {
        if (count <= 0)
        {
            return;
        }

        foreach (var row in rows)
        {
            if (row.Index >= insertAtRow)
            {
                row.Index += count;
            }
        }

        for (var i = 0; i < count; i++)
        {
            rows.Add(new ReportRow
            {
                Index = insertAtRow + i,
                HeightPoint = DefaultRowHeightPoint
            });
        }

        foreach (var cell in cells)
        {
            if (cell.Row >= insertAtRow)
            {
                cell.Row += count;
                if (cell.Merge is not null)
                {
                    var mr = cell.Merge.Range;
                    cell.Merge = new ReportMergeInfo
                    {
                        OwnerCellAddress = AddressHelper.ToAddress(mr.StartRow + count, mr.StartColumn),
                        Range = new ReportRange
                        {
                            StartRow = mr.StartRow + count,
                            StartColumn = mr.StartColumn,
                            EndRow = mr.EndRow + count,
                            EndColumn = mr.EndColumn
                        }
                    };
                }
            }
            else if ((cell.Merge is not null) && (cell.Merge.Range.EndRow >= insertAtRow))
            {
                var mr = cell.Merge.Range;
                cell.Merge = new ReportMergeInfo
                {
                    OwnerCellAddress = cell.Merge.OwnerCellAddress,
                    Range = new ReportRange
                    {
                        StartRow = mr.StartRow,
                        StartColumn = mr.StartColumn,
                        EndRow = mr.EndRow + count,
                        EndColumn = mr.EndColumn
                    }
                };
            }
        }

        foreach (var mr in mergedRanges)
        {
            var r = mr.Range;
            if (r.StartRow >= insertAtRow)
            {
                mr.Range = new ReportRange
                {
                    StartRow = r.StartRow + count,
                    StartColumn = r.StartColumn,
                    EndRow = r.EndRow + count,
                    EndColumn = r.EndColumn
                };
            }
            else if (r.EndRow >= insertAtRow)
            {
                mr.Range = new ReportRange
                {
                    StartRow = r.StartRow,
                    StartColumn = r.StartColumn,
                    EndRow = r.EndRow + count,
                    EndColumn = r.EndColumn
                };
            }
        }

        foreach (var table in tables)
        {
            var r = table.Range;
            if (r.StartRow >= insertAtRow)
            {
                table.Range = new ReportRange
                {
                    StartRow = r.StartRow + count,
                    StartColumn = r.StartColumn,
                    EndRow = r.EndRow + count,
                    EndColumn = r.EndColumn
                };
            }
            else if (r.EndRow >= insertAtRow)
            {
                table.Range = new ReportRange
                {
                    StartRow = r.StartRow,
                    StartColumn = r.StartColumn,
                    EndRow = r.EndRow + count,
                    EndColumn = r.EndColumn
                };
            }
        }

        ShiftImageRows(insertAtRow, count);

        for (var i = 0; i < horizontalPageBreaks.Count; i++)
        {
            if (horizontalPageBreaks[i].Index >= insertAtRow)
            {
                horizontalPageBreaks[i] = new ReportPageBreak { Index = horizontalPageBreaks[i].Index + count };
            }
        }

        if (PrintArea is not null)
        {
            var pa = PrintArea.Range;
            if (pa.StartRow >= insertAtRow)
            {
                PrintArea = new ReportPrintArea
                {
                    Range = new ReportRange
                    {
                        StartRow = pa.StartRow + count,
                        StartColumn = pa.StartColumn,
                        EndRow = pa.EndRow + count,
                        EndColumn = pa.EndColumn
                    }
                };
            }
            else if (pa.EndRow + 1 >= insertAtRow)
            {
                PrintArea = new ReportPrintArea
                {
                    Range = new ReportRange
                    {
                        StartRow = pa.StartRow,
                        StartColumn = pa.StartColumn,
                        EndRow = pa.EndRow + count,
                        EndColumn = pa.EndColumn
                    }
                };
            }
        }

        if (UsedRange.EndRow + 1 >= insertAtRow)
        {
            var u = UsedRange;
            UsedRange = new ReportRange
            {
                StartRow = u.StartRow >= insertAtRow ? u.StartRow + count : u.StartRow,
                StartColumn = u.StartColumn,
                EndRow = u.EndRow + count,
                EndColumn = u.EndColumn
            };
        }

        InvalidateLayout();
    }

    // Deletes rows in [startRow, endRow] (inclusive) and shifts everything below up.
    public void DeleteRows(int startRow, int endRow)
    {
        if (endRow < startRow)
        {
            return;
        }

        var count = endRow - startRow + 1;

        rows.RemoveAll(r => (r.Index >= startRow) && (r.Index <= endRow));
        foreach (var row in rows)
        {
            if (row.Index > endRow)
            {
                row.Index -= count;
            }
        }

        cells.RemoveAll(c => (c.Row >= startRow) && (c.Row <= endRow));
        foreach (var cell in cells)
        {
            if (cell.Row > endRow)
            {
                cell.Row -= count;
                if (cell.Merge is not null)
                {
                    var mr = cell.Merge.Range;
                    cell.Merge = new ReportMergeInfo
                    {
                        OwnerCellAddress = AddressHelper.ToAddress(Math.Max(1, mr.StartRow - count), mr.StartColumn),
                        Range = new ReportRange
                        {
                            StartRow = Math.Max(1, mr.StartRow - count),
                            StartColumn = mr.StartColumn,
                            EndRow = mr.EndRow - count,
                            EndColumn = mr.EndColumn
                        }
                    };
                }
            }
        }

        for (var i = mergedRanges.Count - 1; i >= 0; i--)
        {
            var mr = mergedRanges[i].Range;

            if (mr.EndRow < startRow)
            {
                continue;
            }

            if (mr.StartRow > endRow)
            {
                mergedRanges[i].Range = new ReportRange
                {
                    StartRow = mr.StartRow - count,
                    StartColumn = mr.StartColumn,
                    EndRow = mr.EndRow - count,
                    EndColumn = mr.EndColumn
                };
            }
            else if ((mr.StartRow >= startRow) && (mr.EndRow <= endRow))
            {
                mergedRanges.RemoveAt(i);
            }
            else
            {
                var overlap = Math.Min(mr.EndRow, endRow) - Math.Max(mr.StartRow, startRow) + 1;
                var newStartRow = mr.StartRow < startRow ? mr.StartRow : startRow;
                var newEndRow = mr.EndRow - overlap;
                if (newEndRow < newStartRow)
                {
                    mergedRanges.RemoveAt(i);
                }
                else
                {
                    mergedRanges[i].Range = new ReportRange
                    {
                        StartRow = newStartRow,
                        StartColumn = mr.StartColumn,
                        EndRow = newEndRow,
                        EndColumn = mr.EndColumn
                    };
                }
            }
        }

        for (var i = tables.Count - 1; i >= 0; i--)
        {
            var tr = tables[i].Range;

            if (tr.EndRow < startRow)
            {
                continue;
            }

            if (tr.StartRow > endRow)
            {
                tables[i].Range = new ReportRange
                {
                    StartRow = tr.StartRow - count,
                    StartColumn = tr.StartColumn,
                    EndRow = tr.EndRow - count,
                    EndColumn = tr.EndColumn
                };
            }
            else if ((tr.StartRow >= startRow) && (tr.EndRow <= endRow))
            {
                tables.RemoveAt(i);
            }
            else
            {
                var overlap = Math.Min(tr.EndRow, endRow) - Math.Max(tr.StartRow, startRow) + 1;
                var newStartRow = tr.StartRow < startRow ? tr.StartRow : startRow;
                var newEndRow = tr.EndRow - overlap;
                if (newEndRow < newStartRow)
                {
                    tables.RemoveAt(i);
                }
                else
                {
                    tables[i].Range = new ReportRange
                    {
                        StartRow = newStartRow,
                        StartColumn = tr.StartColumn,
                        EndRow = newEndRow,
                        EndColumn = tr.EndColumn
                    };
                }
            }
        }

        for (var i = images.Count - 1; i >= 0; i--)
        {
            var img = images[i];
            var fromRow = TryParseRow(img.FromCellAddress);
            if (fromRow is null)
            {
                continue;
            }

            if ((fromRow.Value >= startRow) && (fromRow.Value <= endRow))
            {
                images.RemoveAt(i);
                continue;
            }

            if (fromRow.Value > endRow)
            {
                img.FromCellAddress = ReplaceRow(img.FromCellAddress, fromRow.Value - count);
            }

            if ((img.ToCellAddress is { } toAddress) && (TryParseRow(toAddress) is { } toRow) && (toRow >= startRow))
            {
                img.ToCellAddress = ReplaceRow(toAddress, toRow > endRow ? toRow - count : startRow - 1);
            }
        }

        for (var i = horizontalPageBreaks.Count - 1; i >= 0; i--)
        {
            var idx = horizontalPageBreaks[i].Index;
            if ((idx >= startRow) && (idx <= endRow))
            {
                horizontalPageBreaks.RemoveAt(i);
            }
            else if (idx > endRow)
            {
                horizontalPageBreaks[i] = new ReportPageBreak { Index = idx - count };
            }
        }

        if (PrintArea is not null)
        {
            var pa = PrintArea.Range;
            if (pa.StartRow > endRow)
            {
                PrintArea = new ReportPrintArea
                {
                    Range = new ReportRange
                    {
                        StartRow = pa.StartRow - count,
                        StartColumn = pa.StartColumn,
                        EndRow = pa.EndRow - count,
                        EndColumn = pa.EndColumn
                    }
                };
            }
            else if (pa.EndRow >= startRow)
            {
                var newStartRow = Math.Min(pa.StartRow, startRow);
                PrintArea = new ReportPrintArea
                {
                    Range = new ReportRange
                    {
                        StartRow = newStartRow,
                        StartColumn = pa.StartColumn,
                        EndRow = Math.Max(newStartRow, pa.EndRow > endRow ? pa.EndRow - count : startRow - 1),
                        EndColumn = pa.EndColumn
                    }
                };
            }
        }

        var u = UsedRange;
        if (u.StartRow > endRow)
        {
            UsedRange = new ReportRange
            {
                StartRow = u.StartRow - count,
                StartColumn = u.StartColumn,
                EndRow = u.EndRow - count,
                EndColumn = u.EndColumn
            };
        }
        else if (u.EndRow >= startRow)
        {
            var newStartRow = Math.Min(u.StartRow, startRow);
            UsedRange = new ReportRange
            {
                StartRow = newStartRow,
                StartColumn = u.StartColumn,
                EndRow = Math.Max(newStartRow, u.EndRow > endRow ? u.EndRow - count : startRow - 1),
                EndColumn = u.EndColumn
            };
        }

        InvalidateLayout();
    }

    // Copies the contents (cells, row height, and single-row merges) of sourceRow into destinationRow.
    public void CopyRowContent(int sourceRow, int destinationRow)
    {
        if (sourceRow == destinationRow)
        {
            return;
        }

        cells.RemoveAll(c => c.Row == destinationRow);
        mergedRanges.RemoveAll(mr => (mr.Range.StartRow == destinationRow) && (mr.Range.EndRow == destinationRow));

        var source = GetRowDefinition(sourceRow);
        var destination = GetRowDefinition(destinationRow);
        if ((source is not null) && (destination is not null))
        {
            destination.HeightPoint = source.HeightPoint;
        }

        foreach (var cell in cells.Where(c => c.Row == sourceRow).ToList())
        {
            var translatedMerge = TranslateMergeForRowCopy(cell.Merge, destinationRow);
            cells.Add(new ReportCell
            {
                Row = destinationRow,
                Column = cell.Column,
                Value = cell.Value,
                DisplayText = cell.DisplayText,
                Style = cell.Style,
                Merge = translatedMerge
            });

            if ((translatedMerge is { } moved) &&
                (moved.Range.StartRow == moved.Range.EndRow) &&
                (cell.Column == moved.Range.StartColumn))
            {
                mergedRanges.Add(new ReportMergedRange { Range = moved.Range });
            }
        }

        InvalidateLayout();
    }

    private static ReportMergeInfo? TranslateMergeForRowCopy(ReportMergeInfo? merge, int destinationRow)
    {
        if (merge is null)
        {
            return null;
        }

        var range = merge.Range;
        if (range.StartRow == range.EndRow)
        {
            return new ReportMergeInfo
            {
                OwnerCellAddress = AddressHelper.ToAddress(destinationRow, range.StartColumn),
                Range = new ReportRange
                {
                    StartRow = destinationRow,
                    StartColumn = range.StartColumn,
                    EndRow = destinationRow,
                    EndColumn = range.EndColumn
                }
            };
        }

        return range.Contains(destinationRow, range.StartColumn) ? merge.DeepClone() : null;
    }

    public ReportSheet Clone(string newName) => CloneCore(newName);

    public ReportSheet DeepClone() => CloneCore(Name);

    private ReportSheet CloneCore(string targetName)
    {
        EnsureLayout();
        var copy = new ReportSheet
        {
            Name = targetName,
            UsedRange = UsedRange,
            PageSetup = PageSetup.DeepClone(),
            HeaderFooter = HeaderFooter.DeepClone(),
            PrintArea = PrintArea?.DeepClone(),
            ShowGridLines = ShowGridLines,
            DefaultRowHeightPoint = DefaultRowHeightPoint
        };

        foreach (var row in rows)
        {
            copy.AddRowDefinition(new ReportRow
            {
                Index = row.Index,
                HeightPoint = row.HeightPoint,
                IsHidden = row.IsHidden,
                OutlineLevel = row.OutlineLevel
            });
        }

        foreach (var col in columns)
        {
            copy.AddColumnDefinition(new ReportColumn
            {
                Index = col.Index,
                WidthPoint = col.WidthPoint,
                IsHidden = col.IsHidden,
                OutlineLevel = col.OutlineLevel,
                OriginalExcelWidth = col.OriginalExcelWidth
            });
        }

        foreach (var mr in mergedRanges)
        {
            copy.AddMergedRange(new ReportMergedRange { Range = mr.Range });
        }

        foreach (var table in tables)
        {
            copy.AddTable(table.DeepClone());
        }

        // Instances shared between cells (styles, blank values, merge infos) stay shared in the copy
        var valueMap = new Dictionary<ReportCellValue, ReportCellValue>(ReferenceEqualityComparer.Instance);
        var styleMap = new Dictionary<ReportCellStyle, ReportCellStyle>(ReferenceEqualityComparer.Instance);
        var mergeMap = new Dictionary<ReportMergeInfo, ReportMergeInfo>(ReferenceEqualityComparer.Instance);
        foreach (var cell in cells)
        {
            copy.AddCell(new ReportCell
            {
                Row = cell.Row,
                Column = cell.Column,
                Value = GetOrClone(valueMap, cell.Value, static x => x.DeepClone()),
                DisplayText = cell.DisplayText,
                Style = GetOrClone(styleMap, cell.Style, static x => x.DeepClone()),
                Merge = cell.Merge is null ? null : GetOrClone(mergeMap, cell.Merge, static x => x.DeepClone())
            });
        }

        foreach (var img in images)
        {
            copy.AddImage(new ReportImage
            {
                Name = img.Name,
                FromCellAddress = img.FromCellAddress,
                ToCellAddress = img.ToCellAddress,
                Offset = img.Offset,
                WidthPoint = img.WidthPoint,
                HeightPoint = img.HeightPoint,
                InCell = img.InCell,
                Fit = img.Fit,
                ImageBytes = img.ImageBytes
            });
        }

        foreach (var pb in horizontalPageBreaks)
        {
            copy.AddHorizontalPageBreak(pb.DeepClone());
        }

        foreach (var pb in verticalPageBreaks)
        {
            copy.AddVerticalPageBreak(pb.DeepClone());
        }

        copy.RecalculateLayout();
        return copy;
    }

    private static T GetOrClone<T>(Dictionary<T, T> map, T source, Func<T, T> clone)
        where T : class
    {
        if (!map.TryGetValue(source, out var copy))
        {
            copy = clone(source);
            map[source] = copy;
        }

        return copy;
    }

    private void ShiftImageRows(int insertAtRow, int count)
    {
        foreach (var img in images)
        {
            var fromRow = TryParseRow(img.FromCellAddress);
            if (fromRow >= insertAtRow)
            {
                img.FromCellAddress = ReplaceRow(img.FromCellAddress, fromRow.Value + count);
            }

            if (img.ToCellAddress is not null)
            {
                var toRow = TryParseRow(img.ToCellAddress);
                if (toRow >= insertAtRow)
                {
                    img.ToCellAddress = ReplaceRow(img.ToCellAddress, toRow.Value + count);
                }
            }
        }
    }

    private static int? TryParseRow(string address)
    {
        if (String.IsNullOrEmpty(address))
        {
            return null;
        }

        try
        {
            AddressHelper.ParseAddress(address, out var row, out _);
            return row;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    private static string ReplaceRow(string address, int newRow)
    {
        AddressHelper.ParseAddress(address, out _, out var col);
        return AddressHelper.ToAddress(newRow, col);
    }
}

[ExcludeFromCodeCoverage]
internal sealed class ReportWorkbook
{
    private readonly List<ReportSheet> sheets = [];

    public IReadOnlyList<ReportSheet> Sheets => sheets;

    public ReportMetadata Metadata { get; init; } = new();

    public ReportMeasurementProfile MeasurementProfile { get; init; } = new();

    public void AddSheet(ReportSheet sheet) => sheets.Add(sheet);

    public bool RemoveSheet(ReportSheet sheet) => sheets.Remove(sheet);

    public ReportSheet? FindSheet(string name)
    {
        foreach (var sheet in sheets)
        {
            if (String.Equals(sheet.Name, name, StringComparison.Ordinal))
            {
                return sheet;
            }
        }
        return null;
    }

    public ReportWorkbook DeepClone()
    {
        var copy = new ReportWorkbook
        {
            Metadata = Metadata.DeepClone(),
            MeasurementProfile = MeasurementProfile.DeepClone()
        };

        foreach (var sheet in sheets)
        {
            copy.AddSheet(sheet.DeepClone());
        }

        return copy;
    }
}
// ReSharper restore UseWithExpressionToCopyRecord
