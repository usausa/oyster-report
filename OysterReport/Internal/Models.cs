namespace OysterReport.Internal;

using System.Diagnostics.CodeAnalysis;
using System.Runtime.InteropServices;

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
//     ├── ReportDrawing[]            Drawings that are not rendered
//     ├── ReportPageSetup            Paper, margins, scaling, and centering
//     ├── ReportHeaderFooter         Header/footer text
//     ├── ReportPrintArea[]          Print areas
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

    public double PrintMaxDigitWidth { get; init; } = 43.75d;

    public double RowHeight { get; init; } = 15d;

    public double PrintRowHeight { get; init; } = 125d;

    public int Low { get; init; }

    public double LowRatio { get; init; } = PrintUnits.DotsPerPixel;

    public double PrintSpaceWidth { get; init; } = 20d;

    public double ColumnWidthAdjustment { get; init; } = 1d;

    public ReportMeasurementProfile DeepClone() => this with { };
}

//--------------------------------------------------------------------------------
// Cell value and style
//
// The records below (ReportCellValue, ReportCellStyle and its nested Font/Fill/
// Borders/Alignment records, ReportMergeInfo) are immutable and intentionally shared
// across cells, sheets, and workbooks: the loader caches one style per style index,
// CloneCore preserves that sharing, and InsertCopiedRowsAt shares value/style with the
// source row. Keep every property init-only — an in-place mutation would corrupt every
// cell sharing the instance. Replace the whole record (e.g. SetCellText) instead.
//--------------------------------------------------------------------------------

[ExcludeFromCodeCoverage]
internal sealed record ReportCellValue
{
    public static ReportCellValue Blank { get; } = new();

    public CellValueKind Kind { get; init; } = CellValueKind.Blank;

    // [MEMO]: Use the typed source value when adding value-aware formatting or placeholder features.
    public object? RawValue { get; init; }

    public ArgbColor TextColor { get; init; }

    public string? LayoutText { get; init; }

    public bool IsAssigned { get; init; }

    public bool IsRichText { get; init; }

    public bool IsDrawnOnly { get; init; }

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

    public UnderlineStyle Underline { get; init; }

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

    public int Indent { get; init; }

    public TextDirection Direction { get; init; }

    public bool ShrinkToFit { get; init; }

    public bool JustifiesLastLine { get; init; }

    public ReportAlignment DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportCellStyle
{
    public static ReportCellStyle Default { get; } = new();

    public ReportFont Font { get; init; } = new();

    public ReportFont? RunFont { get; init; }

    public ReportFill Fill { get; init; } = new();

    public ReportBorders Borders { get; init; } = new();

    public ReportAlignment Alignment { get; init; } = new();

    public bool WrapText { get; init; }

    public bool IsTextFormat { get; init; }

    public bool HasVisibleFormat =>
        !Fill.BackgroundColorHex.StartsWith("#00", StringComparison.Ordinal) ||
        (Borders.Left.Style != BorderLineStyle.None) ||
        (Borders.Top.Style != BorderLineStyle.None) ||
        (Borders.Right.Style != BorderLineStyle.None) ||
        (Borders.Bottom.Style != BorderLineStyle.None);

    public ReportCellStyle WithoutTopBorder() => this with { Borders = Borders with { Top = new ReportBorder() } };

    public ReportCellStyle WithoutRunFont() => RunFont is null ? this : this with { RunFont = null };

    public ReportCellStyle DeepClone() => this with
    {
        Font = Font.DeepClone(),
        RunFont = RunFont?.DeepClone(),
        Fill = Fill.DeepClone(),
        Borders = Borders.DeepClone(),
        Alignment = Alignment.DeepClone()
    };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportMergeInfo
{
    // [MEMO] Retained for debugging and for future features that need to identify the owner from a non-owner merged cell.
    public string OwnerCellAddress => AddressHelper.ToAddress(Range.StartRow, Range.StartColumn);

    public ReportRange Range { get; init; }

    public ReportMergeInfo DeepClone() => this with { };
}

//--------------------------------------------------------------------------------
// Page setup
//--------------------------------------------------------------------------------

[ExcludeFromCodeCoverage]
internal sealed record ReportPageBreak
{
    public int Index { get; init; }

    public ReportPageBreak DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportPrintArea
{
    public ReportRange Range { get; set; }

    public ReportPrintArea DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportUnsupportedSetting
{
    public string Name { get; init; } = string.Empty;

    public string Message { get; init; } = string.Empty;
}

[ExcludeFromCodeCoverage]
internal sealed record ReportHeaderFooter
{
    private static readonly ReportFont DefaultFont = new();

    // [MEMO]: Apply Excel's header/footer margin alignment rules during PDF rendering.
    public bool AlignWithMargins { get; init; } = true;

    public bool DifferentFirst { get; init; }

    public bool DifferentOddEven { get; init; }

    public bool ScaleWithDocument { get; init; } = true;

    public string? OddHeader { get; init; }

    public string? OddFooter { get; init; }

    public string? EvenHeader { get; init; }

    public string? EvenFooter { get; init; }

    public string? FirstHeader { get; init; }

    public string? FirstFooter { get; init; }

    public ReportFont Font { get; init; } = DefaultFont;

    public string? BodyFontName { get; init; }

    public string? HeadingFontName { get; init; }

    public IReadOnlyList<ArgbColor> ThemeColors { get; init; } = [];

    public bool HasText => (OddHeader ?? OddFooter ?? EvenHeader ?? EvenFooter ?? FirstHeader ?? FirstFooter) is not null;

    public ReportHeaderFooter DeepClone() => this with { };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportPageSetup
{
    public PaperSize PaperSize { get; init; } = PaperSize.Default;

    public PageOrientation Orientation { get; init; } = PageOrientation.Default;

    public ReportThickness Margins { get; init; } = new() { Left = 50.4d, Top = 54d, Right = 50.4d, Bottom = 54d };

    public double HeaderMarginPoint { get; init; } = 21.6d;

    public double FooterMarginPoint { get; init; } = 21.6d;

    public int ScalePercent { get; init; } = 100;

    public bool FitToPage { get; init; }

    public int? FitToPagesWide { get; init; } = 1;

    public int? FitToPagesTall { get; init; } = 1;

    public bool PrintsOverThenDown { get; init; }

    public bool CenterHorizontally { get; init; }

    public bool CenterVertically { get; init; }

    // Page number of the first page (null for Auto)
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

    public bool IsHidden { get; init; }

    public int OutlineLevel { get; init; }

    public ReportCellStyle? Style { get; set; }
}

[ExcludeFromCodeCoverage]
internal sealed class ReportColumn
{
    public int Index { get; set; }

    public double WidthPoint { get; init; }

    public bool IsHidden { get; init; }

    public int OutlineLevel { get; init; }

    public double OriginalExcelWidth { get; init; }
}

[ExcludeFromCodeCoverage]
internal sealed record ReportColumnBand
{
    public int StartColumn { get; init; }

    public int EndColumn { get; init; }

    public double WidthPoint { get; init; }

    public bool IsHidden { get; init; }

    public int OutlineLevel { get; init; }

    public double OriginalExcelWidth { get; init; }

    public ReportCellStyle Style { get; init; } = new();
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
internal record ReportDrawing
{
    public string Name { get; init; } = string.Empty;

    public ReportDrawingPlacement Placement { get; init; }

    public string FromCellAddress { get; set; } = string.Empty;

    public string? ToCellAddress { get; set; }

    public ReportOffset Offset { get; set; }

    public ReportOffset ToOffset { get; set; }

    public double WidthPoint { get; set; }

    public double HeightPoint { get; set; }

    public ReportRect Part { get; init; } = new() { Width = 1d, Height = 1d };
}

[ExcludeFromCodeCoverage]
internal sealed record ReportImage : ReportDrawing
{
    public bool InCell { get; init; }

    public ReportImageFit Fit { get; set; } = ReportImageFit.Fill;

    public ReadOnlyMemory<byte> ImageBytes { get; set; }

    public ReportImage()
    {
    }

    public ReportImage(ReportDrawing drawing)
        : base(drawing)
    {
    }
}

[ExcludeFromCodeCoverage]
internal sealed class ReportCell
{
    public int Row { get; set; }

    public int Column { get; set; }

    public string Address => AddressHelper.ToAddress(Row, Column);

    public ReportCellValue Value { get; set; } = ReportCellValue.Blank;

    public string DisplayText { get; set; } = string.Empty;

    public ReportCellStyle Style { get; set; } = ReportCellStyle.Default;

    public ReportMergeInfo? Merge { get; set; }

    public bool HasText => (DisplayText.Length > 0) || (Value.LayoutText is not null);

    public bool HasContent => (Value.Kind != CellValueKind.Blank) || (Merge is not null) || (Style.HasVisibleFormat && !Value.IsDrawnOnly);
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
    private readonly List<ReportDrawing> unsupportedDrawings = [];
    private readonly List<ReportPrintArea> printAreas = [];
    private readonly List<ReportPageBreak> horizontalPageBreaks = [];
    private readonly List<ReportPageBreak> verticalPageBreaks = [];

    private bool layoutDirty;
    private bool rowIndexDirty;

    public string Name { get; set; } = string.Empty;

    public int TemplateIndex { get; set; }

    public bool IsHidden { get; set; }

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

    public IReadOnlyList<ReportDrawing> UnsupportedDrawings => unsupportedDrawings;

    public ReportPageSetup PageSetup { get; set; } = new();

    public ReportHeaderFooter HeaderFooter { get; set; } = new();

    public IReadOnlyList<ReportPrintArea> PrintAreas => printAreas;

    public ReportRange? TitleRows { get; set; }

    public ReportRange? TitleColumns { get; set; }

    public IReadOnlyList<ReportUnsupportedSetting> UnsupportedSettings { get; set; } = [];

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

    public IReadOnlyList<ReportColumnBand> ColumnBands { get; set; } = [];

    public ReportCellStyle DefaultCellStyle { get; set; } = new();

    public double DefaultColumnWidthPoint { get; set; } = 48d;

    public double DefaultRowHeightPoint { get; set; } = 15d;

    public bool HidesUndefinedRows { get; set; }

    public double UndefinedRowHeightPoint => HidesUndefinedRows ? 0d : DefaultRowHeightPoint;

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

    public void AddUnsupportedDrawing(ReportDrawing drawing) => unsupportedDrawings.Add(drawing);

    public void AddPrintArea(ReportPrintArea printArea) => printAreas.Add(printArea);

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
                HeightPoint = DefaultRowHeightPoint,
                IsHidden = HidesUndefinedRows
            });
        }
    }

    public void EnsureColumnDefinition(int column)
    {
        for (var index = columns.Count + 1; index <= column; index++)
        {
            columns.Add(CreateColumn(index));
        }
    }

    private ReportColumn CreateColumn(int index) =>
        FindColumnBand(index) is { } band
            ? new ReportColumn
            {
                Index = index,
                WidthPoint = band.WidthPoint,
                IsHidden = band.IsHidden,
                OutlineLevel = band.OutlineLevel,
                OriginalExcelWidth = band.OriginalExcelWidth
            }
            : new ReportColumn { Index = index, WidthPoint = DefaultColumnWidthPoint };

    private ReportColumnBand? FindColumnBand(int column)
    {
        foreach (var band in ColumnBands)
        {
            if ((column >= band.StartColumn) && (column <= band.EndColumn))
            {
                return band;
            }
        }

        return null;
    }

    public double GetPrintedRowHeightPoint(int row) =>
        GetRowDefinition(row) is { } definition
            ? definition.IsHidden ? 0d : definition.HeightPoint
            : UndefinedRowHeightPoint;

    public double GetPrintedColumnWidthPoint(int column)
    {
        var definition = column <= columns.Count ? columns[column - 1] : CreateColumn(column);
        return definition.IsHidden ? 0d : definition.WidthPoint;
    }

    public int GetLastVisibleRow() =>
        UndefinedRowHeightPoint > 0d
            ? AddressHelper.MaxRow
            : rows.Where(static x => !x.IsHidden && (x.HeightPoint > 0d)).Select(static x => x.Index).DefaultIfEmpty().Max();

    public int GetLastVisibleColumn()
    {
        var column = AddressHelper.MaxColumn;
        while ((column > 0) && (GetPrintedColumnWidthPoint(column) <= 0d))
        {
            column = FindColumnBand(column) is { } band ? band.StartColumn - 1 : column - 1;
        }

        return column;
    }

    public ReportCellStyle GetColumnStyle(int column) => FindColumnBand(column)?.Style ?? DefaultCellStyle;

    public IReadOnlyList<ReportCell> GetSortedCells()
    {
        EnsureLayout();
        return IsCellOrderSorted ? cells : cells.OrderBy(static x => x.Row).ThenBy(static x => x.Column).ToList();
    }

    public ReportCell? FindCell(int row, int column)
    {
        EnsureLayout();
        return cellIndex.GetValueOrDefault((row, column));
    }

    public ReportCell GetOrAddCell(int row, int column)
    {
        if (FindCell(row, column) is { } existing)
        {
            return existing;
        }

        var cell = new ReportCell { Row = row, Column = column, Style = GetRowDefinition(row)?.Style ?? GetColumnStyle(column), Merge = ResolveMerge(row, column) };
        AddCell(cell);
        return cell;
    }

    public ReportMergeInfo? ResolveMerge(int row, int column)
    {
        if (FindCell(row, column) is { } cell)
        {
            return cell.Merge;
        }

        foreach (var merged in mergedRanges)
        {
            if (merged.Range.Contains(row, column))
            {
                return new ReportMergeInfo { Range = merged.Range };
            }
        }

        return null;
    }

    public void InsertCopiedRowsAt(int insertAtRow, int startRow, int endRow)
    {
        var count = endRow - startRow + 1;
        var offset = insertAtRow - startRow;
        var grownMerges = CollectGrownMerges(insertAtRow, count);
        var copiedMerges = CollectCopiedMerges(startRow, endRow, offset, grownMerges);
        var copiedCells = new List<ReportCell>();
        foreach (var cell in CollectionsMarshal.AsSpan(cells))
        {
            if ((cell.Row >= startRow) && (cell.Row <= endRow))
            {
                var row = cell.Row + offset;
                var grownMerge = FindMerge(grownMerges, row, cell.Column);
                if ((grownMerge is null) || grownMerge.Range.Contains(ShiftRow(cell.Row, insertAtRow, count), cell.Column))
                {
                    copiedCells.Add(new ReportCell
                    {
                        Row = row,
                        Column = cell.Column,
                        Value = cell.Value,
                        DisplayText = cell.DisplayText,
                        Style = cell.Style,
                        Merge = grownMerge ?? FindMerge(copiedMerges, row, cell.Column)
                    });
                }
            }

            if ((cell.Row == insertAtRow - 1) && (FindMerge(grownMerges, cell.Row, cell.Column) is { } merge))
            {
                for (var row = startRow; row <= endRow; row++)
                {
                    if (!merge.Range.Contains(ShiftRow(row, insertAtRow, count), cell.Column))
                    {
                        copiedCells.Add(new ReportCell
                        {
                            Row = row + offset,
                            Column = cell.Column,
                            Style = cell.Row == merge.Range.StartRow ? cell.Style.WithoutTopBorder() : cell.Style,
                            Merge = merge
                        });
                    }
                }
            }
        }

        InsertEmptyRowsAt(insertAtRow, count);

        cells.AddRange(copiedCells);
        foreach (var merge in copiedMerges)
        {
            mergedRanges.Add(new ReportMergedRange { Range = merge.Range });
        }

        for (var row = startRow; row <= endRow; row++)
        {
            if ((GetRowDefinition(ShiftRow(row, insertAtRow, count)) is { } source) && (GetRowDefinition(row + offset) is { } destination))
            {
                destination.HeightPoint = source.HeightPoint;
                destination.Style = source.Style;
            }
        }
    }

    private static int ShiftRow(int row, int insertAtRow, int count) => row < insertAtRow ? row : row + count;

    private List<ReportMergeInfo> CollectGrownMerges(int insertAtRow, int count)
    {
        var results = new List<ReportMergeInfo>();
        foreach (var mr in mergedRanges)
        {
            if (mr.Range.SpansInsertion(insertAtRow))
            {
                results.Add(new ReportMergeInfo { Range = mr.Range.InsertRows(insertAtRow, count) });
            }
        }

        return results;
    }

    private List<ReportMergeInfo> CollectCopiedMerges(int startRow, int endRow, int offset, List<ReportMergeInfo> grownMerges)
    {
        var results = new List<ReportMergeInfo>();
        foreach (var mr in mergedRanges)
        {
            if ((mr.Range.StartRow >= startRow) && (mr.Range.EndRow <= endRow))
            {
                var range = mr.Range with { StartRow = mr.Range.StartRow + offset, EndRow = mr.Range.EndRow + offset };
                if (!grownMerges.Exists(x => x.Range.Intersects(range)))
                {
                    results.Add(new ReportMergeInfo { Range = range });
                }
            }
        }

        return results;
    }

    private static ReportMergeInfo? FindMerge(List<ReportMergeInfo> merges, int row, int column)
    {
        foreach (var merge in merges)
        {
            if (merge.Range.Contains(row, column))
            {
                return merge;
            }
        }

        return null;
    }

    // Inserts `count` blank rows at `insertAtRow`, shifting existing rows/cells/merges/images/breaks down.
    private void InsertEmptyRowsAt(int insertAtRow, int count)
    {
        if (count <= 0)
        {
            return;
        }

        ShiftDrawingRows(images, insertAtRow, count);
        ShiftDrawingRows(unsupportedDrawings, insertAtRow, count);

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

        foreach (var cell in CollectionsMarshal.AsSpan(cells))
        {
            if (cell.Row >= insertAtRow)
            {
                cell.Row += count;
            }

            if ((cell.Merge is { } merge) && (merge.Range.EndRow >= insertAtRow))
            {
                cell.Merge = new ReportMergeInfo { Range = merge.Range.InsertRows(insertAtRow, count) };
            }
        }

        foreach (var mr in mergedRanges)
        {
            mr.Range = mr.Range.InsertRows(insertAtRow, count);
        }

        foreach (var table in tables)
        {
            table.Range = table.Range.InsertRows(insertAtRow, count);
        }

        for (var i = 0; i < horizontalPageBreaks.Count; i++)
        {
            var index = horizontalPageBreaks[i].Index;
            if (index + 1 >= insertAtRow)
            {
                horizontalPageBreaks[i] = new ReportPageBreak { Index = index + count };
            }
        }

        foreach (var printArea in printAreas)
        {
            var range = printArea.Range;
            printArea.Range = range.EndRow + 1 == insertAtRow ? range with { EndRow = range.EndRow + count } : range.InsertRows(insertAtRow, count);
        }

        TitleRows = TitleRows?.InsertRows(insertAtRow, count);

        InvalidateLayout();
    }

    // Deletes rows in [startRow, endRow] (inclusive) and shifts everything below up.
    public void DeleteRows(int startRow, int endRow)
    {
        if (endRow < startRow)
        {
            return;
        }

        DeleteDrawingRows(images, startRow, endRow);
        DeleteDrawingRows(unsupportedDrawings, startRow, endRow);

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
            }

            if ((cell.Merge is { } merge) && (merge.Range.EndRow >= startRow))
            {
                cell.Merge = merge.Range.DeleteRows(startRow, endRow) is { IsSingleCell: false } range ? new ReportMergeInfo { Range = range } : null;
            }
        }

        for (var i = mergedRanges.Count - 1; i >= 0; i--)
        {
            if (mergedRanges[i].Range.DeleteRows(startRow, endRow) is { IsSingleCell: false } range)
            {
                mergedRanges[i].Range = range;
            }
            else
            {
                mergedRanges.RemoveAt(i);
            }
        }

        for (var i = tables.Count - 1; i >= 0; i--)
        {
            if (tables[i].Range.DeleteRows(startRow, endRow) is { } range)
            {
                tables[i].Range = range;
            }
            else
            {
                tables.RemoveAt(i);
            }
        }

        for (var i = horizontalPageBreaks.Count - 1; i >= 0; i--)
        {
            var index = horizontalPageBreaks[i].Index;
            if (index >= endRow)
            {
                horizontalPageBreaks[i] = new ReportPageBreak { Index = index - count };
            }
            else if (index + 1 >= startRow)
            {
                horizontalPageBreaks.RemoveAt(i);
            }
        }

        for (var i = printAreas.Count - 1; i >= 0; i--)
        {
            if (printAreas[i].Range.DeleteRows(startRow, endRow) is { } range)
            {
                printAreas[i].Range = range;
            }
            else
            {
                printAreas.RemoveAt(i);
            }
        }

        TitleRows = TitleRows?.DeleteRows(startRow, endRow);

        InvalidateLayout();
    }

    private void DeleteDrawingRows<T>(List<T> drawings, int startRow, int endRow)
        where T : ReportDrawing
    {
        for (var i = drawings.Count - 1; i >= 0; i--)
        {
            if (!TryDeleteDrawingRows(drawings[i], startRow, endRow))
            {
                drawings.RemoveAt(i);
            }
        }
    }

    private bool TryDeleteDrawingRows(ReportDrawing drawing, int startRow, int endRow)
    {
        FixDrawing(drawing, startRow);
        if (TryParseRow(drawing.FromCellAddress) is not { } fromRow)
        {
            return true;
        }

        if ((fromRow >= startRow) && (fromRow <= endRow))
        {
            return false;
        }

        var count = endRow - startRow + 1;
        if (fromRow > endRow)
        {
            drawing.FromCellAddress = ReplaceRow(drawing.FromCellAddress, fromRow - count);
        }

        if ((drawing.ToCellAddress is { } toAddress) && (TryParseRow(toAddress) is { } toRow) && (toRow >= startRow) && (toRow < AddressHelper.MaxRow))
        {
            if (toRow > endRow)
            {
                drawing.ToCellAddress = ReplaceRow(toAddress, toRow - count);
            }
            else
            {
                drawing.ToCellAddress = ReplaceRow(toAddress, drawing is ReportImage { InCell: true } ? startRow - 1 : startRow);
                drawing.ToOffset = drawing.ToOffset with { Y = 0d };
            }
        }

        return true;
    }

    public ReportSheet Clone(string newName) => CloneCore(newName, false);

    public ReportSheet DeepClone() => CloneCore(Name, IsHidden);

    private ReportSheet CloneCore(string targetName, bool isHidden)
    {
        EnsureLayout();
        var copy = new ReportSheet
        {
            Name = targetName,
            TemplateIndex = TemplateIndex,
            IsHidden = isHidden,
            PageSetup = PageSetup.DeepClone(),
            HeaderFooter = HeaderFooter.DeepClone(),
            TitleRows = TitleRows,
            TitleColumns = TitleColumns,
            UnsupportedSettings = UnsupportedSettings,
            ShowGridLines = ShowGridLines,
            ColumnBands = ColumnBands,
            DefaultCellStyle = DefaultCellStyle,
            DefaultColumnWidthPoint = DefaultColumnWidthPoint,
            DefaultRowHeightPoint = DefaultRowHeightPoint,
            HidesUndefinedRows = HidesUndefinedRows
        };

        foreach (var row in rows)
        {
            copy.AddRowDefinition(new ReportRow
            {
                Index = row.Index,
                HeightPoint = row.HeightPoint,
                IsHidden = row.IsHidden,
                OutlineLevel = row.OutlineLevel,
                Style = row.Style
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
            copy.AddImage(img with { });
        }

        foreach (var drawing in unsupportedDrawings)
        {
            copy.AddUnsupportedDrawing(drawing with { });
        }

        foreach (var printArea in printAreas)
        {
            copy.AddPrintArea(printArea.DeepClone());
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

    private void ShiftDrawingRows<T>(List<T> drawings, int insertAtRow, int count)
        where T : ReportDrawing
    {
        foreach (var drawing in drawings)
        {
            FixDrawing(drawing, insertAtRow);
            var fromRow = TryParseRow(drawing.FromCellAddress);
            if (fromRow >= insertAtRow)
            {
                drawing.FromCellAddress = ReplaceRow(drawing.FromCellAddress, fromRow.Value + count);
            }

            if (drawing.ToCellAddress is not null)
            {
                var toRow = TryParseRow(drawing.ToCellAddress);
                if ((toRow >= insertAtRow) && (toRow < AddressHelper.MaxRow))
                {
                    drawing.ToCellAddress = ReplaceRow(drawing.ToCellAddress, toRow.Value + count);
                }
            }
        }
    }

    private void FixDrawing(ReportDrawing drawing, int changedRow)
    {
        if ((drawing.Placement == ReportDrawingPlacement.TwoCell) || (drawing.ToCellAddress is not { } toAddress) || (TryParseRow(toAddress) < changedRow))
        {
            return;
        }

        if ((drawing.Placement == ReportDrawingPlacement.Absolute) || (TryParseRow(drawing.FromCellAddress) < changedRow))
        {
            DrawingPlacement.FixBounds(this, drawing);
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
