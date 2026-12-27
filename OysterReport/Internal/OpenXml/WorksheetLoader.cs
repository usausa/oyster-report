namespace OysterReport.Internal.OpenXml;

using System.Globalization;
using System.Runtime.CompilerServices;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

internal sealed class WorksheetLoader
{
    private const double PointsPerInch = 72d;

    private const uint DefaultBaseColumnWidth = 8;

    private const uint MaxFitToPages = 32767;

    // Difference in days between the 1900 and 1904 Excel date systems
    private const double Date1904SerialOffset = 1462d;

    private const int RowBlockSize = 16;

    private static readonly ReportCellValue BlankCellValue = new() { Kind = CellValueKind.Blank, RawValue = string.Empty };

    private static readonly ReportCellValue DrawnOnlyCellValue = BlankCellValue with { IsDrawnOnly = true };

    private readonly StyleCatalog styles;
    private readonly SharedString[] sharedStrings;
    private readonly ReportMeasurementProfile measurementProfile;
    private readonly bool date1904;

    private readonly Dictionary<int, ReportCellStyle> styleCache = [];
    private readonly Dictionary<(int StyleIndex, ReportFont Font), ReportCellStyle> runStyleCache = [];

    public WorksheetLoader(StyleCatalog styles, SharedString[] sharedStrings, ReportMeasurementProfile measurementProfile, bool date1904)
    {
        this.styles = styles;
        this.sharedStrings = sharedStrings;
        this.measurementProfile = measurementProfile;
        this.date1904 = date1904;
    }

    public ReportSheet Load(WorksheetPart part, string name, PrintNames printNames, IEnumerable<ReportTable> tables)
    {
        var sheet = new ReportSheet { Name = name };
        var rawCells = new List<RawCell>();
        var rowInfos = new Dictionary<int, RowInfo>();
        var columnInfos = new List<ColumnInfo>();
        var merges = new List<ReportRange>();
        var rowBreaks = new List<int>();
        var colBreaks = new List<int>();
        ReportPageSetup pageSetup = new();
        var headerFooter = default(ReportHeaderFooter);
        var showGridLines = true;
        var defaultColumnWidth = default(double?);
        var baseColumnWidth = DefaultBaseColumnWidth;
        var defaultRowHeight = measurementProfile.RowHeight;
        var hidesUndefinedRows = false;
        var rowIndex = 0;

        using var reader = OpenXmlReader.Create(part);

        while (reader.Read())
        {
            if (!reader.IsStartElement)
            {
                continue;
            }

            var t = reader.ElementType;
            if (t == typeof(SheetProperties))
            {
                var properties = (SheetProperties)reader.LoadCurrentElement()!;
                pageSetup = pageSetup with { FitToPage = properties.PageSetupProperties?.FitToPage?.Value ?? false };
            }
            else if (t == typeof(SheetFormatProperties))
            {
                var fmt = (SheetFormatProperties)reader.LoadCurrentElement()!;
                defaultColumnWidth = fmt.DefaultColumnWidth?.Value;
                baseColumnWidth = fmt.BaseColumnWidth?.Value ?? DefaultBaseColumnWidth;
                defaultRowHeight = fmt.DefaultRowHeight?.Value ?? defaultRowHeight;
                hidesUndefinedRows = fmt.ZeroHeight?.Value ?? false;
            }
            else if (t == typeof(Columns))
            {
                var cols = (Columns)reader.LoadCurrentElement()!;
                foreach (var col in cols.Elements<Column>())
                {
                    columnInfos.Add(new ColumnInfo(
                        (int)(col.Min?.Value ?? 1u),
                        (int)(col.Max?.Value ?? 1u),
                        col.Width?.Value ?? 0d,
                        col.Hidden?.Value ?? false,
                        col.OutlineLevel?.Value ?? 0,
                        col.CustomWidth?.Value ?? false,
                        GetOrBuildStyle((int)(col.Style?.Value ?? 0u))));
                }
            }
            else if (t == typeof(Row))
            {
                var row = (Row)reader.LoadCurrentElement()!;
                rowIndex = (int?)row.RowIndex?.Value ?? (rowIndex + 1);
                ProcessRow(row, rowIndex, rawCells, rowInfos, defaultRowHeight);
            }
            else if (t == typeof(MergeCells))
            {
                var m = (MergeCells)reader.LoadCurrentElement()!;
                foreach (var merge in m.Elements<MergeCell>())
                {
                    if (merge.Reference?.Value is { } refStr)
                    {
                        merges.Add(ParseRangeRef(refStr));
                    }
                }
            }
            else if (t == typeof(PageSetup))
            {
                var ps = (PageSetup)reader.LoadCurrentElement()!;
                pageSetup = pageSetup with
                {
                    PaperSize = EnumMaps.ToPaperSize(ps.PaperSize?.Value),
                    Orientation = EnumMaps.ToPageOrientation(ps.Orientation?.Value),
                    ScalePercent = (int)(ps.Scale?.Value is > 0u and var scale ? scale : 100u),
                    FitToPagesWide = ToFitToPages(ps.FitToWidth?.Value),
                    FitToPagesTall = ToFitToPages(ps.FitToHeight?.Value),
                    PrintsOverThenDown = ps.PageOrder?.Value == PageOrderValues.OverThenDown,
                    FirstPageNumber = (ps.UseFirstPageNumber?.Value ?? false) ? (int)(ps.FirstPageNumber?.Value ?? 1u) : null
                };
            }
            else if (t == typeof(PageMargins))
            {
                var pm = (PageMargins)reader.LoadCurrentElement()!;
                pageSetup = pageSetup with
                {
                    Margins = new ReportThickness
                    {
                        Left = PrintUnits.ToMarginPoint(pm.Left?.Value ?? 0d),
                        Top = PrintUnits.ToMarginPoint(pm.Top?.Value ?? 0d),
                        Right = PrintUnits.ToMarginPoint(pm.Right?.Value ?? 0d),
                        Bottom = PrintUnits.ToMarginPoint(pm.Bottom?.Value ?? 0d)
                    },
                    HeaderMarginPoint = InchToPoint(pm.Header?.Value ?? 0d),
                    FooterMarginPoint = InchToPoint(pm.Footer?.Value ?? 0d)
                };
            }
            else if (t == typeof(PrintOptions))
            {
                var po = (PrintOptions)reader.LoadCurrentElement()!;
                pageSetup = pageSetup with
                {
                    CenterHorizontally = po.HorizontalCentered?.Value ?? false,
                    CenterVertically = po.VerticalCentered?.Value ?? false
                };
            }
            else if (t == typeof(HeaderFooter))
            {
                var hf = (HeaderFooter)reader.LoadCurrentElement()!;
                headerFooter = new ReportHeaderFooter
                {
                    AlignWithMargins = hf.AlignWithMargins?.Value ?? true,
                    DifferentFirst = hf.DifferentFirst?.Value ?? false,
                    DifferentOddEven = hf.DifferentOddEven?.Value ?? false,
                    ScaleWithDocument = hf.ScaleWithDoc?.Value ?? true,
                    OddHeader = DecodeHeaderFooter(hf.OddHeader),
                    OddFooter = DecodeHeaderFooter(hf.OddFooter),
                    EvenHeader = DecodeHeaderFooter(hf.EvenHeader),
                    EvenFooter = DecodeHeaderFooter(hf.EvenFooter),
                    FirstHeader = DecodeHeaderFooter(hf.FirstHeader),
                    FirstFooter = DecodeHeaderFooter(hf.FirstFooter),
                    Font = styles.HeaderFooterFont,
                    BodyFontName = styles.BodyFontName,
                    HeadingFontName = styles.HeadingFontName,
                    ThemeColors = styles.ColorResolver.ThemeColors
                };
            }
            else if (t == typeof(SheetView))
            {
                var view = (SheetView)reader.LoadCurrentElement()!;
                showGridLines = view.ShowGridLines?.Value ?? true;
            }
            else if (t == typeof(RowBreaks))
            {
                rowBreaks.AddRange(ReadManualBreaks((RowBreaks)reader.LoadCurrentElement()!));
            }
            else if (t == typeof(ColumnBreaks))
            {
                colBreaks.AddRange(ReadManualBreaks((ColumnBreaks)reader.LoadCurrentElement()!));
            }
        }

        sheet.PageSetup = pageSetup;
        if (headerFooter is not null)
        {
            sheet.HeaderFooter = headerFooter;
        }

        sheet.TitleRows = printNames.TitleRows;
        sheet.TitleColumns = printNames.TitleColumns;
        sheet.UnsupportedSettings = printNames.UnsupportedSettings;
        sheet.ShowGridLines = showGridLines;
        sheet.ColumnBands = columnInfos.ConvertAll(CreateColumnBand);
        sheet.DefaultCellStyle = GetOrBuildStyle(0);
        sheet.DefaultColumnWidthPoint = defaultColumnWidth is { } columnWidth
            ? PrintUnits.ToColumnWidthPoint(columnWidth, measurementProfile)
            : PrintUnits.ToDefaultColumnWidthPoint(baseColumnWidth, measurementProfile);
        sheet.DefaultRowHeightPoint = PrintUnits.ToRowHeightPoint(defaultRowHeight, measurementProfile);
        sheet.HidesUndefinedRows = hidesUndefinedRows;

        foreach (var printArea in printNames.Areas)
        {
            sheet.AddPrintArea(printArea);
        }

        foreach (var table in tables)
        {
            sheet.AddTable(table);
        }

        AssembleSheet(sheet, rawCells, rowInfos, columnInfos, merges, rowBreaks, colBreaks);

        return sheet;
    }

    private static int? ToFitToPages(uint? pages) =>
        pages == 0u ? null : (int)Math.Min(pages ?? 1u, MaxFitToPages);

    private static string? DecodeHeaderFooter(OpenXmlLeafTextElement? element) =>
        element is null ? null : OpenXmlText.Decode(element.Text).Replace('\r', '\n');

    private static IEnumerable<int> ReadManualBreaks(OpenXmlElement breaks) =>
        breaks.Elements<Break>().Where(static x => (x.ManualPageBreak?.Value ?? false) && (x.Id is not null)).Select(static x => (int)x.Id!.Value);

    private ReportColumnBand CreateColumnBand(ColumnInfo info) =>
        new()
        {
            StartColumn = info.Min,
            EndColumn = info.Max,
            WidthPoint = PrintUnits.ToColumnWidthPoint(info.Width, measurementProfile),
            IsHidden = info.Hidden,
            OutlineLevel = info.OutlineLevel,
            OriginalExcelWidth = info.Width,
            Style = info.Style
        };

    [MethodImpl(MethodImplOptions.AggressiveInlining | MethodImplOptions.AggressiveOptimization)]
    private void ProcessRow(
        Row row,
        int rowIndex,
        List<RawCell> rawCells,
        Dictionary<int, RowInfo> rowInfos,
        double defaultRowHeight)
    {
        var height = row.Height?.Value ?? defaultRowHeight;
        rowInfos[rowIndex] = new RowInfo(
            height,
            row.Hidden?.Value ?? false,
            row.OutlineLevel?.Value ?? 0,
            (row.CustomFormat?.Value ?? false) ? GetOrBuildStyle((int)(row.StyleIndex?.Value ?? 0u)) : null,
            row.Spans?.InnerText);

        var cellRow = rowIndex;
        var cellColumn = 0;
        foreach (var c in row.Elements<Cell>())
        {
            if (c.CellReference?.Value is { } address)
            {
                AddressHelper.ParseAddress(address, out cellRow, out cellColumn);
            }
            else
            {
                cellColumn++;
            }

            rawCells.Add(ParseCell(c, cellRow, cellColumn));
        }
    }

    private RawCell ParseCell(Cell cell, int row, int col)
    {
        var styleIndex = (int)(cell.StyleIndex?.Value ?? 0u);
        var type = cell.DataType?.Value;
        string? rawValue = null;
        object? typedValue = null;
        ExcelFormattedText? formatted = null;
        ReportFont? runFont = null;
        var isRichText = false;
        var kind = CellValueKind.Blank;

        if (type == CellValues.SharedString)
        {
            if ((cell.CellValue?.Text is { } idxText) && Int32.TryParse(idxText, NumberStyles.Integer, CultureInfo.InvariantCulture, out var idx) &&
                (idx >= 0) && (idx < sharedStrings.Length))
            {
                (rawValue, runFont, isRichText) = sharedStrings[idx];
                typedValue = rawValue;
                kind = CellValueKind.Text;
            }
        }
        else if (type == CellValues.InlineString)
        {
            rawValue = string.Empty;
            if (cell.InlineString is { } inlineString)
            {
                rawValue = OpenXmlText.Extract(inlineString);
                runFont = styles.ResolveRunFont(inlineString);
                isRichText = StyleCatalog.HasRunFormat(inlineString);
            }

            typedValue = rawValue;
            kind = CellValueKind.Text;
        }
        else if (type == CellValues.String)
        {
            rawValue = OpenXmlText.DecodeCellText(cell.CellValue?.Text ?? string.Empty);
            typedValue = rawValue;
            kind = CellValueKind.Text;
        }
        else if (type == CellValues.Boolean)
        {
            var v = cell.CellValue?.Text;
            typedValue = v == "1";
            rawValue = v == "1" ? "TRUE" : "FALSE";
            kind = CellValueKind.Boolean;
        }
        else if (type == CellValues.Error)
        {
            rawValue = cell.CellValue?.Text ?? string.Empty;
            typedValue = rawValue;
            kind = CellValueKind.Error;
        }
        else
        {
            if ((cell.CellValue?.Text is { Length: > 0 } num) &&
                Double.TryParse(num, NumberStyles.Float, CultureInfo.InvariantCulture, out var d))
            {
                typedValue = d;
                rawValue = num;
                var formatCode = styles.GetFormatCode(GetXf(styleIndex).NumFmtId);
                formatted = formatCode.Format(d, date1904);
                if (formatCode.IsDateTime)
                {
                    kind = CellValueKind.DateTime;
                    try
                    {
                        typedValue = DateTime.FromOADate(date1904 ? d + Date1904SerialOffset : d);
                    }
                    catch (ArgumentException)
                    {
                        typedValue = d;
                        kind = CellValueKind.Number;
                    }
                }
                else
                {
                    kind = CellValueKind.Number;
                }
            }
        }

        if ((rawValue is null) && (cell.CellValue is null))
        {
            return new RawCell(row, col, styleIndex, null, BlankCellValue, string.Empty);
        }

        var text = formatted ?? kind switch
        {
            CellValueKind.Text or CellValueKind.Boolean => styles.GetFormatCode(GetXf(styleIndex).NumFmtId).Format(rawValue!),
            _ => new ExcelFormattedText(rawValue ?? string.Empty, default)
        };
        var value = kind == CellValueKind.Blank
            ? BlankCellValue
            : new ReportCellValue { Kind = kind, RawValue = typedValue, TextColor = text.Color, LayoutText = text.LayoutText, IsRichText = isRichText };
        return new RawCell(row, col, styleIndex, runFont, value, text.Text);
    }

    private CellXfEntry GetXf(int index)
    {
        if ((uint)index >= (uint)styles.CellXfs.Length)
        {
            return new CellXfEntry(0, 0, 0, 0, false, false, false, HorizontalAlignment.General, VerticalAlignment.Bottom, false);
        }
        return styles.CellXfs[index];
    }

    private void AssembleSheet(
        ReportSheet sheet,
        List<RawCell> rawCells,
        Dictionary<int, RowInfo> rowInfos,
        List<ColumnInfo> columnInfos,
        List<ReportRange> merges,
        List<int> rowBreaks,
        List<int> colBreaks)
    {
        var anyVisibleColumnStyle = columnInfos.Exists(static x => x.Style.HasVisibleFormat);
        var rowBlocks = default(Dictionary<int, (int First, int Last)>);
        var range = ResolveRange(rawCells, merges, sheet);
        foreach (var (row, info) in rowInfos)
        {
            if (info.Style?.HasVisibleFormat ?? anyVisibleColumnStyle)
            {
                rowBlocks ??= ResolveRowBlocks(rawCells, rowInfos);
                if (rowBlocks.TryGetValue(GetRowBlock(row), out var block))
                {
                    range = range with { EndRow = Math.Max(range.EndRow, row), EndColumn = Math.Max(range.EndColumn, block.Last) };
                }
            }
        }

        sheet.EnsureColumnDefinition(range.EndColumn);

        foreach (var merge in merges)
        {
            sheet.AddMergedRange(new ReportMergedRange { Range = merge });
        }

        var blankStylesByColumn = ResolveColumnStyles(columnInfos, range.EndColumn);
        var cellLookup = rawCells.ToDictionary(rc => (rc.Row, rc.Column));

        // Rows without raw cells only materialize blanks through a visible row or column style, a merge or a table
        var coveredRows = BuildCoveredRows(range, rawCells, rowInfos, anyVisibleColumnStyle, merges, sheet.Tables);
        for (var r = range.StartRow; r <= range.EndRow; r++)
        {
            if (!coveredRows[r - range.StartRow])
            {
                continue;
            }

            var rowInfo = rowInfos.GetValueOrDefault(r);
            var (firstColumn, lastColumn) = (rowInfo is null) || (rowBlocks is null) ? default : rowBlocks.GetValueOrDefault(GetRowBlock(r));
            for (var c = range.StartColumn; c <= range.EndColumn; c++)
            {
                if (cellLookup.TryGetValue((r, c), out var raw))
                {
                    sheet.AddCell(BuildCell(raw));
                }
                else
                {
                    var blankStyle = rowInfo?.Style ?? blankStylesByColumn[c - 1];
                    if (!ShouldMaterializeBlankCell(blankStyle, r, c, merges, sheet.Tables))
                    {
                        continue;
                    }

                    sheet.AddCell(new ReportCell
                    {
                        Row = r,
                        Column = c,
                        Value = blankStyle.HasVisibleFormat && ((c < firstColumn) || (c > lastColumn)) ? DrawnOnlyCellValue : BlankCellValue,
                        DisplayText = string.Empty,
                        Style = blankStyle
                    });
                }
            }
        }

        var rowsWithCells = new HashSet<int>();
        foreach (var cell in sheet.Cells)
        {
            rowsWithCells.Add(cell.Row);
        }

        foreach (var (row, info) in rowInfos)
        {
            sheet.AddRowDefinition(new ReportRow
            {
                Index = row,
                HeightPoint = PrintUnits.ToRowHeightPoint(info.Height, measurementProfile),
                IsHidden = info.Hidden,
                OutlineLevel = info.OutlineLevel,
                Style = info.Style
            });
        }

        foreach (var row in rowsWithCells)
        {
            sheet.EnsureRowDefinition(row);
        }

        foreach (var br in rowBreaks)
        {
            sheet.AddHorizontalPageBreak(new ReportPageBreak { Index = br });
        }
        foreach (var br in colBreaks)
        {
            sheet.AddVerticalPageBreak(new ReportPageBreak { Index = br });
        }

        sheet.RecalculateLayout();
        ApplyMerges(sheet, range);
    }

    private static int GetRowBlock(int row) => (row - 1) / RowBlockSize;

    private static Dictionary<int, (int First, int Last)> ResolveRowBlocks(List<RawCell> cells, Dictionary<int, RowInfo> rows)
    {
        var blocks = new Dictionary<int, (int First, int Last)>();
        void Add(int row, int first, int last)
        {
            var index = GetRowBlock(row);
            blocks[index] = blocks.TryGetValue(index, out var block) ? (Math.Min(block.First, first), Math.Max(block.Last, last)) : (first, last);
        }

        foreach (var cell in cells)
        {
            Add(cell.Row, cell.Column, cell.Column);
        }

        foreach (var (row, info) in rows)
        {
            var spans = info.Spans.AsSpan();
            foreach (var range in spans.Split(' '))
            {
                var span = spans[range];
                var separator = span.IndexOf(':');
                if ((separator > 0) &&
                    Int32.TryParse(span[..separator], NumberStyles.None, CultureInfo.InvariantCulture, out var first) &&
                    Int32.TryParse(span[(separator + 1)..], NumberStyles.None, CultureInfo.InvariantCulture, out var last) &&
                    (last <= AddressHelper.MaxColumn))
                {
                    Add(row, first, last);
                }
            }
        }

        return blocks;
    }

    private ReportCellStyle[] ResolveColumnStyles(List<ColumnInfo> columnInfos, int count)
    {
        var results = new ReportCellStyle[count];
        Array.Fill(results, GetOrBuildStyle(0));
        foreach (var info in columnInfos)
        {
            for (var column = Math.Max(info.Min, 1); column <= Math.Min(info.Max, count); column++)
            {
                results[column - 1] = info.Style;
            }
        }

        return results;
    }

    private static bool[] BuildCoveredRows(ReportRange range, List<RawCell> cells, Dictionary<int, RowInfo> rows, bool anyVisibleColumnStyle, List<ReportRange> merges, IEnumerable<ReportTable> tables)
    {
        var covered = new bool[range.EndRow - range.StartRow + 1];
        void Mark(int startRow, int endRow, bool value)
        {
            for (var r = Math.Max(startRow, range.StartRow); r <= Math.Min(endRow, range.EndRow); r++)
            {
                covered[r - range.StartRow] = value;
            }
        }

        Array.Fill(covered, anyVisibleColumnStyle);
        foreach (var (row, info) in rows)
        {
            Mark(row, row, info.Style?.HasVisibleFormat ?? anyVisibleColumnStyle);
        }

        foreach (var cell in cells)
        {
            Mark(cell.Row, cell.Row, true);
        }

        foreach (var merge in merges)
        {
            Mark(merge.StartRow, merge.EndRow, true);
        }

        foreach (var table in tables)
        {
            Mark(table.Range.StartRow, table.Range.EndRow, true);
        }

        return covered;
    }

    private static bool ShouldMaterializeBlankCell(ReportCellStyle style, int row, int column, List<ReportRange> merges, IEnumerable<ReportTable> tables)
    {
        if (style.HasVisibleFormat)
        {
            return true;
        }

        foreach (var merge in merges)
        {
            if (merge.Contains(row, column))
            {
                return true;
            }
        }

        foreach (var table in tables)
        {
            if (table.Range.Contains(row, column))
            {
                return true;
            }
        }

        return false;
    }

    private ReportCell BuildCell(RawCell raw)
    {
        return new ReportCell
        {
            Row = raw.Row,
            Column = raw.Column,
            Value = raw.Value,
            DisplayText = raw.DisplayText,
            Style = GetOrBuildStyle(raw.StyleIndex, raw.RunFont)
        };
    }

    private ReportCellStyle GetOrBuildStyle(int styleIndex, ReportFont? runFont)
    {
        var baseStyle = GetOrBuildStyle(styleIndex);
        if ((runFont is null) || (runFont == baseStyle.Font))
        {
            return baseStyle;
        }

        if (!runStyleCache.TryGetValue((styleIndex, runFont), out var style))
        {
            style = baseStyle with { RunFont = runFont };
            runStyleCache[(styleIndex, runFont)] = style;
        }

        return style;
    }

    private ReportCellStyle GetOrBuildStyle(int styleIndex)
    {
        if (!styleCache.TryGetValue(styleIndex, out var style))
        {
            style = BuildStyle(styleIndex);
            styleCache[styleIndex] = style;
        }

        return style;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining | MethodImplOptions.AggressiveOptimization)]
    private ReportCellStyle BuildStyle(int styleIndex)
    {
        var xf = GetXf(styleIndex);
        var font = ((uint)xf.FontId < (uint)styles.Fonts.Length)
            ? styles.Fonts[xf.FontId]
            : new FontEntry("Calibri", 11d, false, false, UnderlineStyle.None, false, "#FF000000");
        var fill = ((uint)xf.FillId < (uint)styles.Fills.Length)
            ? styles.Fills[xf.FillId]
            : new FillEntry(FillPattern.None, "#00000000", "#00000000", null, null, 0);
        var border = ((uint)xf.BorderId < (uint)styles.Borders.Length)
            ? styles.Borders[xf.BorderId]
            : new BorderEntry(
                BorderLineStyle.None,
                null,
                BorderLineStyle.None,
                null,
                BorderLineStyle.None,
                null,
                BorderLineStyle.None,
                null);

        return new ReportCellStyle
        {
            Font = font.CreateFont(),
            Fill = new ReportFill
            {
                BackgroundColorHex = ResolveFillColor(fill)
            },
            Borders = new ReportBorders
            {
                Left = BuildBorder(border.LeftStyle, border.LeftColor),
                Top = BuildBorder(border.TopStyle, border.TopColor),
                Right = BuildBorder(border.RightStyle, border.RightColor),
                Bottom = BuildBorder(border.BottomStyle, border.BottomColor)
            },
            Alignment = new ReportAlignment
            {
                Horizontal = xf.Horizontal,
                Vertical = xf.Vertical,
                Indent = xf.Indent,
                Direction = xf.Direction,
                ShrinkToFit = xf.ShrinkToFit,
                JustifiesLastLine = xf.JustifiesLastLine
            },
            WrapText = xf.WrapText,
            IsTextFormat = styles.GetFormatCode(xf.NumFmtId).IsText
        };
    }

    private string ResolveFillColor(FillEntry fill)
    {
        if (fill.Pattern == FillPattern.None)
        {
            return "#00000000";
        }

        if ((fill.Pattern == FillPattern.Solid) && (fill.RawFg is null))
        {
            return "#FF000000";
        }

        var fg = styles.ColorResolver.Resolve(fill.RawFg, "#00000000");
        if (!fg.StartsWith("#00", StringComparison.Ordinal))
        {
            return fg;
        }
        return styles.ColorResolver.Resolve(fill.RawBg, "#00000000");
    }

    private ReportBorder BuildBorder(BorderLineStyle style, DocumentFormat.OpenXml.Spreadsheet.ColorType? color)
    {
        var colorHex = styles.ColorResolver.Resolve(color, "#FF000000");
        if ((style != BorderLineStyle.None) && colorHex.StartsWith("#00", StringComparison.Ordinal))
        {
            colorHex = "#FF000000";
        }

        return new ReportBorder
        {
            Style = style,
            ColorHex = colorHex
        };
    }

    private static ReportRange ResolveRange(List<RawCell> cells, IEnumerable<ReportRange> merges, ReportSheet sheet)
    {
        var endRow = 0;
        var endColumn = 0;
        foreach (var cell in cells)
        {
            endRow = Math.Max(endRow, cell.Row);
            endColumn = Math.Max(endColumn, cell.Column);
        }

        var usedRange = new ReportRange { StartRow = 1, StartColumn = 1, EndRow = endRow, EndColumn = endColumn };
        usedRange = Extend(usedRange, merges);
        usedRange = Extend(usedRange, sheet.Tables.Select(static x => x.Range));
        return Extend(usedRange, sheet.PrintAreas.Select(static x => x.Range));
    }

    private static ReportRange Extend(ReportRange usedRange, IEnumerable<ReportRange> ranges)
    {
        var endRow = usedRange.EndRow;
        var endColumn = usedRange.EndColumn;
        foreach (var target in ranges)
        {
            if (target.CloseEnds(usedRange) is { } range)
            {
                endRow = Math.Max(endRow, range.EndRow);
                endColumn = Math.Max(endColumn, range.EndColumn);
            }
        }

        return usedRange with { EndRow = endRow, EndColumn = endColumn };
    }

    private static ReportRange ParseRangeRef(string reference)
    {
        var colonIdx = reference.IndexOf(':', StringComparison.Ordinal);
        if (colonIdx < 0)
        {
            AddressHelper.ParseAddress(reference, out var row, out var col);
            return new ReportRange { StartRow = row, StartColumn = col, EndRow = row, EndColumn = col };
        }

        AddressHelper.ParseAddress(reference[..colonIdx], out var r1, out var c1);
        AddressHelper.ParseAddress(reference[(colonIdx + 1)..], out var r2, out var c2);
        return new ReportRange
        {
            StartRow = Math.Min(r1, r2),
            StartColumn = Math.Min(c1, c2),
            EndRow = Math.Max(r1, r2),
            EndColumn = Math.Max(c1, c2)
        };
    }

    private static void ApplyMerges(ReportSheet sheet, ReportRange range)
    {
        foreach (var merge in sheet.MergedRanges)
        {
            var info = new ReportMergeInfo { Range = merge.Range };

            for (var r = merge.Range.StartRow; r <= Math.Min(merge.Range.EndRow, range.EndRow); r++)
            {
                for (var c = merge.Range.StartColumn; c <= Math.Min(merge.Range.EndColumn, range.EndColumn); c++)
                {
                    var cell = sheet.FindCell(r, c);
                    cell?.Merge = info;
                }
            }
        }
    }

    private static double InchToPoint(double inch) => inch * PointsPerInch;

    // ReSharper disable NotAccessedPositionalProperty.Local
    private sealed record RawCell(int Row, int Column, int StyleIndex, ReportFont? RunFont, ReportCellValue Value, string DisplayText);

    private sealed record RowInfo(double Height, bool Hidden, int OutlineLevel, ReportCellStyle? Style, string? Spans);

    private sealed record ColumnInfo(int Min, int Max, double Width, bool Hidden, int OutlineLevel, bool CustomWidth, ReportCellStyle Style);
    // ReSharper restore NotAccessedPositionalProperty.Local
}
