namespace OysterReport.Internal;

using System.Globalization;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

using OysterReport.Internal.Pdf;

internal static class PdfGenerator
{
    private const int WarningListLimit = 20;

    private const string PaperSizeSettingName = "paperSize";

    //--------------------------------------------------------------------------------
    // Write
    //--------------------------------------------------------------------------------

    internal static void WritePdf(ReportRenderContext context, Stream output)
    {
        var options = context.RenderingOptions;

        var now = options.TimeProvider.GetLocalNow();
        var culture = options.Culture ?? CultureInfo.CurrentCulture;

        var writer = new PdfDocumentWriter(output, context.CompressContentStreams, context.CompressionLevel);
        if (context.EmbedDocumentMetadata)
        {
            writer.Title = context.Workbook.Metadata.TemplateName;
            writer.CreationDate = now;
        }

        var fonts = context.Fonts ?? new PdfFontManager(context.FontResolver, FontLocator.Create(options));
        var images = new PdfImageCache();
        using var pageCells = new PooledList<PdfCellRenderInfo>();
        var pageImages = new List<PdfImageRenderInfo>();
        var borderLines = new Dictionary<LineKey, (ReportLine Line, ReportBorder Border)>();
        var borderJunctions = new Dictionary<PointKey, Junction>();

        for (var sheetIndex = 0; sheetIndex < context.SheetPlans.Count; sheetIndex++)
        {
            var sheetPlan = context.SheetPlans[sheetIndex];
            var sourceSheet = context.Workbook.Sheets[sheetIndex];
            using var composer = CreateComposer(sourceSheet, sheetPlan, options);
            var missingGlyphs = new Dictionary<TrueTypeFont, SortedSet<int>>();
            var clippedTexts = options.OnRenderWarning is null ? null : new Dictionary<ReportCell, (CellText Text, TextBox Frame)>();
            var headerFooter = sourceSheet.HeaderFooter.HasText ? new HeaderFooterRenderer(sourceSheet.HeaderFooter, fonts, options, missingGlyphs) : null;
            foreach (var pagePlan in sheetPlan.Pages)
            {
                composer?.Compose(pagePlan.Page, pageCells, pageImages);

                var page = writer.BeginPage(pagePlan.PageBounds.Width, pagePlan.PageBounds.Height);
                page.FillRect(PdfColor.White, pagePlan.PageBounds.X, pagePlan.PageBounds.Y, pagePlan.PageBounds.Width, pagePlan.PageBounds.Height);

                var isScaled = !pagePlan.Scale.Equals(1d);
                if (isScaled)
                {
                    page.Save();
                    page.Scale(pagePlan.Scale);
                }

                DrawCells(page, missingGlyphs, pageCells.Items, pagePlan.PointsPerDot);

                DrawImages(page, writer, images, sheetPlan.SheetName, pageImages.Where(static x => x.InCell), options);
                DrawBorders(page, sourceSheet, pageCells.Items, borderLines, borderJunctions, CreateBorderShapes(options, pagePlan.Scale));
                DrawImages(page, writer, images, sheetPlan.SheetName, pageImages.Where(static x => !x.InCell), options);
                if (isScaled)
                {
                    page.Restore();
                }

                headerFooter?.Draw(page, pagePlan.HeaderFooter, new HeaderFooterFields(pagePlan.PageNumber, pagePlan.TotalPages, sheetPlan.SheetName, sheetPlan.FileName, now, culture));
                writer.EndPage(page);

                if (clippedTexts is not null)
                {
                    CollectClippedTexts(pageCells.Items, clippedTexts);
                }
            }

            ReportMissingGlyphs(sheetPlan.SheetName, missingGlyphs, options);
            if ((composer is not null) && (clippedTexts is not null))
            {
                ReportClippedTexts(sheetPlan, composer, pageCells, pageImages, clippedTexts, options);
                ReportUnsupportedDrawings(sheetPlan.SheetName, composer.CollectUnsupportedDrawings(), options);
            }

            if (sheetPlan.Pages.Count > 0)
            {
                ReportUnsupportedSettings(sourceSheet, options);
            }
        }

        writer.Close();
        ReportEmbeddingRestrictions(writer.Fonts, options);
    }

    private static PdfPageComposer? CreateComposer(ReportSheet sheet, PdfRenderSheetPlan sheetPlan, ReportRenderOption renderOption) =>
        sheetPlan.Layout is { TextStyles: { } styles } layout ? new PdfPageComposer(sheet, layout, styles, renderOption) : null;

    //--------------------------------------------------------------------------------
    // Warnings
    //--------------------------------------------------------------------------------

    internal static void CollectMissingGlyphs(TrueTypeFont face, ReadOnlySpan<char> text, Dictionary<TrueTypeFont, SortedSet<int>> missingGlyphs)
    {
        foreach (var rune in text.EnumerateRunes())
        {
            if (CellFont.IsInvisible(rune.Value) || face.HasGlyph(rune.Value))
            {
                continue;
            }

            if (!missingGlyphs.TryGetValue(face, out var codePoints))
            {
                codePoints = [];
                missingGlyphs[face] = codePoints;
            }

            codePoints.Add(rune.Value);
        }
    }

    private static void ReportMissingGlyphs(string sheetName, Dictionary<TrueTypeFont, SortedSet<int>> missingGlyphs, ReportRenderOption renderOption)
    {
        foreach (var (face, codePoints) in missingGlyphs)
        {
            var name = face.PostScriptName;
            var characters = String.Concat(codePoints.Take(WarningListLimit).Select(Char.ConvertFromUtf32));
            renderOption.OnRenderWarning?.Invoke(new ReportRenderWarning
            {
                Kind = ReportRenderWarningKind.MissingGlyph,
                SheetName = sheetName,
                Source = name,
                Message = $"Glyphs not found in font. font=[{name}], characters=[{characters}]{FormatOmittedCount(codePoints.Count)}"
            });
        }
    }

    private static string FormatOmittedCount(int count) =>
        count > WarningListLimit ? String.Create(CultureInfo.InvariantCulture, $" (+{count - WarningListLimit})") : string.Empty;

    private static void CollectClippedTexts(ReadOnlySpan<PdfCellRenderInfo> cells, Dictionary<ReportCell, (CellText Text, TextBox Frame)> clippedTexts)
    {
        foreach (ref readonly var renderCell in cells)
        {
            if ((renderCell.Text is { } text) && renderCell.Cell.Value.IsAssigned && IsClipped(renderCell))
            {
                var frame = renderCell.TextClip ?? TextBox.Unbounded;
                clippedTexts[renderCell.Cell] = (text, clippedTexts.TryGetValue(renderCell.Cell, out var other) ? other.Frame.Union(frame) : frame);
            }
        }
    }

    private static bool IsClipped(in PdfCellRenderInfo renderCell) => (renderCell.TextClip is not null) || (renderCell.Text is { HasHiddenLine: true });

    private static void ReportClippedTexts(PdfRenderSheetPlan sheetPlan, PdfPageComposer composer, PooledList<PdfCellRenderInfo> pageCells, List<PdfImageRenderInfo> pageImages, Dictionary<ReportCell, (CellText Text, TextBox Frame)> clippedTexts, ReportRenderOption renderOption)
    {
        var cells = clippedTexts.Where(static x => x.Value.Text.HasHiddenLine || x.Value.Text.HasHiddenInk(x.Value.Frame)).Select(static x => x.Key).ToHashSet();
        if (cells.Count == 0)
        {
            return;
        }

        foreach (var pagePlan in sheetPlan.Pages)
        {
            composer.Compose(pagePlan.Page, pageCells, pageImages);
            foreach (ref readonly var renderCell in pageCells.Items)
            {
                if ((renderCell.Text is not null) && !IsClipped(renderCell))
                {
                    cells.Remove(renderCell.Cell);
                }
            }
        }

        foreach (var cell in cells)
        {
            renderOption.OnRenderWarning?.Invoke(new ReportRenderWarning
            {
                Kind = ReportRenderWarningKind.TextClipped,
                SheetName = sheetPlan.SheetName,
                Source = cell.Address,
                Message = $"Cell text is clipped. cell=[{cell.Address}]"
            });
        }
    }

    private static void ReportUnsupportedDrawings(string sheetName, IReadOnlyList<string> names, ReportRenderOption renderOption)
    {
        if (names.Count > 0)
        {
            renderOption.OnRenderWarning?.Invoke(new ReportRenderWarning
            {
                Kind = ReportRenderWarningKind.UnsupportedDrawing,
                SheetName = sheetName,
                Message = String.Create(CultureInfo.InvariantCulture, $"Drawings are not rendered. count=[{names.Count}], names=[{String.Join(", ", names.Take(WarningListLimit))}]{FormatOmittedCount(names.Count)}")
            });
        }
    }

    private static void ReportUnsupportedSettings(ReportSheet sheet, ReportRenderOption renderOption)
    {
        var paperSize = sheet.PageSetup.PaperSize;
        if (ReferenceEquals(renderOption.PageSizeResolver, PaperSizes.DefaultResolver) && !PaperSizes.IsSupported(paperSize))
        {
            ReportUnsupportedSetting(sheet.Name, PaperSizeSettingName, String.Create(CultureInfo.InvariantCulture, $"Paper size is not supported; A4 is used. paperSize=[{(int)paperSize}]"), renderOption);
        }

        foreach (var setting in sheet.UnsupportedSettings)
        {
            ReportUnsupportedSetting(sheet.Name, setting.Name, setting.Message, renderOption);
        }
    }

    private static void ReportUnsupportedSetting(string sheetName, string settingName, string message, ReportRenderOption renderOption) =>
        renderOption.OnRenderWarning?.Invoke(new ReportRenderWarning
        {
            Kind = ReportRenderWarningKind.UnsupportedPageSetup,
            SheetName = sheetName,
            Source = settingName,
            Message = message
        });

    private static void ReportEmbeddingRestrictions(IEnumerable<PdfEmbeddedFont> fonts, ReportRenderOption renderOption)
    {
        foreach (var face in fonts.Where(static x => x.IsUsed))
        {
            // OS/2 fsType: usage permission in bits 0-3, 0x0100 no subsetting, 0x0200 bitmap embedding only
            var fsType = face.Font.FsType;
            var reason = (fsType & 0x000F) == 0x0002
                ? "restricted license"
                : (fsType & 0x0200) != 0
                    ? "bitmap embedding only"
                    : (fsType & 0x0100) != 0
                        ? "no subsetting"
                        : null;
            if (reason is null)
            {
                continue;
            }

            var name = face.Font.PostScriptName;
            renderOption.OnRenderWarning?.Invoke(new ReportRenderWarning
            {
                Kind = ReportRenderWarningKind.FontEmbeddingRestricted,
                Source = name,
                Message = $"Font license restricts embedding ({reason}); the font is embedded anyway. font=[{name}]"
            });
        }
    }

    //--------------------------------------------------------------------------------
    // Cell
    //--------------------------------------------------------------------------------

    private static void DrawCells(PdfPageCanvas page, Dictionary<TrueTypeFont, SortedSet<int>> missingGlyphs, ReadOnlySpan<PdfCellRenderInfo> cells, double pointsPerDot)
    {
        // Backgrounds are batched by color (one path per color)
        var backgroundGroups = new Dictionary<string, List<ReportRect>>(StringComparer.Ordinal);
        foreach (ref readonly var renderCell in cells)
        {
            var colorHex = renderCell.BackgroundColorHex;
            if (IsTransparentColor(colorHex))
            {
                continue;
            }

            if (!backgroundGroups.TryGetValue(colorHex, out var rects))
            {
                rects = [];
                backgroundGroups[colorHex] = rects;
            }

            rects.Add(renderCell.OuterBounds);
        }

        foreach (var (colorHex, rects) in backgroundGroups)
        {
            page.FillRects(ToColor(colorHex), CollectionsMarshal.AsSpan(rects));
        }

        foreach (ref readonly var renderCell in cells)
        {
            if (renderCell.Text is not { } text)
            {
                continue;
            }

            if (text.HasMissingGlyph)
            {
                CollectMissingGlyphs(text.Font.Face, text.Text, missingGlyphs);
            }

            DrawCellText(page, renderCell, text, pointsPerDot);
        }
    }

    private static void DrawCellText(PdfPageCanvas page, in PdfCellRenderInfo renderCell, CellText text, double pointsPerDot)
    {
        var font = text.Font;
        var textColor = renderCell.Cell.Value.TextColor;
        var color = textColor == default ? font.Color : new PdfColor(textColor.A, textColor.R, textColor.G, textColor.B);
        if (renderCell.TextClip is { } clip)
        {
            var bounds = ToPoints(clip, renderCell, pointsPerDot);
            page.BeginTextClip(bounds with { Width = Math.Max(0d, bounds.Width), Height = Math.Max(0d, bounds.Height) });
        }

        var style = new PdfTextStyle(font.Face, font.PixelSize * pointsPerDot, color, font.SimulateItalic ? PdfFont.ItalicSkew : 0d);
        var isSpread = renderCell.Cell.Style.Alignment is { Direction: TextDirection.Stacked } or { Horizontal: HorizontalAlignment.Justify or HorizontalAlignment.Distributed };
        var isContinued = false;
        foreach (ref readonly var run in text.Runs)
        {
            var characters = text.Text.AsSpan(run.Start, run.Length);
            if (characters.IsWhiteSpace() || ((renderCell.TextClip is { } frame) && !frame.Intersects(text.GetBounds(run))))
            {
                continue;
            }

            var direction = text.GetDirection(run);
            var widthScale = direction is TextDirection.Up or TextDirection.Down ? 1d : font.WidthScale;
            style = style with { Direction = direction, CharacterSpacing = run.Spacing * pointsPerDot / widthScale, WidthScale = widthScale };
            var x = (renderCell.TextLeft + run.X) * pointsPerDot;
            var y = (renderCell.TextTop + run.Y) * pointsPerDot;
            page.ShowText(style, x, y, characters, isContinued);
            if (font.SimulateBold)
            {
                page.ShowText(style, x + PdfFont.BoldOffset, y, characters, isContinued);
            }

            isContinued = isSpread;
        }

        foreach (var rule in text.Rules)
        {
            var bounds = ToPoints(rule, renderCell, pointsPerDot);
            page.FillRect(color, bounds.X, bounds.Y, bounds.Width, bounds.Height);
        }

        if (renderCell.TextClip is not null)
        {
            page.EndTextClip();
        }
    }

    private static ReportRect ToPoints(TextBox box, in PdfCellRenderInfo renderCell, double pointsPerDot) =>
        new()
        {
            X = (renderCell.TextLeft + box.Left) * pointsPerDot,
            Y = (renderCell.TextTop + box.Top) * pointsPerDot,
            Width = (box.Right - box.Left) * pointsPerDot,
            Height = (box.Bottom - box.Top) * pointsPerDot
        };

    //--------------------------------------------------------------------------------
    // Border
    //--------------------------------------------------------------------------------

    private static void DrawBorders(PdfPageCanvas page, ReportSheet sourceSheet, ReadOnlySpan<PdfCellRenderInfo> cells, Dictionary<LineKey, (ReportLine Line, ReportBorder Border)> collectedLines, Dictionary<PointKey, Junction> junctions, in InlineArray14<BorderShape> shapes)
    {
        collectedLines.Clear();
        collectedLines.EnsureCapacity(EstimateBorderSegments(cells));

        foreach (ref readonly var renderCell in cells)
        {
            if (renderCell.IsOverflowText)
            {
                continue;
            }

            var sourceCell = renderCell.Cell;
            var borders = sourceCell.Merge is null ? sourceCell.Style.Borders : ResolveMergedBorders(sourceSheet, sourceCell);
            var b = renderCell.OuterBounds;
            CollectBorderSide(borders.Top, renderCell.CutSides.HasFlag(PdfCellSides.Top), new ReportLine { X1 = b.X, Y1 = b.Y, X2 = b.Right, Y2 = b.Y }, collectedLines);
            CollectBorderSide(borders.Right, renderCell.CutSides.HasFlag(PdfCellSides.Right), new ReportLine { X1 = b.Right, Y1 = b.Y, X2 = b.Right, Y2 = b.Bottom }, collectedLines);
            CollectBorderSide(borders.Bottom, renderCell.CutSides.HasFlag(PdfCellSides.Bottom), new ReportLine { X1 = b.Right, Y1 = b.Bottom, X2 = b.X, Y2 = b.Bottom }, collectedLines);
            CollectBorderSide(borders.Left, renderCell.CutSides.HasFlag(PdfCellSides.Left), new ReportLine { X1 = b.X, Y1 = b.Bottom, X2 = b.X, Y2 = b.Y }, collectedLines);
        }

        var colors = default(InlineArray14<string?>);
        CollectJunctions(junctions, collectedLines, ref colors);

        // Stable by priority (same order as a stable sort of the insertion order)
        for (var priority = MinBorderPriority; priority <= MaxBorderPriority; priority++)
        {
            if (colors[priority] is not { } color)
            {
                continue;
            }

            foreach (var (line, border) in collectedLines.Values)
            {
                if (GetBorderPriority(border.Style) == priority)
                {
                    DrawBorderLine(page, border, line, color.Length > 0, junctions, shapes);
                }
            }
        }
    }

    private static int EstimateBorderSegments(ReadOnlySpan<PdfCellRenderInfo> cells)
    {
        var sides = 0;
        foreach (ref readonly var renderCell in cells)
        {
            var borders = renderCell.Cell.Style.Borders;
            sides += (borders.Top.Style != BorderLineStyle.None ? 1 : 0) +
                (borders.Right.Style != BorderLineStyle.None ? 1 : 0) +
                (borders.Bottom.Style != BorderLineStyle.None ? 1 : 0) +
                (borders.Left.Style != BorderLineStyle.None ? 1 : 0);
        }

        return sides / 2;
    }

    private static void CollectBorderSide(ReportBorder border, bool isCut, ReportLine line, Dictionary<LineKey, (ReportLine Line, ReportBorder Border)> collectedLines)
    {
        if (isCut || (border.Style == BorderLineStyle.None))
        {
            return;
        }

        ref var entry = ref CollectionsMarshal.GetValueRefOrAddDefault(collectedLines, LineKey.Create(line), out var exists);
        if (exists && !IsDominant(border, entry.Border))
        {
            return;
        }

        entry = (line, border);
    }

    private static bool IsDominant(ReportBorder border, ReportBorder current)
    {
        var difference = GetBorderPriority(border.Style) - GetBorderPriority(current.Style);
        return (difference > 0) || ((difference == 0) && (border.ColorHex != current.ColorHex) && (GetColorWeight(border.ColorHex) < GetColorWeight(current.ColorHex)));
    }

    private static int GetColorWeight(string colorHex)
    {
        var color = ToColor(colorHex);
        return (((2 * color.R) + (5 * color.G) + color.B) << 16) - (color.B << 8) - color.G;
    }

    private static void CollectJunctions(Dictionary<PointKey, Junction> junctions, Dictionary<LineKey, (ReportLine Line, ReportBorder Border)> collectedLines, ref InlineArray14<string?> colors)
    {
        junctions.Clear();
        junctions.EnsureCapacity(collectedLines.Count);
        foreach (var (line, border) in collectedLines.Values)
        {
            var (from, to) = GetEnds(line);
            if (IsHorizontal(line))
            {
                SetArm(ref GetJunction(junctions, from, line.Y1).Right, new BorderArm(border.Style, to));
                SetArm(ref GetJunction(junctions, to, line.Y1).Left, new BorderArm(border.Style, from));
            }
            else
            {
                SetArm(ref GetJunction(junctions, line.X1, from).Down, new BorderArm(border.Style, to));
                SetArm(ref GetJunction(junctions, line.X1, to).Up, new BorderArm(border.Style, from));
            }

            ref var color = ref colors[GetBorderPriority(border.Style)];
            color = (color is null) || (color == border.ColorHex) ? border.ColorHex : string.Empty;
        }
    }

    private static (double From, double To) GetEnds(ReportLine line) =>
        IsHorizontal(line)
            ? (Math.Min(line.X1, line.X2), Math.Max(line.X1, line.X2))
            : (Math.Min(line.Y1, line.Y2), Math.Max(line.Y1, line.Y2));

    private static ref Junction GetJunction(Dictionary<PointKey, Junction> junctions, double x, double y) =>
        ref CollectionsMarshal.GetValueRefOrAddDefault(junctions, PointKey.Create(x, y), out _);

    private static void SetArm(ref BorderArm arm, BorderArm candidate)
    {
        // Overlapping segments (merged cells) keep the one drawn on top
        if ((arm.Style == BorderLineStyle.None) || (GetBorderPriority(arm.Style) < GetBorderPriority(candidate.Style)))
        {
            arm = candidate;
        }
    }

    private static void DrawBorderLine(PdfPageCanvas page, ReportBorder border, ReportLine line, bool canJoin, Dictionary<PointKey, Junction> junctions, in InlineArray14<BorderShape> shapes)
    {
        var (width, offset) = shapes[(int)border.Style];
        if (canJoin && (border.Style != BorderLineStyle.Double) && !TryJoinLines(ref line, width, junctions, shapes))
        {
            return;
        }

        var color = ToColor(border.ColorHex);
        ref var start = ref GetJunction(junctions, line.X1, line.Y1);
        ref var end = ref GetJunction(junctions, line.X2, line.Y2);
        if (border.Style == BorderLineStyle.Double)
        {
            DrawSolidBorder(page, color, width, ResolveStroke(line, start, end, -offset, width, shapes));
            DrawSolidBorder(page, color, width, ResolveStroke(line, start, end, offset, width, shapes));
            return;
        }

        var stroke = ResolveStroke(line, start, end, 0d, width, shapes);
        var pattern = GetBorderPattern(border.Style);
        if (pattern.IsEmpty)
        {
            DrawSolidBorder(page, color, width, stroke);
        }
        else if (width > 0d)
        {
            DrawPatternBorder(page, color, width, stroke, pattern, border.Style == BorderLineStyle.SlantDashDot);
        }
    }

    private static bool TryJoinLines(ref ReportLine line, double width, Dictionary<PointKey, Junction> junctions, in InlineArray14<BorderShape> shapes)
    {
        var isHorizontal = IsHorizontal(line);
        var (from, to) = GetEnds(line);
        if (TryGetNextEnd(FindJunction(line, from), from, shapes, out _, out var next) && IsSamePosition(next, to))
        {
            return false;
        }

        var start = from;
        while (TryGetNextEnd(FindJunction(line, to), to, shapes, out var previous, out next) && IsSamePosition(previous, start))
        {
            (start, to) = (to, next);
        }

        line = isHorizontal ? line with { X1 = from, X2 = to } : line with { Y1 = from, Y2 = to };
        return true;

        ref Junction FindJunction(in ReportLine source, double position) =>
            ref isHorizontal ? ref GetJunction(junctions, position, source.Y1) : ref GetJunction(junctions, source.X1, position);

        bool TryGetNextEnd(in Junction junction, double position, in InlineArray14<BorderShape> lineShapes, out double previousEnd, out double nextEnd)
        {
            var (before, after, negative, positive) = isHorizontal ? (junction.Left, junction.Right, junction.Up, junction.Down) : (junction.Up, junction.Down, junction.Left, junction.Right);
            (previousEnd, nextEnd) = (before.End, after.End);
            return (before.Style == after.Style) && (nextEnd > position) && (ResolveExtension(negative, positive, 0d, width / 2d, lineShapes) >= 0d);
        }
    }

    private static bool IsSamePosition(double x, double y) =>
        RoundPosition(x).Equals(RoundPosition(y));

    private static double RoundPosition(double value) =>
        Math.Round(value, 4);

    private static ReportLine ResolveStroke(ReportLine line, in Junction start, in Junction end, double offset, double width, in InlineArray14<BorderShape> shapes)
    {
        var halfWidth = width / 2d;
        if (IsHorizontal(line))
        {
            var (x1, x2) = Extend(line.X1, line.X2, ResolveExtension(start.Up, start.Down, offset, halfWidth, shapes), ResolveExtension(end.Up, end.Down, offset, halfWidth, shapes));
            return new ReportLine { X1 = x1, Y1 = line.Y1 + offset, X2 = x2, Y2 = line.Y2 + offset };
        }

        var (y1, y2) = Extend(line.Y1, line.Y2, ResolveExtension(start.Left, start.Right, offset, halfWidth, shapes), ResolveExtension(end.Left, end.Right, offset, halfWidth, shapes));
        return new ReportLine { X1 = line.X1 + offset, Y1 = y1, X2 = line.X2 + offset, Y2 = y2 };
    }

    private static double ResolveExtension(BorderArm negative, BorderArm positive, double offset, double halfWidth, in InlineArray14<BorderShape> shapes)
    {
        var negativeShape = shapes[(int)negative.Style];
        var positiveShape = shapes[(int)positive.Style];
        var extension = Double.NegativeInfinity;
        if ((offset - halfWidth) <= 0)
        {
            extension = negative.Style == BorderLineStyle.None ? positiveShape.HalfExtent : negativeShape.InnerReach;
        }

        if ((offset + halfWidth) >= 0)
        {
            extension = Math.Max(extension, positive.Style == BorderLineStyle.None ? negativeShape.HalfExtent : positiveShape.InnerReach);
        }

        return extension;
    }

    private static (double From, double To) Extend(double from, double to, double fromExtension, double toExtension)
    {
        var direction = to >= from ? 1d : -1d;
        var extendedFrom = from - (direction * fromExtension);
        var extendedTo = to + (direction * toExtension);
        return ((extendedTo - extendedFrom) * direction) >= 0 ? (extendedFrom, extendedTo) : (extendedFrom, extendedFrom);
    }

    private static bool IsHorizontal(ReportLine line) =>
        Math.Abs(line.Y1 - line.Y2) < RenderConstants.StraightLineTolerance;

    private static void DrawSolidBorder(PdfPageCanvas page, PdfColor color, double width, ReportLine line)
    {
        if (IsHorizontal(line))
        {
            page.FillRect(color, Math.Min(line.X1, line.X2), line.Y1 - (width / 2d), Math.Abs(line.X2 - line.X1), width);
            return;
        }

        page.FillRect(color, line.X1 - (width / 2d), Math.Min(line.Y1, line.Y2), width, Math.Abs(line.Y2 - line.Y1));
    }

    private static void DrawPatternBorder(PdfPageCanvas page, PdfColor color, double width, ReportLine line, ReadOnlySpan<double> pattern, bool isSlanted)
    {
        var isHorizontal = IsHorizontal(line);
        var (from, to) = GetEnds(line);
        if (isSlanted)
        {
            page.Save();
            if (isHorizontal)
            {
                page.ClipRect(from, line.Y1 - (width / 2d), to - from, width);
            }
            else
            {
                page.ClipRect(line.X1 - (width / 2d), from, width, to - from);
            }

            page.Slant(isHorizontal, line.X1, line.Y1);
        }

        var period = 0d;
        foreach (var length in pattern)
        {
            period += length * width;
        }

        var phase = ((from % period) + period) % period;
        if (isHorizontal)
        {
            page.StrokeLine(color, width, pattern, phase, from, line.Y1, to, line.Y1);
        }
        else
        {
            page.StrokeLine(color, width, pattern, phase, line.X1, from, line.X1, to);
        }

        if (isSlanted)
        {
            page.Restore();
        }
    }

    //--------------------------------------------------------------------------------
    // Image
    //--------------------------------------------------------------------------------

    private static void DrawImages(PdfPageCanvas page, PdfDocumentWriter writer, PdfImageCache cache, string sheetName, IEnumerable<PdfImageRenderInfo> images, ReportRenderOption renderOption)
    {
        foreach (var image in images)
        {
            if (image.ImageBytes.IsEmpty)
            {
                continue;
            }

            try
            {
                if (!cache.TryGet(image.ImageBytes, out var pdfImage))
                {
                    pdfImage = AddImage(writer, image.ImageBytes, renderOption);
                    cache.Add(image.ImageBytes, pdfImage);
                }

                var bounds = ResolveImageBounds(image, pdfImage.Width, pdfImage.Height);
                if (image.ClipBounds is { } clip)
                {
                    page.Save();
                    page.ClipRect(clip.X, clip.Y, clip.Width, clip.Height);
                    page.DrawImage(pdfImage.Id, bounds.X, bounds.Y, bounds.Width, bounds.Height);
                    page.Restore();
                }
                else
                {
                    page.DrawImage(pdfImage.Id, bounds.X, bounds.Y, bounds.Width, bounds.Height);
                }
            }
            catch (Exception ex) when (ex is InvalidOperationException or ArgumentException or NotSupportedException or InvalidDataException)
            {
                renderOption.OnRenderWarning?.Invoke(new ReportRenderWarning
                {
                    Kind = ReportRenderWarningKind.ImageDecodeFailed,
                    SheetName = sheetName,
                    Source = image.Name,
                    Message = $"Failed to decode image. name=[{image.Name}]",
                    Exception = ex
                });
            }
        }
    }

    private static PdfImage AddImage(PdfDocumentWriter writer, ReadOnlyMemory<byte> bytes, ReportRenderOption renderOption)
    {
        try
        {
            return PdfImageWriter.Write(writer, bytes.Span);
        }
        catch (Exception ex) when ((ex is NotSupportedException or InvalidDataException) && (renderOption.ImageConverter is not null))
        {
            // Formats outside the built-in decoders (e.g. WebP) can be converted by the caller
            var converted = renderOption.ImageConverter(bytes) ?? throw new NotSupportedException("Image converter returned no image.", ex);
            return PdfImageWriter.Write(writer, converted.Span);
        }
    }

    private static ReportRect ResolveImageBounds(PdfImageRenderInfo image, int width, int height)
    {
        var bounds = image.Bounds;
        if ((image.Fit != ReportImageFit.Contain) || (width <= 0) || (height <= 0))
        {
            return bounds;
        }

        var scale = Math.Min(bounds.Width / width, bounds.Height / height);
        return new ReportRect
        {
            X = bounds.X + ((bounds.Width - (width * scale)) / 2d),
            Y = bounds.Y + ((bounds.Height - (height * scale)) / 2d),
            Width = width * scale,
            Height = height * scale
        };
    }

    //--------------------------------------------------------------------------------
    // Color / Style helpers
    //--------------------------------------------------------------------------------

    internal static PdfColor ToColor(string colorHex)
    {
        if (String.IsNullOrWhiteSpace(colorHex))
        {
            return default;
        }

        var hex = colorHex.AsSpan().Trim().TrimStart('#');
        if (hex.Length == 8)
        {
            return new PdfColor(
                Byte.Parse(hex[..2], NumberStyles.HexNumber, CultureInfo.InvariantCulture),
                Byte.Parse(hex.Slice(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture),
                Byte.Parse(hex.Slice(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture),
                Byte.Parse(hex.Slice(6, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture));
        }

        return PdfColor.Black;
    }

    private static bool IsTransparentColor(string colorHex)
    {
        if (String.IsNullOrWhiteSpace(colorHex))
        {
            return true;
        }

        var trimmed = colorHex.AsSpan().Trim();
        return (trimmed[0] == '#' ? trimmed[1..] : trimmed).StartsWith("00", StringComparison.Ordinal);
    }

    private static InlineArray14<BorderShape> CreateBorderShapes(ReportRenderOption renderOption, double scale)
    {
        var shapes = default(InlineArray14<BorderShape>);
        for (var i = 0; i < BorderStyleCount; i++)
        {
            shapes[i] = ResolveBorderShape((BorderLineStyle)i, renderOption, scale);
        }

        return shapes;
    }

    private static double ResolveBorderWidth(BorderLineStyle style, ReportRenderOption renderOption, double scale) =>
        style switch
        {
            BorderLineStyle.None => 0d,
            BorderLineStyle.Hair => renderOption.HairBorderWidth / scale,
            BorderLineStyle.Thick => renderOption.ThickBorderWidth,
            BorderLineStyle.Medium or BorderLineStyle.MediumDashed or BorderLineStyle.MediumDashDot or BorderLineStyle.MediumDashDotDot or BorderLineStyle.SlantDashDot => renderOption.MediumBorderWidth,
            _ => renderOption.NormalBorderWidth
        };

    private static BorderShape ResolveBorderShape(BorderLineStyle style, ReportRenderOption renderOption, double scale)
    {
        var width = ResolveBorderWidth(style, renderOption, scale);
        return style == BorderLineStyle.Double
            ? new BorderShape(width, Math.Max(RenderConstants.MinimumDoubleBorderGap, width * RenderConstants.DoubleBorderGapWidthMultiplier) / 2d)
            : new BorderShape(width, 0d);
    }

    private static ReadOnlySpan<double> GetBorderPattern(BorderLineStyle style) =>
        style switch
        {
            BorderLineStyle.Dotted => [0.5d, 0.5d],
            BorderLineStyle.Dashed => [3d, 1d],
            BorderLineStyle.DashDot => [9d, 3d, 3d, 3d],
            BorderLineStyle.DashDotDot => [9d, 3d, 3d, 3d, 3d, 3d],
            BorderLineStyle.MediumDashed => [4.5d, 1.5d],
            BorderLineStyle.MediumDashDot or BorderLineStyle.SlantDashDot => [4.5d, 1.5d, 1.5d, 1.5d],
            BorderLineStyle.MediumDashDotDot => [4.5d, 1.5d, 1.5d, 1.5d, 1.5d, 1.5d],
            _ => []
        };

    //--------------------------------------------------------------------------------
    // Merged borders
    //--------------------------------------------------------------------------------

    private static ReportBorders ResolveMergedBorders(ReportSheet sourceSheet, ReportCell ownerCell)
    {
        var mergeInfo = ownerCell.Merge ?? throw new InvalidOperationException("Merged border resolution requires merge info.");
        var mergedCells = CollectMergedCells(sourceSheet, mergeInfo.Range);

        return new ReportBorders
        {
            Top = ResolveMergedBorder(mergedCells, mergeInfo.Range.StartRow, mergeInfo.Range.StartColumn, mergeInfo.Range.EndColumn, static c => c.Row, static c => c.Column, static c => c.Style.Borders.Top),
            Right = ResolveMergedBorder(mergedCells, mergeInfo.Range.EndColumn, mergeInfo.Range.StartRow, mergeInfo.Range.EndRow, static c => c.Column, static c => c.Row, static c => c.Style.Borders.Right),
            Bottom = ResolveMergedBorder(mergedCells, mergeInfo.Range.EndRow, mergeInfo.Range.StartColumn, mergeInfo.Range.EndColumn, static c => c.Row, static c => c.Column, static c => c.Style.Borders.Bottom),
            Left = ResolveMergedBorder(mergedCells, mergeInfo.Range.StartColumn, mergeInfo.Range.StartRow, mergeInfo.Range.EndRow, static c => c.Column, static c => c.Row, static c => c.Style.Borders.Left)
        };
    }

    private static List<ReportCell> CollectMergedCells(ReportSheet sheet, ReportRange range)
    {
        if (!sheet.IsCellOrderSorted)
        {
            return sheet.Cells.Where(cell => range.Contains(cell.Row, cell.Column)).ToList();
        }

        // Cells are in (row, column) order, so walking the range through the index yields the same sequence
        var result = new List<ReportCell>();
        var lastRow = Math.Min(range.EndRow, sheet.Cells[^1].Row);
        for (var row = range.StartRow; row <= lastRow; row++)
        {
            for (var column = range.StartColumn; column <= range.EndColumn; column++)
            {
                if (sheet.FindCell(row, column) is { } cell)
                {
                    result.Add(cell);
                }
            }
        }

        return result;
    }

    private static ReportBorder ResolveMergedBorder(
        IEnumerable<ReportCell> mergedCells,
        int fixedIndex,
        int rangeStart,
        int rangeEnd,
        Func<ReportCell, int> fixedSelector,
        Func<ReportCell, int> rangeSelector,
        Func<ReportCell, ReportBorder> borderSelector)
    {
        ReportBorder? bestBorder = null;
        foreach (var cell in mergedCells.Where(cell => (fixedSelector(cell) == fixedIndex) && (rangeSelector(cell) >= rangeStart) && (rangeSelector(cell) <= rangeEnd)))
        {
            var border = borderSelector(cell);
            if ((bestBorder is null) || (GetBorderPriority(border.Style) > GetBorderPriority(bestBorder.Style)))
            {
                bestBorder = border;
            }
        }

        return bestBorder ?? new ReportBorder();
    }

    private const int BorderStyleCount = 14;

    private const int MinBorderPriority = 1;

    private const int MaxBorderPriority = 13;

    private static int GetBorderPriority(BorderLineStyle style) =>
        style switch
        {
            BorderLineStyle.Double => 13,
            BorderLineStyle.Thick => 12,
            BorderLineStyle.Medium => 11,
            BorderLineStyle.MediumDashed => 10,
            BorderLineStyle.MediumDashDot => 9,
            BorderLineStyle.SlantDashDot => 8,
            BorderLineStyle.MediumDashDotDot => 7,
            BorderLineStyle.Thin => 6,
            BorderLineStyle.Dashed => 5,
            BorderLineStyle.Dotted => 4,
            BorderLineStyle.DashDot => 3,
            BorderLineStyle.DashDotDot => 2,
            BorderLineStyle.Hair => 1,
            _ => 0
        };

    private readonly record struct LineKey(long Left, long Top, long Right, long Bottom)
    {
        public static LineKey Create(ReportLine line) =>
            new(
                BitConverter.DoubleToInt64Bits(RoundPosition(Math.Min(line.X1, line.X2))),
                BitConverter.DoubleToInt64Bits(RoundPosition(Math.Min(line.Y1, line.Y2))),
                BitConverter.DoubleToInt64Bits(RoundPosition(Math.Max(line.X1, line.X2))),
                BitConverter.DoubleToInt64Bits(RoundPosition(Math.Max(line.Y1, line.Y2))));
    }

    private readonly record struct PointKey(long X, long Y)
    {
        public static PointKey Create(double x, double y) =>
            new(BitConverter.DoubleToInt64Bits(RoundPosition(x)), BitConverter.DoubleToInt64Bits(RoundPosition(y)));
    }

    private readonly record struct BorderShape(double Width, double Offset)
    {
        // From the center line to the outer edge
        public double HalfExtent => Offset + (Width / 2d);

        // Past the center line to the far edge of the nearest stroke, where a line ending inside this one stops
        public double InnerReach => (Width / 2d) - Offset;
    }

    private readonly record struct BorderArm(BorderLineStyle Style, double End);

    private struct Junction
    {
        public BorderArm Left;
        public BorderArm Up;
        public BorderArm Right;
        public BorderArm Down;
    }
}
