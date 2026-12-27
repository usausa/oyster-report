namespace OysterReport.Internal;

using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;

using OysterReport.Internal.OpenXml;
using OysterReport.Internal.Pdf;

internal sealed class CellTextLayout : IDisposable
{
    public const int Origin = 4;

    private const int WidthReserve = 6;
    private const int ShrinkReserve = 8;
    private const int FillReserve = 8;
    private const int VerticalWrapReserve = 1;
    private const int StackReserve = 2;
    private const int MergedReserve = 8;
    private const int CenterReachReserve = 3;
    private const int ContinuousWidth = 5;

    private readonly CellTextStyles styles;
    private readonly RowBaseline baselines;
    private readonly double minUnderlineWidth;
    private readonly double minStrikeoutWidth;

    private readonly PooledList<TextLine> lines = new();
    private readonly PooledList<CellTextRun> runs = new();
    private readonly PooledList<TextBox> rules = new();

    private int runStart;
    private int ruleStart;
    private bool hasMissingGlyph;

    private ReadOnlySpan<CellTextRun> CurrentRuns => runs.Items[runStart..];

    public CellTextLayout(CellTextStyles styles, RowBaseline baselines, ReportRenderOption renderOption)
    {
        this.styles = styles;
        this.baselines = baselines;
        minUnderlineWidth = PrintUnits.ToExactDots(renderOption.UnderlineWidth) * styles.ScalePercent / PrintUnits.FullScalePercent;
        minStrikeoutWidth = PrintUnits.ToExactDots(renderOption.StrikeoutWidth) * styles.ScalePercent / PrintUnits.FullScalePercent;
    }

    public void Dispose()
    {
        lines.Dispose();
        runs.Dispose();
        rules.Dispose();
    }

    //--------------------------------------------------------------------------------
    // Text
    //--------------------------------------------------------------------------------

    public CellText? Create(ReportCell cell, int width, int height)
    {
        if (!cell.HasText)
        {
            return null;
        }

        runStart = runs.Count;
        ruleStart = rules.Count;
        var block = new TextBlock(cell, styles.Resolve(cell.Style), width, height);
        return cell.Style.Alignment.Direction switch
        {
            TextDirection.Horizontal => block.IsValue ? CreateValue(block) : CreateText(block),
            TextDirection.Stacked => CreateStacked(block),
            _ => CreateRotated(block)
        };
    }

    private static bool IsValueKind(CellValueKind kind) => kind != CellValueKind.Text;

    private static bool IsNumberKind(CellValueKind kind) => kind is CellValueKind.Number or CellValueKind.DateTime or CellValueKind.TimeSpan;

    public static HorizontalAlignment ResolveHorizontal(ReportCell cell)
    {
        var alignment = cell.Style.Alignment;
        if (alignment.Horizontal != HorizontalAlignment.General)
        {
            return alignment.Horizontal;
        }

        return cell.Value.Kind switch
        {
            CellValueKind.Boolean or CellValueKind.Error => HorizontalAlignment.Center,
            CellValueKind.Text => HorizontalAlignment.Left,
            _ => cell.Style.IsTextFormat ? HorizontalAlignment.Left : HorizontalAlignment.Right
        };
    }

    public static bool WrapsText(ReportCell cell) =>
        cell.Style.WrapText ||
        (cell.Style.Alignment.Horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed) ||
        (cell.Style.Alignment.Vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed) ||
        (cell.Value.IsAssigned && cell.DisplayText.Contains('\n', StringComparison.Ordinal));

    public static bool CanOverflow(ReportCell cell) =>
        (cell.Merge is null) && !IsValueKind(cell.Value.Kind) && (cell.Style.Alignment is { Direction: TextDirection.Horizontal, ShrinkToFit: false }) && !WrapsText(cell);

    public static bool IsCenteredAcross(ReportCell cell) =>
        (cell.Merge is null) && (cell.Style.Alignment is { Direction: TextDirection.Horizontal, Horizontal: HorizontalAlignment.CenterContinuous });

    public static int ResolveEndColumn(IReadOnlyList<ReportCell> cells, int index, int end)
    {
        var column = cells[index].Column;
        if ((cells[index].Merge is null) && (cells[index].Style.Alignment.Horizontal == HorizontalAlignment.CenterContinuous))
        {
            for (var i = index + 1; (i < end) && (cells[i].Column == column + 1) && IsContinued(cells[i]); i++)
            {
                column++;
            }
        }

        return column;
    }

    private static bool IsContinued(ReportCell cell) =>
        (cell.Merge is null) && (cell.Value.Kind == CellValueKind.Blank) && (cell.Style.Alignment.Horizontal == HorizontalAlignment.CenterContinuous);

    public static double MeasureReach(ReportCell cell, CellTextStyle style, int width)
    {
        var textWidth = MeasureText(cell, style.Font, cell.Value.LayoutText ?? cell.DisplayText) + style.Font.Overhang;
        return ResolveHorizontal(cell) switch
        {
            HorizontalAlignment.Left => style.Padding + style.Indent + textWidth,
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => (width + textWidth + style.Padding - CenterReachReserve) / 2d,
            _ => width
        };
    }

    private CellText? CreateText(in TextBlock block)
    {
        var horizontal = ResolveHorizontal(block.Cell);
        var text = ResolveMarkedText(block.Cell);
        if (HasMarks(block.Cell, text))
        {
            if (!IsValueKind(block.Cell.Value.Kind) && !FitsFill(block, text, block.LineWidth))
            {
                return CreateOverflow(block, block.LineWidth);
            }

            if (!block.IsWrapped && (block.CanFill || (horizontal != HorizontalAlignment.Fill)))
            {
                return CreateMarked(block, text, horizontal);
            }

            horizontal = ResolveFilledHorizontal(block.Cell, text, horizontal);
            text = ExpandMarks(block, text, ResolveWrapWidth(block, horizontal));
        }

        if (horizontal == HorizontalAlignment.Fill)
        {
            return CreateFilled(block, text);
        }

        return block.IsWrapped ? CreateWrapped(block, text, horizontal) : CreateLine(block, text, horizontal, true);
    }

    private CellText CreateLine(TextBlock block, string text, HorizontalAlignment horizontal, bool canOverflow)
    {
        canOverflow = canOverflow && !block.CanShrink && (block.Cell.Merge is null);
        var baseline = ResolveLineBaseline(ref block, text);
        var length = block.Cell.Value.IsRichText ? TextBreaker.TrimEnd(text, 0, text.Length) : text.Length;
        var extent = block.Font.Measure(text.AsSpan(0, length));
        var x = ResolveLeft(block, horizontal, extent.Width);
        runs.Add(new CellTextRun(0, length, x, baseline, extent.Width) { Spacing = extent.Spacing });
        return CreateResult(block, text, extent.HasMissingGlyph, canOverflow ? horizontal : null);
    }

    private static int ResolveLeft(in TextBlock block, HorizontalAlignment horizontal, int textWidth)
    {
        var rest = block.Width - textWidth - block.Font.Overhang;
        return horizontal switch
        {
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => Origin + (rest / 2) - block.Indent,
            HorizontalAlignment.Right => rest - block.Padding - Origin - block.Indent,
            _ => Origin + block.Padding + block.Indent
        };
    }

    private double ResolveBaseline(in TextBlock block) =>
        ResolveBaseline(block, block.IsWrapped || block.Cell.Value.IsRichText ? block.InnerHeight : block.Height);

    private double ResolveBaseline(in TextBlock block, int height)
    {
        var line = block.Font.Line;
        return block.Cell.Style.Alignment.Vertical switch
        {
            VerticalAlignment.Top or VerticalAlignment.Justify => Origin + line.Baseline,
            VerticalAlignment.Center or VerticalAlignment.Distributed => Origin + line.Baseline + GetHalf(block.InnerHeight - line.Height),
            _ => ResolveBottomBaseline(block, height)
        };
    }

    private static int GetHalf(int length) => length / 2;

    private double ResolveBottomBaseline(in TextBlock block, int height)
    {
        var baseline = block.Height + Origin - baselines.GetOffset(block.Cell.Row);
        return block.Cell.Merge is null ? baseline : Math.Min(baseline, height + Origin - block.LineLow);
    }

    private CellText CreateResult(in TextBlock block, string text, bool hasMissing, HorizontalAlignment? overflow, bool hasHiddenLine = false)
    {
        AddRules(block, text);
        return new CellText(block.Font, text, block.Cell.Style.Alignment.Direction, runs.GetRange(runStart), rules.GetRange(ruleStart))
        {
            Width = block.Width,
            Height = block.Height,
            OverflowsLeft = overflow is HorizontalAlignment.Right or HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous,
            OverflowsRight = overflow is HorizontalAlignment.Left or HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous,
            HasHiddenLine = hasHiddenLine,
            HasMissingGlyph = hasMissing
        };
    }

    //--------------------------------------------------------------------------------
    // Shrink
    //--------------------------------------------------------------------------------

    private double ResolveLineBaseline(ref TextBlock block, string text)
    {
        var baseline = ResolveBaseline(block);
        if (!block.CanShrink)
        {
            return baseline;
        }

        block = Shrink(block, text, block.Width, block.Cell.Style.Alignment.Horizontal == HorizontalAlignment.CenterContinuous ? 1 : 2);
        return block.Cell.Value.IsRichText ? baseline : ResolveBaseline(block);
    }

    private TextBlock Shrink(in TextBlock block, string text, int length, int paddingCount)
    {
        length -= ShrinkReserve + block.Indent;
        var available = Math.Max(0, length - (paddingCount * (block.Padding + block.Font.Overhang)));
        var width = MeasureText(block.Cell, block.Font, text);
        if (width <= available)
        {
            return block;
        }

        var percent = Math.Max(1, (int)((long)styles.ScalePercent * available / width));
        for (var step = block.IsValue ? 2 : 1; ; step++)
        {
            var style = styles.Create(block.Cell.Style, percent);
            if ((percent == 1) || (MeasureText(block.Cell, style.Font, text) <= length - (paddingCount * (style.Padding + style.Font.Overhang))))
            {
                return block with { Font = style.Font, Padding = style.Padding };
            }

            percent = Math.Max(1, percent - step);
        }
    }

    //--------------------------------------------------------------------------------
    // Fill
    //--------------------------------------------------------------------------------

    private CellText CreateFilled(in TextBlock block, string text)
    {
        var extent = block.Font.Measure(text);
        var available = block.Width - block.Padding - block.Font.Overhang - block.Indent - FillReserve;
        var count = extent.Width > 0 ? available / (extent.Width + block.Indent) : 1;
        if (count > 1)
        {
            text = Repeat(text, count);
            extent = block.Font.Measure(text);
        }

        runs.Add(new CellTextRun(0, text.Length, Origin + block.Padding + block.Indent, ResolveBaseline(block), extent.Width) { Spacing = extent.Spacing });
        return CreateResult(block, text, extent.HasMissingGlyph, null);
    }

    private static string Repeat(string text, int count) =>
        String.Create(text.Length * count, text, static (destination, value) =>
        {
            for (; !destination.IsEmpty; destination = destination[value.Length..])
            {
                value.CopyTo(destination);
            }
        });

    //--------------------------------------------------------------------------------
    // Wrap
    //--------------------------------------------------------------------------------

    private CellText CreateWrapped(in TextBlock block, string text, HorizontalAlignment horizontal)
    {
        var font = block.Font;
        var (left, right) = ResolveWrapRange(block, horizontal);
        var hasMissing = TextBreaker.Break(text, right - left, font, lines);
        var count = Math.Min(lines.Count, Math.Max(1, (block.Height + font.LinePitch - 1) / font.LinePitch));
        var spacing = 0d;
        var baseline = ResolveFirstBaseline(block, count, ref spacing);
        for (var i = 0; i < count; i++)
        {
            var line = lines[i];
            var y = baseline + (i * (font.LinePitch + spacing));
            if (line.Length > 0)
            {
                AddLine(block, text, line, horizontal, left, right, y);
            }
        }

        if (runs.Count == runStart)
        {
            runs.Add(new CellTextRun(0, 0, left, baseline, 0d));
        }

        return CreateResult(block, text, hasMissing, null, HasHiddenLine(count));
    }

    private bool HasHiddenLine(int visibleCount)
    {
        foreach (ref readonly var line in lines.Items[visibleCount..])
        {
            if (line.Length > 0)
            {
                return true;
            }
        }

        return false;
    }

    private static (int Left, int Right) ResolveWrapRange(in TextBlock block, HorizontalAlignment horizontal)
    {
        var left = Origin + block.Padding;
        var right = left + ResolveBoxWidth(block, horizontal) - block.Font.Overhang;
        return horizontal switch
        {
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous or HorizontalAlignment.Justify or HorizontalAlignment.Distributed => (left + block.Indent, right - block.Indent),
            HorizontalAlignment.Right => (left, right - block.Indent),
            _ => (left + block.Indent, right)
        };
    }

    private static int ResolveWrapWidth(in TextBlock block, HorizontalAlignment horizontal)
    {
        var (left, right) = ResolveWrapRange(block, horizontal);
        return right - left;
    }

    private static int ResolveBoxWidth(in TextBlock block, HorizontalAlignment horizontal) =>
        horizontal == HorizontalAlignment.CenterContinuous ? block.AvailableWidth + ContinuousWidth : block.AvailableWidth;

    private double ResolveFirstBaseline(in TextBlock block, int count, ref double spacing)
    {
        var font = block.Font;
        var rest = block.InnerHeight - (count * font.LinePitch);
        var top = Origin + font.LineBaseline;
        switch (block.Cell.Style.Alignment.Vertical)
        {
            case VerticalAlignment.Top:
                return top;
            case VerticalAlignment.Center:
                return top + GetHalf(rest);
            case VerticalAlignment.Justify or VerticalAlignment.Distributed when count > 1:
                spacing = (double)Math.Max(0, rest) / (count - 1);
                return top;
            case VerticalAlignment.Justify:
                return top;
            case VerticalAlignment.Distributed:
                return top + GetHalf(rest);
            default:
                return ResolveBottomBaseline(block, block.InnerHeight) - ((count - 1) * font.LinePitch);
        }
    }

    private void AddLine(in TextBlock block, string text, TextLine line, HorizontalAlignment horizontal, int left, int right, double y)
    {
        var extent = line.Extent;
        switch (horizontal)
        {
            case HorizontalAlignment.Distributed:
            case HorizontalAlignment.Justify when !line.EndsParagraph:
                AddStretchedLine(block, text, line, horizontal == HorizontalAlignment.Distributed, left, right, y, extent);
                return;
            case HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous:
                left += (right - left - extent.Width) / 2;
                break;
            case HorizontalAlignment.Right:
                left = right - extent.Width;
                break;
        }

        runs.Add(new CellTextRun(line.Start, line.Length, left, y, extent.Width) { Spacing = extent.Spacing });
    }

    private void AddStretchedLine(in TextBlock block, string text, TextLine line, bool isDistributed, int left, int right, double y, TextExtent extent)
    {
        var gaps = CountGaps(text, line);
        if (gaps == 0)
        {
            left += isDistributed ? (right - left - extent.Width) / 2 : 0;
            runs.Add(new CellTextRun(line.Start, line.Length, left, y, extent.Width) { Spacing = extent.Spacing });
            return;
        }

        var hasMargin = isDistributed && block.Cell.Style.Alignment.JustifiesLastLine;
        var gap = Math.Max(0d, right - left - extent.Width) / (gaps + (hasMargin ? 2 : 0));
        var x = left + (hasMargin ? gap : 0d);
        var canJoin = !block.Font.HasRule && (block.Cell.Style.Alignment.Direction == TextDirection.Horizontal);
        var start = line.Start;
        while (start < line.End)
        {
            var next = canJoin ? FindJoinedEnd(block.Font, text, start, line.End) : start;
            if (next > start)
            {
                var advance = block.Font.MeasureCharacter(text[start]) + gap;
                var width = (next - start) * advance;
                runs.Add(new CellTextRun(start, next - start, x, y, width - gap) { Spacing = advance - block.Font.FullWidth });
                x += width;
            }
            else
            {
                next = FindGap(text, start + 1, line.End);
                var end = TextBreaker.TrimEnd(text, start, next);
                extent = block.Font.Measure(text.AsSpan(start, end - start));
                runs.Add(new CellTextRun(start, end - start, x, y, extent.Width) { Spacing = extent.Spacing });
                x += extent.Width + (end < next ? block.Font.Measure(text.AsSpan(end, next - end)).Width : 0) + gap;
            }

            start = next;
        }
    }

    private static int FindJoinedEnd(CellFont font, string text, int start, int end)
    {
        var index = start;
        while ((index < end) && font.IsFullWidth(text[index]) && ((index + 1 == end) || TextBreaker.CanStretch(text[index], text[index + 1])))
        {
            index++;
        }

        return index;
    }

    private static int FindGap(string text, int index, int end)
    {
        while ((index < end) && !TextBreaker.CanStretch(text[index - 1], text[index]))
        {
            index++;
        }

        return index;
    }

    private static int CountGaps(string text, TextLine line)
    {
        var count = 0;
        for (var i = line.Start + 1; i < line.End; i++)
        {
            count += TextBreaker.CanStretch(text[i - 1], text[i]) ? 1 : 0;
        }

        return count;
    }

    //--------------------------------------------------------------------------------
    // Value
    //--------------------------------------------------------------------------------

    private CellText? CreateValue(in TextBlock block)
    {
        if (ResolveValueText(block, block.LineWidth) is not { } text)
        {
            return CreateOverflow(block, block.LineWidth);
        }

        var horizontal = ResolveHorizontal(block.Cell);
        var hasMarks = HasMarks(block.Cell, text);
        if (block.IsWrapped && (horizontal != HorizontalAlignment.Fill))
        {
            horizontal = ResolveFilledHorizontal(block.Cell, text, horizontal);
            return CreateBoxedLine(block, hasMarks ? ExpandMarks(block, text, ResolveWrapWidth(block, horizontal)) : text, horizontal);
        }

        if (hasMarks && !block.CanFill && (horizontal == HorizontalAlignment.Fill))
        {
            text = LayoutMarks.Remove(text);
        }
        else if (hasMarks)
        {
            return CreateMarked(block, text, horizontal);
        }

        return horizontal == HorizontalAlignment.Fill ? CreateFilled(block, text) : CreateLine(block, text, horizontal, false);
    }

    private static HorizontalAlignment ResolveFilledHorizontal(ReportCell cell, string markedText, HorizontalAlignment horizontal) =>
        (cell.Style.Alignment.Horizontal == HorizontalAlignment.General) && (horizontal == HorizontalAlignment.Right) && markedText.Contains(LayoutMarks.Fill, StringComparison.Ordinal) ? HorizontalAlignment.Left : horizontal;

    private CellText CreateBoxedLine(in TextBlock block, string text, HorizontalAlignment horizontal)
    {
        var (left, right) = ResolveWrapRange(block, horizontal);
        var hasMissing = SetLine(block.Font, text);
        AddLine(block, text, lines[0], horizontal, left, right, ResolveBaseline(block));
        return CreateResult(block, text, hasMissing, null);
    }

    private bool SetLine(CellFont font, string text)
    {
        var extent = font.Measure(text);
        var length = TextBreaker.TrimEnd(text, 0, text.Length);
        lines.Clear();
        lines.Add(new TextLine(0, length, true) { Extent = length == text.Length ? extent : font.Measure(text.AsSpan(0, length)) });
        return extent.HasMissingGlyph;
    }

    private static string? ResolveValueText(in TextBlock block, int available)
    {
        var text = block.Cell.DisplayText;
        var layoutText = block.Cell.Value.LayoutText;
        if (ReferenceEquals(layoutText, LayoutMarks.OverflowText))
        {
            return null;
        }

        if (block.CanShrink)
        {
            return ResolveMarkedText(block.Cell);
        }

        var generalIndex = layoutText?.IndexOf(LayoutMarks.General, StringComparison.Ordinal) ?? -1;
        if (generalIndex >= 0)
        {
            return ResolveGeneralText(block, text, layoutText!, generalIndex, available);
        }

        text = layoutText ?? text;
        return MeasureText(block.Cell, block.Font, text) <= available - block.Indent ? text : null;
    }

    private static string? ResolveGeneralText(in TextBlock block, string text, string layoutText, int generalIndex, int available)
    {
        var font = block.Font;
        var maxLength = (available - MeasureMarked(font, layoutText)) / font.DigitWidth;
        if ((text.Length - layoutText.Length + 1 <= maxLength) && !LayoutMarks.HasMarks(layoutText) && (font.Measure(text).Width <= available - block.Indent))
        {
            return text;
        }

        var result = WriteGeneralText(layoutText, generalIndex, (double)block.Cell.Value.RawValue!, maxLength);
        return (result is not null) && (MeasureMarked(font, result) <= available - block.Indent) ? result : null;
    }

    private static string? WriteGeneralText(string layoutText, int generalIndex, double value, int maxLength)
    {
        var handler = new DefaultInterpolatedStringHandler(0, 0, CultureInfo.InvariantCulture, stackalloc char[64]);
        handler.AppendFormatted(layoutText.AsSpan(0, generalIndex));
        if (!ExcelNumberWriter.TryWriteGeneral(ref handler, Math.Abs(value), maxLength))
        {
            handler.Clear();
            return null;
        }

        handler.AppendFormatted(layoutText.AsSpan(generalIndex + 1));
        return handler.ToStringAndClear();
    }

    private CellText? CreateOverflow(in TextBlock block, int available)
    {
        if (ResolveOverflowText(block, available) is not { } text)
        {
            return null;
        }

        if (block.Cell.Style.Alignment.Direction != TextDirection.Horizontal)
        {
            return CreateRotatedText(block, block, text, HorizontalAlignment.Center, VerticalAlignment.Center, false);
        }

        return block.IsWrapped
            ? CreateBoxedLine(block with { Indent = 0 }, text, HorizontalAlignment.Center)
            : CreateLine(block with { Indent = 0 }, text, HorizontalAlignment.Center, false);
    }

    private static string? ResolveOverflowText(in TextBlock block, int available)
    {
        var count = Math.Max(0, available) / Math.Max(1, block.Font.MeasureCharacter('#'));
        if (block.Cell.Style.IsTextFormat || (block.Cell.Value.LayoutText is not { } layoutText))
        {
            return count > 0 ? new string('#', count) : null;
        }

        if ((layoutText == LayoutMarks.GeneralText) && (available < block.Font.DigitWidth) && (WriteGeneralText(layoutText, 0, (double)block.Cell.Value.RawValue!, 1) is { } digit))
        {
            return digit;
        }

        count = (layoutText == LayoutMarks.GeneralText) || (layoutText == LayoutMarks.NegativeGeneralText) ? Math.Max(1, count) : count;
        return count > 0 ? new string('#', count) : null;
    }

    //--------------------------------------------------------------------------------
    // Marks
    //--------------------------------------------------------------------------------

    private static string ResolveMarkedText(ReportCell cell)
    {
        if ((cell.Value.LayoutText is not { } layoutText) || ReferenceEquals(layoutText, LayoutMarks.OverflowText))
        {
            return cell.DisplayText;
        }

        var generalIndex = layoutText.IndexOf(LayoutMarks.General, StringComparison.Ordinal);
        if (generalIndex < 0)
        {
            return layoutText;
        }

        if (!LayoutMarks.HasMarks(layoutText))
        {
            return cell.DisplayText;
        }

        var head = layoutText.AsSpan(0, generalIndex);
        var tail = layoutText.AsSpan(generalIndex + 1);
        return String.Concat(head, cell.DisplayText.AsSpan()[LayoutMarks.Remove(head).Length..^LayoutMarks.Remove(tail).Length], tail);
    }

    private static bool HasMarks(ReportCell cell, string text) =>
        (cell.Value.LayoutText is not null) && LayoutMarks.HasMarks(text);

    private static int MeasureText(ReportCell cell, CellFont font, string text) =>
        cell.Value.LayoutText is null ? font.Measure(text).Width : MeasureMarked(font, text);

    private static int MeasureMarked(CellFont font, ReadOnlySpan<char> text)
    {
        if (!LayoutMarks.HasAnyMark(text))
        {
            return font.Measure(text).Width;
        }

        var width = 0;
        for (var i = 0; i < text.Length; i++)
        {
            switch (text[i])
            {
                case LayoutMarks.General:
                    break;
                case LayoutMarks.Fill:
                    i++;
                    break;
                case LayoutMarks.Blank:
                    i++;
                    width += font.MeasureCharacter(text[i]);
                    break;
                default:
                    width += font.MeasureCharacter(text[i]);
                    break;
            }
        }

        return width;
    }

    private CellText? CreateMarked(TextBlock block, string markedText, HorizontalAlignment horizontal)
    {
        var baseline = ResolveLineBaseline(ref block, markedText);
        var font = block.Font;
        var fillIndex = markedText.IndexOf(LayoutMarks.Fill, StringComparison.Ordinal);
        var fill = fillIndex < 0 ? default : markedText[fillIndex + 1];
        var head = fillIndex < 0 ? markedText : markedText.AsSpan(0, fillIndex);
        var tail = fillIndex < 0 ? default : markedText.AsSpan(fillIndex + 2);
        var headWidth = MeasureMarked(font, head);
        var tailWidth = MeasureMarked(font, tail);
        var rest = block.LineWidth - block.Indent - headWidth - tailWidth;
        var count = block.CanFill ? CountFills(font, fill, rest) : 0;
        var isFilled = (fillIndex >= 0) && ((rest >= 0) || !block.CanFill);

        hasMissingGlyph = false;
        var start = 0;
        var fillText = (count > 0) && (fill != ' ') ? new string(fill, count) : string.Empty;
        var alignment = isFilled ? ResolveFilledHorizontal(block.Cell, markedText, horizontal) : horizontal;
        var x = ResolveLeft(block, alignment, headWidth + tailWidth + (count * font.MeasureCharacter(fill)));
        x = AddMarkedRuns(font, head, ref start, x, baseline);
        if (fillIndex >= 0)
        {
            var tailLeft = isFilled && ((count > 0) || !head.IsEmpty) ? block.Width - block.Padding - Origin - tailWidth - ResolveTailIndent(block, markedText, horizontal) : x;
            if (font.HasRule)
            {
                runs.Add(new CellTextRun(0, 0, x, baseline, tailLeft - x));
            }

            if (fillText.Length > 0)
            {
                AddRun(font, fillText, ref start, x, baseline);
            }

            AddMarkedRuns(font, tail, ref start, tailLeft, baseline);
        }

        if (!HasText(CurrentRuns))
        {
            return null;
        }

        var canOverflow = !block.IsValue && !isFilled && !block.CanShrink && (block.Cell.Merge is null);
        return CreateResult(block, ResolveFilledText(block.Cell, markedText, head, fillText, tail), hasMissingGlyph, canOverflow ? horizontal : null);
    }

    private static int ResolveTailIndent(in TextBlock block, string markedText, HorizontalAlignment horizontal) =>
        (horizontal == HorizontalAlignment.Right) && !markedText.Contains(LayoutMarks.Blank, StringComparison.Ordinal) ? block.Indent : 0;

    private static bool HasText(ReadOnlySpan<CellTextRun> values)
    {
        foreach (ref readonly var value in values)
        {
            if (value.Length > 0)
            {
                return true;
            }
        }

        return false;
    }

    private static string ResolveFilledText(ReportCell cell, string markedText, ReadOnlySpan<char> head, string fillText, ReadOnlySpan<char> tail)
    {
        if (fillText.Length > 0)
        {
            return String.Concat(LayoutMarks.Remove(head), fillText, LayoutMarks.Remove(tail));
        }

        return ReferenceEquals(markedText, cell.Value.LayoutText) ? cell.DisplayText : LayoutMarks.Remove(markedText);
    }

    private static int CountFills(CellFont font, char fill, int rest)
    {
        var width = font.MeasureCharacter(fill);
        return width > 0 ? Math.Max(0, rest / width) : 0;
    }

    private int AddMarkedRuns(CellFont font, ReadOnlySpan<char> markedText, ref int start, int x, double baseline)
    {
        while (!markedText.IsEmpty)
        {
            if (markedText[0] is LayoutMarks.Blank or LayoutMarks.Fill)
            {
                if (markedText[0] == LayoutMarks.Blank)
                {
                    x += font.MeasureCharacter(markedText[1]);
                    start++;
                }

                markedText = markedText[2..];
                continue;
            }

            var length = markedText.IndexOfAny(LayoutMarks.Blank, LayoutMarks.Fill);
            length = length < 0 ? markedText.Length : length;
            x = AddRun(font, markedText[..length], ref start, x, baseline);
            markedText = markedText[length..];
        }

        return x;
    }

    private int AddRun(CellFont font, ReadOnlySpan<char> text, ref int start, int x, double baseline)
    {
        var extent = font.Measure(text);
        hasMissingGlyph |= extent.HasMissingGlyph;
        if (font.HasRule || !text.IsWhiteSpace())
        {
            runs.Add(new CellTextRun(start, text.Length, x, baseline, extent.Width) { Spacing = extent.Spacing });
        }

        start += text.Length;
        return x + extent.Width;
    }

    private static bool FitsFill(in TextBlock block, string markedText, int available) =>
        !block.CanFill || (block.Indent > 0) || (markedText.IndexOf(LayoutMarks.Fill, StringComparison.Ordinal) <= 0) || (MeasureMarked(block.Font, markedText) <= available);

    private static string ExpandMarks(in TextBlock block, string markedText, int available)
    {
        var text = LayoutMarks.Remove(markedText);
        var fillIndex = markedText.IndexOf(LayoutMarks.Fill, StringComparison.Ordinal);
        if ((fillIndex < 0) || !block.CanFill)
        {
            return text;
        }

        var fill = markedText[fillIndex + 1];
        var count = (block.Cell.Style.Alignment.Direction == TextDirection.Stacked) && IsNumberKind(block.Cell.Value.Kind)
            ? Math.Max(0, (available / block.Font.Line.Height) - CountStacked(text))
            : CountFills(block.Font, fill, available - block.Font.Measure(text).Width);
        return text.Insert(LayoutMarks.Remove(markedText.AsSpan(0, fillIndex)).Length, new string(fill, count));
    }

    //--------------------------------------------------------------------------------
    // Rotation
    //--------------------------------------------------------------------------------

    private CellText? CreateRotated(in TextBlock block)
    {
        var cell = block.Cell;
        var alignment = cell.Style.Alignment;
        var isUp = alignment.Direction == TextDirection.Up;
        var isValue = block.IsValue;
        var horizontal = alignment.Horizontal switch
        {
            HorizontalAlignment.General when cell.Value.Kind is CellValueKind.Boolean or CellValueKind.Error => HorizontalAlignment.Center,
            HorizontalAlignment.General => isUp ? HorizontalAlignment.Right : HorizontalAlignment.Left,
            _ => alignment.Horizontal
        };

        var available = block.LineHeight;
        var text = isValue ? ResolveValueText(block, available) : ResolveMarkedText(cell);
        if ((text is null) || (!isValue && !FitsFill(block, text, available)))
        {
            return CreateOverflow(block, available);
        }

        text = HasMarks(cell, text) ? ExpandMarks(block, text, available - block.Indent) : text;

        return CreateRotatedText(block, block.CanShrink ? Shrink(block, text, block.Height, 2) : block, text, horizontal, alignment.Vertical, !isValue && block.IsWrapped);
    }

    private CellText CreateRotatedText(in TextBlock block, in TextBlock drawn, string text, HorizontalAlignment horizontal, VerticalAlignment vertical, bool isWrapped)
    {
        var font = drawn.Font;
        var available = block.InnerHeight - (2 * drawn.Padding) - VerticalWrapReserve - font.Overhang;
        var hasMissing = isWrapped ? TextBreaker.Break(text, available, font, lines) : SetLine(font, text);

        var isUp = block.Cell.Style.Alignment.Direction == TextDirection.Up;
        var pitch = block.Font.LinePitch;
        var count = Math.Min(lines.Count, Math.Max(1, (block.AvailableWidth + pitch - 1) / pitch));
        var (left, spacing) = ResolveLines(drawn, horizontal, count, pitch, !isUp);
        left += isUp
            ? block.Font.Line.Baseline - font.Line.Baseline + font.RotatedAscent
            : block.Font.Line.Low - font.Line.Low + font.Descent + font.Ascent - font.RotatedAscent;
        for (var i = 0; i < count; i++)
        {
            var line = lines[i] with { EndsParagraph = lines[i].EndsParagraph || (i == count - 1) };
            AddRotatedLine(drawn, text, line, vertical, isWrapped, left + ((isUp ? i : count - 1 - i) * (pitch + spacing)), available);
        }

        return CreateResult(drawn, text, hasMissing, null, HasHiddenLine(count));
    }

    private static (double Left, double Spacing) ResolveLines(in TextBlock block, HorizontalAlignment horizontal, int count, int pitch, bool startsRight)
    {
        double left = Origin + block.Padding;
        var rest = ResolveBoxWidth(block, horizontal) - (count * pitch);
        return horizontal switch
        {
            HorizontalAlignment.Justify or HorizontalAlignment.Distributed when count > 1 => (startsRight ? left + Math.Min(0, rest) : left, Math.Max(0, rest) / (count - 1d)),
            HorizontalAlignment.Justify when startsRight => (left + rest, 0d),
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous or HorizontalAlignment.Distributed => (left + GetHalf(rest), 0d),
            HorizontalAlignment.Right => (left + rest - block.Indent, 0d),
            _ => (left + block.Indent, 0d)
        };
    }

    private void AddRotatedLine(in TextBlock block, string text, TextLine line, VerticalAlignment vertical, bool isWrapped, double x, int available)
    {
        var isUp = block.Cell.Style.Alignment.Direction == TextDirection.Up;
        var origin = Origin + block.Padding + block.Font.Overhang;
        var extent = line.Extent;
        if ((isWrapped || block.IsValue) && ((vertical == VerticalAlignment.Distributed) || ((vertical == VerticalAlignment.Justify) && !line.EndsParagraph)) && (CountGaps(text, line) > 0))
        {
            var start = runs.Count;
            AddStretchedLine(block, text, line, vertical == VerticalAlignment.Distributed, 0, available, 0d, extent);
            for (var i = start; i < runs.Count; i++)
            {
                var run = runs[i];
                runs[i] = run with { X = x, Y = origin + (isUp ? available - run.X : run.X), Spacing = block.Font.MeasureRotated(text.AsSpan(run.Start, run.Length)).Spacing };
            }

            return;
        }

        var visibleWidth = extent.Width > available ? MeasureVisible(block.Font, text.AsSpan(line.Start, line.Length), available) : extent.Width;
        var top = origin + vertical switch
        {
            VerticalAlignment.Top => 0,
            VerticalAlignment.Center or VerticalAlignment.Distributed => (available - visibleWidth) / 2,
            VerticalAlignment.Justify when !isUp => 0,
            _ => available - visibleWidth
        };
        runs.Add(new CellTextRun(line.Start, line.Length, x, isUp ? top + visibleWidth : top, extent.Width) { Spacing = block.Font.MeasureRotated(text.AsSpan(line.Start, line.Length)).Spacing });
    }

    private static int MeasureVisible(CellFont font, ReadOnlySpan<char> text, int available)
    {
        var width = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            var next = width + font.MeasureCharacter(rune.Value);
            if (next > available)
            {
                break;
            }

            width = next;
        }

        return width;
    }

    //--------------------------------------------------------------------------------
    // Stack
    //--------------------------------------------------------------------------------

    private CellText CreateStacked(TextBlock block)
    {
        var cell = block.Cell;
        var text = block.IsValue ? ResolveStackedValueText(block) : ResolveMarkedText(cell);
        text = HasMarks(cell, text) ? ExpandMarks(block, text, block.LineHeight - block.Indent) : text;
        var pitch = block.Font.LinePitch;
        if (block.CanShrink)
        {
            block = ShrinkStacked(block, text);
            pitch = block.Font.Line.Height;
        }

        if (block.IsWrapped)
        {
            var (top, bottom) = ResolveStackRange(block);
            TextBreaker.Break(text, Math.Max(1, (bottom - top) / block.Font.Line.Height), null, lines);
        }
        else
        {
            lines.Clear();
            lines.Add(new TextLine(0, TextBreaker.TrimEnd(text, 0, text.Length), true));
        }

        var horizontal = cell.Style.Alignment.Horizontal is HorizontalAlignment.General or HorizontalAlignment.Fill ? HorizontalAlignment.Center : cell.Style.Alignment.Horizontal;
        var (left, spacing) = ResolveLines(block with { Indent = 0 }, horizontal, lines.Count, pitch, true);
        for (var i = 0; i < lines.Count; i++)
        {
            AddStackedLine(block, text, lines[i], left + ((lines.Count - 1 - i) * (pitch + spacing)), pitch);
        }

        if (runs.Count == runStart)
        {
            runs.Add(new CellTextRun(0, 0, left, block.InnerHeight, 0d));
        }

        return CreateResult(block, text, block.Font.HasMissingGlyph(text), null);
    }

    private static string ResolveStackedValueText(in TextBlock block)
    {
        var text = ResolveMarkedText(block.Cell);
        var layoutText = block.Cell.Value.LayoutText;
        var generalIndex = layoutText?.IndexOf(LayoutMarks.General, StringComparison.Ordinal) ?? -1;
        if ((generalIndex < 0) || block.CanShrink)
        {
            return text;
        }

        var available = block.Height - (2 * block.Padding) - WidthReserve - MeasureMarked(block.Font, layoutText!);
        for (var length = Math.Max(1, available / block.Font.DigitWidth); length < text.Length; length++)
        {
            if (WriteGeneralText(layoutText!, generalIndex, (double)block.Cell.Value.RawValue!, length) is { } result)
            {
                return result;
            }
        }

        return text;
    }

    private TextBlock ShrinkStacked(in TextBlock block, string text)
    {
        var count = CountStacked(text);
        var height = count * block.Font.Line.Height;
        if (height <= block.Height)
        {
            return block;
        }

        var percent = Math.Max(1, styles.ScalePercent * block.Height / height);
        for (var step = IsNumberKind(block.Cell.Value.Kind) ? 2 : 1; ; step++)
        {
            var style = styles.Create(block.Cell.Style, percent);
            if ((percent == 1) || (count * style.Font.Line.Height <= block.Height))
            {
                return block with { Font = style.Font, Padding = style.Padding };
            }

            percent = Math.Max(1, percent - step);
        }
    }

    private static int CountStacked(ReadOnlySpan<char> text)
    {
        var count = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            count += !CellFont.IsInvisible(rune.Value) || (rune.Value == '\n') ? 1 : 0;
        }

        return count;
    }

    private static (int Top, int Bottom) ResolveStackRange(in TextBlock block) => block.Cell.Style.Alignment.Vertical switch
    {
        VerticalAlignment.Top => (block.Indent, block.InnerHeight),
        VerticalAlignment.Center => (block.Indent, block.InnerHeight - StackReserve - block.Indent),
        VerticalAlignment.Bottom => (0, block.InnerHeight - StackReserve - block.Indent),
        _ => (block.Indent, block.InnerHeight - block.Indent)
    };

    private void AddStackedLine(in TextBlock block, string text, TextLine line, double x, int width)
    {
        var font = block.Font;
        var pitch = font.Line.Height;
        var length = CountStacked(text.AsSpan(line.Start, line.Length)) * pitch;
        var (start, end) = ResolveStackRange(block);
        var rest = end - start - length;
        var gap = 0d;
        var top = (double)(Origin + start);
        switch (block.Cell.Style.Alignment.Vertical)
        {
            case VerticalAlignment.Top:
                break;
            case VerticalAlignment.Center:
                top += GetHalf(rest + 1);
                break;
            case VerticalAlignment.Justify:
                gap = line.EndsParagraph ? 0d : ResolveStackedGap(text, line, rest, false);
                break;
            case VerticalAlignment.Distributed:
                gap = ResolveStackedGap(text, line, rest, block.Cell.Style.Alignment.JustifiesLastLine);
                top += gap > 0d ? (block.Cell.Style.Alignment.JustifiesLastLine ? gap : 0d) : rest / 2d;
                break;
            default:
                top += rest;
                break;
        }

        if (font.Underline is UnderlineStyle.Single or UnderlineStyle.Double)
        {
            var (first, second) = font.CreateUnderline();
            var lineLeft = x + GetHalf(width + font.Line.Baseline + 1);
            var lineTop = gap > 0d ? Origin + start : top;
            var lineLength = gap > 0d ? end - start : length;
            AddStackedRule(first, lineLeft, lineTop, lineLength);
            AddStackedRule(second, lineLeft + second.Top - first.Top, lineTop, lineLength);
        }

        var y = top + font.Line.Baseline;
        var index = line.Start;
        foreach (var rune in text.AsSpan(line.Start, line.Length).EnumerateRunes())
        {
            y += (gap > 0d) && (index > line.Start) && TextBreaker.CanStretch(text[index - 1], text[index]) ? gap : 0d;
            if (!CellFont.IsInvisible(rune.Value))
            {
                AddStackedRun(font, rune, index, x, y, width);
                y += pitch;
            }
            else if (rune.Value == '\n')
            {
                y += pitch;
            }

            index += rune.Utf16SequenceLength;
        }
    }

    private static double ResolveStackedGap(string text, TextLine line, int rest, bool hasMargin)
    {
        var gaps = CountGaps(text, line);
        return gaps == 0 ? 0d : Math.Max(0d, rest) / (gaps + (hasMargin ? 2 : 0));
    }

    private void AddStackedRun(CellFont font, Rune rune, int index, double x, double y, int pitch)
    {
        var width = font.MeasureCharacter(rune.Value);
        var left = x + ((pitch - width) / 2d);
        var side = x + ((pitch + font.Ascent - font.Descent) / 2d) - font.RotatedAscent;
        if (VerticalText.IsTurned(rune.Value))
        {
            runs.Add(new CellTextRun(index, rune.Utf16SequenceLength, side + font.Descent, y - width, width));
        }
        else
        {
            runs.Add(font.TryMeasureVertical(rune.Value, out var height)
                ? new CellTextRun(index, rune.Utf16SequenceLength, side, y + font.Ascent - height, width)
                : new CellTextRun(index, rune.Utf16SequenceLength, left, y, width));
        }

        if (font.Strikeout)
        {
            var rule = font.CreateStrikeout();
            rules.Add(new TextBox(left, y + rule.Top, left + width, y + rule.Top + Math.Max(rule.Thickness, minStrikeoutWidth)));
        }
    }

    //--------------------------------------------------------------------------------
    // Rule
    //--------------------------------------------------------------------------------

    private void AddRules(in TextBlock block, string text)
    {
        if (block.Cell.Style.Alignment.Direction == TextDirection.Stacked)
        {
            return;
        }

        if (block.Font.Underline != UnderlineStyle.None)
        {
            var (first, second) = block.Font.CreateUnderline();
            AddUnderline(block, text, first, second.Thickness > 0 ? 0d : minUnderlineWidth);
            if (second.Thickness > 0)
            {
                AddUnderline(block, text, second, 0d);
            }
        }

        if (block.Font.Strikeout)
        {
            AddRunRules(block, text, block.Font.CreateStrikeout(), minStrikeoutWidth, true);
        }
    }

    private void AddUnderline(in TextBlock block, string text, TextRule rule, double minThickness)
    {
        if (block.Cell.Style.Alignment.Direction != TextDirection.Horizontal)
        {
            AddRunRules(block, text, rule with { Top = rule.Top + block.Font.Ascent - block.Font.RotatedAscent }, minThickness, false);
        }
        else if (block.IsValue)
        {
            if (!block.Font.IsAccounting || (text is not ['#', ..]))
            {
                AddValueRule(block.Font, text, rule, minThickness, block.Font.IsAccounting ? ResolveBaseline(block, block.Height) : runs[runStart].Y);
            }
        }
        else if (block.Font.IsAccounting)
        {
            var baseline = ResolveBaseline(block, block.Height);
            rules.Add(new TextBox(Origin + block.Padding, baseline + rule.Top, block.Width + Origin - block.Padding, baseline + rule.Top + Math.Max(rule.Thickness, minThickness)));
        }
        else
        {
            AddRunRules(block, text, rule, minThickness, false);
        }
    }

    private void AddValueRule(CellFont font, string text, TextRule rule, double minThickness, double baseline)
    {
        var left = Double.MaxValue;
        var right = Double.MinValue;
        foreach (ref readonly var run in CurrentRuns)
        {
            var value = text.AsSpan(run.Start, run.Length);
            if ((run.Length == 0) || !value.IsWhiteSpace())
            {
                left = Math.Min(left, run.X + font.Measure(value[..^value.TrimStart().Length]).Width);
                right = Math.Max(right, run.X + run.Width - font.Measure(value[value.TrimEnd().Length..]).Width);
            }
        }

        if (left < right)
        {
            rules.Add(new TextBox(left, baseline + rule.Top, right, baseline + rule.Top + Math.Max(rule.Thickness, minThickness)));
        }
    }

    private void AddRunRules(in TextBlock block, string text, TextRule rule, double minThickness, bool isStrikeout)
    {
        var direction = block.Cell.Style.Alignment.Direction;
        var bottom = rule.Top + Math.Max(rule.Thickness, minThickness);
        foreach (ref readonly var run in CurrentRuns)
        {
            if ((run.Length > 0) && (run.Width > 0d))
            {
                var length = isStrikeout && (direction != TextDirection.Horizontal) ? block.Font.MeasureRotated(text.AsSpan(run.Start, run.Length)).Width : run.Width;
                rules.Add(direction switch
                {
                    TextDirection.Up => new TextBox(run.X + rule.Top, run.Y - length, run.X + bottom, run.Y),
                    TextDirection.Down => new TextBox(run.X - bottom, run.Y, run.X - rule.Top, run.Y + length),
                    _ => new TextBox(run.X, run.Y + rule.Top, run.X + run.Width, run.Y + bottom)
                });
            }
        }
    }

    private void AddStackedRule(TextRule rule, double left, double top, double length)
    {
        if (rule.Thickness > 0)
        {
            rules.Add(new TextBox(left, top, left + rule.Thickness, top + length));
        }
    }

    private readonly record struct TextBlock(ReportCell Cell, CellFont Font, int LineLow, int Padding, int Indent, int Width, int Height, bool IsWrapped)
    {
        public int AvailableWidth => Width - (2 * Padding) - WidthReserve;

        public int LineWidth => AvailableWidth - Font.Overhang;

        public int LineHeight => Height - (2 * Padding) - WidthReserve - Font.Overhang;

        public int InnerHeight => Cell.Merge is null ? Height : Height - MergedReserve;

        public bool CanShrink => !IsWrapped && Cell.Style.Alignment.ShrinkToFit;

        public bool CanFill => !Cell.Style.Alignment.ShrinkToFit;

        public bool IsValue =>
            IsValueKind(Cell.Value.Kind) &&
            (!IsWrapped || !Cell.Style.Alignment.ShrinkToFit || ReferenceEquals(Cell.Value.LayoutText, LayoutMarks.OverflowText));

        public TextBlock(ReportCell cell, CellTextStyle style, int width, int height)
            : this(cell, style.Font, style.Font.LineLow, style.Padding, style.Indent, width, height, WrapsText(cell))
        {
            LineLow = IsWrapped ? LineLow : Math.Max(LineLow, style.CellLineLow - MergedReserve);
        }
    }
}
