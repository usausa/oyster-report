namespace OysterReport.Internal;

using OysterReport.Internal.Pdf;

internal sealed class HeaderFooterRenderer
{
    private const int EdgeOffset = 8;
    private const int FooterOffset = 1;

    private const double ScriptSizeRatio = 2d / 3d;
    private const int SuperscriptRatio = 2;
    private const int SubscriptRatio = 5;

    private readonly HeaderFooterReader reader;
    private readonly PdfFontManager fonts;
    private readonly ReportRenderOption renderOption;
    private readonly Dictionary<TrueTypeFont, SortedSet<int>> missingGlyphs;

    private readonly List<TextSegment> segments = [];
    private readonly List<TextLine> lines = [];

    private int scalePercent;
    private int metricsPercent;

    public HeaderFooterRenderer(ReportHeaderFooter headerFooter, PdfFontManager fonts, ReportRenderOption renderOption, Dictionary<TrueTypeFont, SortedSet<int>> missingGlyphs)
    {
        reader = new HeaderFooterReader(headerFooter, renderOption.HeaderFooterFontSize);
        this.fonts = fonts;
        this.renderOption = renderOption;
        this.missingGlyphs = missingGlyphs;
    }

    public void Draw(PdfPageCanvas page, PdfHeaderFooterRenderInfo info, in HeaderFooterFields fields)
    {
        scalePercent = info.ScalePercent;
        DrawText(page, info, info.HeaderText, fields, false);
        DrawText(page, info, info.FooterText, fields, true);
    }

    private void DrawText(PdfPageCanvas page, PdfHeaderFooterRenderInfo info, string? text, in HeaderFooterFields fields, bool isFooter)
    {
        reader.Open(text, fields);
        while (reader.Read())
        {
            if (!String.IsNullOrWhiteSpace(reader.Text) || reader.Runs.Any(HasRule))
            {
                DrawSection(page, info, isFooter);
            }
        }
    }

    private static bool HasRule(HeaderFooterRun run) =>
        (run.Font.Underline != UnderlineStyle.None) || run.Font.Strikeout;

    //--------------------------------------------------------------------------------
    // Draw
    //--------------------------------------------------------------------------------

    private void DrawSection(PdfPageCanvas page, PdfHeaderFooterRenderInfo info, bool isFooter)
    {
        var isPlain = CreateLines();
        var edge = isPlain ? EdgeOffset : 0;
        var top = isFooter ? FooterOffset - edge - lines.Sum(static x => x.Height) : edge;
        var origin = isFooter ? info.FooterBottom : info.HeaderTop;
        var width = PrintUnits.ToExactDots(info.Width) - edge;

        var index = 0;
        foreach (var line in lines)
        {
            var baseline = origin + PrintUnits.ToPoint(top + line.Baseline);
            var left = reader.Alignment switch
            {
                HorizontalAlignment.Left => edge,
                HorizontalAlignment.Center => (width - line.Width) / 2d,
                _ => width - line.Width
            };

            for (; index < line.End; index++)
            {
                DrawSegment(page, segments[index], info.Left + PrintUnits.ToPoint(left), baseline);
                left += segments[index].Width;
            }

            top += line.Height;
        }
    }

    private void DrawSegment(PdfPageCanvas page, in TextSegment segment, double x, double baseline)
    {
        var font = segment.Font.Drawn;
        var text = reader.Text.AsSpan(segment.Start, segment.Length);
        if (segment.Extent.HasMissingGlyph)
        {
            PdfGenerator.CollectMissingGlyphs(font.Face, text, missingGlyphs);
        }

        if (!text.IsWhiteSpace())
        {
            var style = new PdfTextStyle(font.Face, PrintUnits.ToPoint(font.PixelSize), font.Color, font.SimulateItalic ? PdfFont.ItalicSkew : 0d)
            {
                CharacterSpacing = PrintUnits.ToPoint(segment.Extent.Spacing) / font.WidthScale,
                WidthScale = font.WidthScale
            };
            var y = baseline - PrintUnits.ToPoint(segment.Font.Rise);
            page.ShowText(style, x, y, text);
            if (font.SimulateBold)
            {
                page.ShowText(style, x + Scale(PdfFont.BoldOffset), y, text);
            }
        }

        if (segment.Font.Full.HasRule)
        {
            DrawRules(page, segment.Font.Full, x, baseline, PrintUnits.ToPoint(segment.Extent.Width));
        }
    }

    private void DrawRules(PdfPageCanvas page, CellFont font, double x, double baseline, double width)
    {
        if (font.Underline != UnderlineStyle.None)
        {
            var (first, second) = font.CreateUnderline();
            var isDouble = second.Thickness > 0;
            DrawRule(first, isDouble ? 0d : renderOption.UnderlineWidth);
            if (isDouble)
            {
                DrawRule(second, 0d);
            }
        }

        if (font.Strikeout)
        {
            DrawRule(font.CreateStrikeout(), renderOption.StrikeoutWidth);
        }

        void DrawRule(TextRule rule, double minThickness) =>
            page.FillRect(font.Color, x, baseline + PrintUnits.ToPoint(rule.Top), width, Math.Max(PrintUnits.ToPoint(rule.Thickness), Scale(minThickness)));
    }

    private double Scale(double points) => points * scalePercent / PrintUnits.FullScalePercent;

    //--------------------------------------------------------------------------------
    // Line
    //--------------------------------------------------------------------------------

    private bool CreateLines()
    {
        segments.Clear();
        lines.Clear();

        var text = reader.Text;
        var isPlain = reader.IsPlain && !text.Contains('\n', StringComparison.Ordinal) && !ResolveFont(reader.Runs[0].Font).Font.HasMissingGlyph(text);
        metricsPercent = isPlain ? scalePercent : PrintUnits.FullScalePercent;

        var font = default(SegmentFont);
        foreach (var run in reader.Runs)
        {
            font = CreateFont(ResolveFont(run.Font).Source, run.Script);
            var start = run.Start;
            var end = run.Start + run.Length;
            for (var length = text.AsSpan(start, end - start).IndexOf('\n'); length >= 0; length = text.AsSpan(start, end - start).IndexOf('\n'))
            {
                AddSegments(font, start, start + length);
                AddLine(font, isPlain);
                start += length + 1;
            }

            AddSegments(font, start, end);
        }

        AddLine(font, isPlain);
        return isPlain;
    }

    private void AddLine(in SegmentFont font, bool isPlain)
    {
        var start = lines.Count > 0 ? lines[^1].End : 0;
        if (!isPlain)
        {
            TrimEnd(start);
        }

        var width = 0;
        var ascent = start < segments.Count ? 0 : font.Ascent;
        var descent = start < segments.Count ? 0 : font.Descent;
        for (var i = start; i < segments.Count; i++)
        {
            var segment = segments[i];
            segment = segment with { Extent = segment.Font.Drawn.Measure(reader.Text.AsSpan(segment.Start, segment.Length)) };
            segments[i] = segment;
            width += segment.Width;
            ascent = Math.Max(ascent, segment.Font.Ascent);
            descent = Math.Max(descent, segment.Font.Descent);
        }

        var low = descent + FontLineMetrics.PrintRowPadding;
        var linePercent = isPlain ? PrintUnits.FullScalePercent : scalePercent;
        var height = PrintUnits.ScaleDots(ascent + low, linePercent);
        lines.Add(new TextLine(segments.Count, width, height - PrintUnits.ScaleDots(low, linePercent), height));
    }

    private void TrimEnd(int start)
    {
        for (var i = segments.Count - 1; i >= start; i--)
        {
            var length = reader.Text.AsSpan(segments[i].Start, segments[i].Length).TrimEnd(' ').Length;
            if ((length > 0) || (i == start))
            {
                segments[i] = segments[i] with { Length = Math.Max(1, length) };
                return;
            }

            segments.RemoveAt(i);
        }
    }

    //--------------------------------------------------------------------------------
    // Segment
    //--------------------------------------------------------------------------------

    private void AddSegments(SegmentFont font, int start, int end)
    {
        var text = reader.Text.AsSpan(0, end);
        if (font.Full.HasMissingGlyph(text[start..]))
        {
            var primary = font;
            var position = start;
            foreach (var rune in text[start..].EnumerateRunes())
            {
                var next = SelectFont(primary, font, rune.Value);
                if (next != font)
                {
                    AddSegment(font, start, position);
                    font = next;
                    start = position;
                }

                position += rune.Utf16SequenceLength;
            }
        }

        AddSegment(font, start, end);
    }

    private void AddSegment(in SegmentFont font, int start, int end)
    {
        if (end > start)
        {
            segments.Add(new TextSegment(start, end - start, font, default));
        }
    }

    private SegmentFont SelectFont(in SegmentFont primary, in SegmentFont current, int codePoint)
    {
        if (primary.Full.Face.HasGlyph(codePoint))
        {
            return primary;
        }

        if (current.Full.Face.HasGlyph(codePoint))
        {
            return current;
        }

        foreach (var name in renderOption.HeaderFooterFallbackFonts)
        {
            var source = primary.Source with { Name = name };
            if ((FindFont(source, scalePercent) is { } font) && font.Face.HasGlyph(codePoint))
            {
                return CreateFont(source, primary.Script);
            }
        }

        return primary;
    }

    //--------------------------------------------------------------------------------
    // Font
    //--------------------------------------------------------------------------------

    private (ReportFont Source, CellFont Font) ResolveFont(ReportFont source)
    {
        if (FindFont(source, scalePercent) is { } font)
        {
            return (source, font);
        }

        foreach (var name in renderOption.HeaderFooterFallbackFonts)
        {
            var fallback = source with { Name = name };
            if (FindFont(fallback, scalePercent) is { } found)
            {
                return (fallback, found);
            }
        }

        throw new InvalidOperationException($"No appropriate font found for header or footer. name=[{source.Name}]");
    }

    private SegmentFont CreateFont(ReportFont source, TextScript script)
    {
        var full = FindFont(source, scalePercent)!;
        var measured = FindFont(source, metricsPercent)!;
        if (script == TextScript.None)
        {
            return new SegmentFont(source, script, full, full, 0, measured.Line.Baseline, measured.Line.Low);
        }

        var rise = GetRise(measured, script);
        var small = CreateScriptFont(source, measured);
        var (ascent, descent) = script == TextScript.Superscript ? measured.MeasureSuperscript(small, rise) : measured.MeasureSubscript(small, -rise);
        return new SegmentFont(source, script, full, CreateScriptFont(source, full), GetRise(full, script), ascent, descent);
    }

    private static int GetRise(CellFont font, TextScript script) =>
        script == TextScript.Superscript ? font.PixelSize / SuperscriptRatio : -(font.PixelSize / SubscriptRatio);

    private CellFont CreateScriptFont(ReportFont source, CellFont baseFont) =>
        FindFont(source with { Size = PrintUnits.ToPoint(Math.Round(baseFont.PixelSize * ScriptSizeRatio)) }, PrintUnits.FullScalePercent)!;

    private CellFont? FindFont(ReportFont source, int percent) =>
        fonts.FindCellFont(source, renderOption.DefaultCellFontSize, percent);

    //--------------------------------------------------------------------------------
    // Type
    //--------------------------------------------------------------------------------

    private readonly record struct SegmentFont(ReportFont Source, TextScript Script, CellFont Full, CellFont Drawn, int Rise, int Ascent, int Descent);

    private readonly record struct TextSegment(int Start, int Length, SegmentFont Font, TextExtent Extent)
    {
        public int Width => Extent.Width + Font.Drawn.Overhang;
    }

    private readonly record struct TextLine(int End, int Width, int Baseline, int Height);
}
