namespace OysterReport.Internal;

using System.Buffers;

using OysterReport.Internal.Pdf;

internal readonly record struct TextLine(int Start, int End, bool EndsParagraph)
{
    public TextExtent Extent { get; init; }

    public int Length => End - Start;
}

internal static class TextBreaker
{
    private const char IdeographicSpace = (char)0x3000;

    private static readonly SearchValues<char> ForbiddenStarts = SearchValues.Create(
        "!%),.:;?]}°’”′″℃、。々〉》」』】〕ヽヾゝゞ゛゜ーヵヶぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮ｡｣､･ｧｨｩｪｫｬｭｮｯｰﾞﾟ！％），．：；？］｝￠・");

    private static readonly SearchValues<char> ForbiddenEnds = SearchValues.Create("$([\\{‘“〈《「『【〔＄（［｛￥");

    public static bool Break(string text, int availableWidth, CellFont? font, PooledList<TextLine> lines)
    {
        lines.Clear();
        var hasMissingGlyph = false;
        var start = 0;
        while (true)
        {
            var length = text.AsSpan(start).IndexOf('\n');
            var end = length < 0 ? text.Length : start + length;
            hasMissingGlyph |= BreakParagraph(text, start, end, availableWidth, font, lines);
            if (length < 0)
            {
                return hasMissingGlyph;
            }

            start = end + 1;
        }
    }

    private static bool BreakParagraph(string text, int start, int end, int availableWidth, CellFont? font, PooledList<TextLine> lines)
    {
        var hasMissingGlyph = false;
        while (true)
        {
            var next = FindOverflow(text, start, end, availableWidth, font, out var extent);
            hasMissingGlyph |= extent.HasMissingGlyph;
            if (next == end)
            {
                lines.Add(CreateLine(text, start, end, true, font, next, extent));
                return hasMissingGlyph;
            }

            var position = next;
            while ((position > start) && !CanBreak(text[position - 1], text[position]))
            {
                position--;
            }

            if (position == start)
            {
                position = next > start ? next : start + GetCharacterLength(text, start, end);
                while ((position < end) && IsSpace(text[position]))
                {
                    position++;
                }
            }

            lines.Add(CreateLine(text, start, position, position == end, font, next, extent));
            if (position == end)
            {
                return hasMissingGlyph;
            }

            start = position;
        }
    }

    private static TextLine CreateLine(string text, int start, int end, bool endsParagraph, CellFont? font, int measuredEnd, TextExtent extent)
    {
        end = TrimEnd(text, start, end);
        return new TextLine(start, end, endsParagraph) { Extent = (font is null) || (end == measuredEnd) ? extent : font.Measure(text.AsSpan(start, end - start)) };
    }

    private static int FindOverflow(string text, int start, int end, int availableWidth, CellFont? font, out TextExtent extent)
    {
        if (font is not null)
        {
            extent = font.MeasureLine(text.AsSpan(start, end - start), availableWidth, out var measuredLength);
            return start + measuredLength;
        }

        extent = default;
        var count = 0;
        for (var i = start; i < end;)
        {
            var length = GetCharacterLength(text, i, end);
            count += CellFont.IsInvisible(length == 2 ? Char.ConvertToUtf32(text[i], text[i + 1]) : text[i]) ? 0 : 1;
            if ((count > availableWidth) && !IsSpace(text[i]))
            {
                return i;
            }

            i += length;
        }

        return end;
    }

    private static int GetCharacterLength(string text, int index, int end) =>
        (index + 1 < end) && Char.IsSurrogatePair(text[index], text[index + 1]) ? 2 : 1;

    public static int TrimEnd(string text, int start, int end)
    {
        while ((end > start) && IsSpace(text[end - 1]))
        {
            end--;
        }

        return end;
    }

    private static bool CanBreak(char previous, char next)
    {
        if (IsSpace(previous))
        {
            return !IsSpace(next);
        }
        if (IsSpace(next) || Char.IsLowSurrogate(next) || (IsWord(previous) && IsWord(next) && (previous != '-')))
        {
            return false;
        }

        return !ForbiddenStarts.Contains(next) && !ForbiddenEnds.Contains(previous);
    }

    public static bool CanStretch(char previous, char next) =>
        !IsSpace(next) && !Char.IsLowSurrogate(next) && !(IsWord(previous) && IsWord(next));

    public static bool IsSpace(char value) => value is ' ' or IdeographicSpace;

    private static bool IsWord(char value) => (value is > ' ' and <= '~') || CellFont.IsInvisible(value);
}
