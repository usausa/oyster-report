namespace OysterReport.Internal;

using System.Buffers;

using OysterReport.Internal.Pdf;

internal readonly record struct TextLine(int Start, int End, bool EndsParagraph)
{
    public int Length => End - Start;
}

internal static class TextBreaker
{
    private const char IdeographicSpace = (char)0x3000;

    private static readonly SearchValues<char> ForbiddenStarts = SearchValues.Create(
        "!%),.:;?]}°’”′″℃、。々〉》」』】〕ヽヾゝゞ゛゜ーヵヶぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮ｡｣､･ｧｨｩｪｫｬｭｮｯｰﾞﾟ！％），．：；？］｝￠・");

    private static readonly SearchValues<char> ForbiddenEnds = SearchValues.Create("$([\\{‘“〈《「『【〔＄（［｛￥");

    public static void Break(string text, int availableWidth, CellFont? font, List<TextLine> lines)
    {
        lines.Clear();
        var start = 0;
        while (true)
        {
            var length = text.AsSpan(start).IndexOf('\n');
            var end = length < 0 ? text.Length : start + length;
            BreakParagraph(text, start, end, availableWidth, font, lines);
            if (length < 0)
            {
                return;
            }

            start = end + 1;
        }
    }

    private static void BreakParagraph(string text, int start, int end, int availableWidth, CellFont? font, List<TextLine> lines)
    {
        while (true)
        {
            var next = FindOverflow(text, start, end, availableWidth, font);
            if (next == end)
            {
                lines.Add(new TextLine(start, TrimEnd(text, start, end), true));
                return;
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

            lines.Add(new TextLine(start, TrimEnd(text, start, position), position == end));
            if (position == end)
            {
                return;
            }

            start = position;
        }
    }

    private static int FindOverflow(string text, int start, int end, int availableWidth, CellFont? font)
    {
        var width = 0;
        for (var i = start; i < end;)
        {
            var length = GetCharacterLength(text, i, end);
            width += MeasureCharacter(font, length == 2 ? Char.ConvertToUtf32(text[i], text[i + 1]) : text[i]);
            if ((width > availableWidth) && !IsSpace(text[i]))
            {
                return i;
            }

            i += length;
        }

        return end;
    }

    private static int MeasureCharacter(CellFont? font, int codePoint) =>
        font?.MeasureCharacter(codePoint) ?? (CellFont.IsInvisible(codePoint) ? 0 : 1);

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

    private static bool IsSpace(char value) => value is ' ' or IdeographicSpace;

    private static bool IsWord(char value) => (value is > ' ' and <= '~') || CellFont.IsInvisible(value);
}
