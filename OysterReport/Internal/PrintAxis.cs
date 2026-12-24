namespace OysterReport.Internal;

internal readonly record struct PrintSpan(int First, int Last, int TitleFirst, int TitleLast)
{
    public bool HasTitle => TitleLast > 0;
}

internal readonly record struct PrintBand(int First, int Last, int Shift);

internal sealed class PrintAxis
{
    private const int FullPercent = 100;

    private readonly int[] edges;

    public int Last => edges.Length - 2;

    public int LastUsed => Last - 1;

    private PrintAxis(int[] edges)
    {
        this.edges = edges;
    }

    //--------------------------------------------------------------------------------
    // Create
    //--------------------------------------------------------------------------------

    public static PrintAxis CreateRows(ReportSheet sheet, int last)
    {
        var sizes = new int[last + 1];
        Array.Fill(sizes, PrintUnits.ToDots(sheet.UndefinedRowHeightPoint));
        foreach (var row in sheet.Rows)
        {
            if (row.Index <= last)
            {
                sizes[row.Index] = row.IsHidden ? 0 : PrintUnits.ToDots(row.HeightPoint);
            }
        }

        return Create(sizes);
    }

    public static PrintAxis CreateColumns(ReportSheet sheet, int last)
    {
        var sizes = new int[last + 1];
        for (var i = 1; i < sizes.Length; i++)
        {
            sizes[i] = PrintUnits.ToDots(sheet.GetPrintedColumnWidthPoint(i));
        }

        return Create(sizes);
    }

    private static PrintAxis Create(int[] sizes)
    {
        var edges = new int[sizes.Length + 1];
        for (var i = 1; i < sizes.Length; i++)
        {
            edges[i + 1] = edges[i] + sizes[i];
        }

        return new PrintAxis(edges);
    }

    public PrintAxis Scale(int percent)
    {
        if (percent == FullPercent)
        {
            return this;
        }

        var sizes = new int[Last + 1];
        for (var i = 1; i < sizes.Length; i++)
        {
            sizes[i] = ((GetSize(i) * percent) + (FullPercent / 2)) / FullPercent;
        }

        return Create(sizes);
    }

    public PrintAxis Limit(int maxSize)
    {
        var index = 1;
        while ((index <= Last) && (GetSize(index) <= maxSize))
        {
            index++;
        }

        if (index > Last)
        {
            return this;
        }

        var sizes = new int[Last + 1];
        for (var i = 1; i < sizes.Length; i++)
        {
            sizes[i] = Math.Min(GetSize(i), maxSize);
        }

        return Create(sizes);
    }

    //--------------------------------------------------------------------------------
    // Position
    //--------------------------------------------------------------------------------

    public int GetStart(int index) => edges[index];

    public int GetEnd(int index) => edges[index + 1];

    public int GetSize(int index) => edges[index + 1] - edges[index];

    public int GetLength(int first, int last) => edges[last + 1] - edges[first];

    //--------------------------------------------------------------------------------
    // Page
    //--------------------------------------------------------------------------------

    public List<PrintSpan> Split(int first, int last, int available, HashSet<int>? breaks, int titleFirst, int titleLast)
    {
        var spans = new List<PrintSpan>();
        for (var start = first; start <= last;)
        {
            var repeats = (titleLast > 0) && (start > titleFirst);
            var repeatedLast = repeats ? Math.Min(titleLast, start - 1) : 0;
            var end = FindSpanEnd(start, last, available - (repeats ? GetLength(titleFirst, repeatedLast) : 0), breaks);
            spans.Add(new PrintSpan(start, end, repeats ? titleFirst : 0, repeatedLast));
            start = end + 1;
        }

        return spans;
    }

    private int FindSpanEnd(int start, int last, int available, HashSet<int>? breaks)
    {
        var index = start;
        while ((index < last) && (GetLength(start, index + 1) <= available) && (breaks?.Contains(index) != true))
        {
            index++;
        }

        return index;
    }

    public int GetLength(PrintSpan span) =>
        GetLength(span.First, span.Last) + (span.HasTitle ? GetLength(span.TitleFirst, span.TitleLast) : 0);

    public int GetFitPercent(int first, int last, long capacity)
    {
        var length = GetLength(first, last);
        if (length == 0)
        {
            return FullPercent;
        }

        var visibleCount = 0;
        for (var i = first; i <= last; i++)
        {
            visibleCount += GetSize(i) > 0 ? 1 : 0;
        }

        return (int)Math.Clamp(((2 * capacity) + visibleCount) * (FullPercent / 2) / length, 0, FullPercent);
    }

    public bool Fits(int first, int last, int available, int pageCount, int titleFirst, int titleLast)
    {
        var bodyLength = available - (titleLast > 0 ? GetLength(titleFirst, titleLast) : 0);
        var spans = Split(first, last, bodyLength, null, 0, 0);
        return (spans.Count <= pageCount) && spans.TrueForAll(x => GetLength(x) <= bodyLength);
    }
}
