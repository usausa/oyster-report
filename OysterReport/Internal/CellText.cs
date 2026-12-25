namespace OysterReport.Internal;

using OysterReport.Internal.Pdf;

internal readonly record struct CellTextRun(int Start, int Length, double X, double Y, double Width)
{
    public double Spacing { get; init; }
}

internal readonly record struct TextBox(double Left, double Top, double Right, double Bottom)
{
    public static TextBox Unbounded { get; } = new(Double.NegativeInfinity, Double.NegativeInfinity, Double.PositiveInfinity, Double.PositiveInfinity);

    public TextBox Offset(double x, double y) => new(Left + x, Top + y, Right + x, Bottom + y);

    public TextBox Union(TextBox other) =>
        new(Math.Min(Left, other.Left), Math.Min(Top, other.Top), Math.Max(Right, other.Right), Math.Max(Bottom, other.Bottom));

    public TextBox Intersect(TextBox other) =>
        new(Math.Max(Left, other.Left), Math.Max(Top, other.Top), Math.Min(Right, other.Right), Math.Min(Bottom, other.Bottom));

    public bool Intersects(TextBox other) =>
        (other.Left < Right) && (other.Top < Bottom) && (other.Right > Left) && (other.Bottom > Top);

    public bool Contains(TextBox other) =>
        (other.Left >= Left) && (other.Top >= Top) && (other.Right <= Right) && (other.Bottom <= Bottom);
}

internal sealed class CellText
{
    private const double HiddenInkTolerance = 0.05d;

    private readonly PooledRange<CellTextRun> runs;
    private readonly PooledRange<TextBox> rules;

    public CellFont Font { get; }

    public string Text { get; }

    public TextDirection Direction { get; }

    public int Width { get; init; }

    public int Height { get; init; }

    public bool OverflowsLeft { get; init; }

    public bool OverflowsRight { get; init; }

    public bool HasHiddenLine { get; init; }

    public bool HasMissingGlyph { get; init; }

    public ReadOnlySpan<CellTextRun> Runs => runs.Items;

    public ReadOnlySpan<TextBox> Rules => rules.Items;

    public CellText(CellFont font, string text, TextDirection direction, PooledRange<CellTextRun> runs, PooledRange<TextBox> rules)
    {
        Font = font;
        Text = text;
        Direction = direction;
        this.runs = runs;
        this.rules = rules;
    }

    public TextDirection GetDirection(in CellTextRun value) =>
        (Direction == TextDirection.Stacked) && (value.Length == 1) && VerticalText.IsTurned(Text[value.Start]) ? TextDirection.Down : Direction;

    public TextBox GetBounds()
    {
        var values = Runs;
        var bounds = GetBounds(values[0]);
        for (var i = 1; i < values.Length; i++)
        {
            bounds = bounds.Union(GetBounds(values[i]));
        }

        return bounds;
    }

    public TextBox GetBounds(in CellTextRun value)
    {
        var slant = Font.SimulateItalic ? Font.DrawnAscent * PdfFont.ItalicSkew : 0d;
        return Place(new TextBox(0d, -Font.DrawnAscent, value.Width + slant, Font.DrawnDescent), value, GetDirection(value));
    }

    private static TextBox Place(TextBox box, in CellTextRun value, TextDirection direction) =>
        direction switch
        {
            TextDirection.Up => new TextBox(value.X + box.Top, value.Y - box.Right, value.X + box.Bottom, value.Y - box.Left),
            TextDirection.Down => new TextBox(value.X - box.Bottom, value.Y + box.Left, value.X - box.Top, value.Y + box.Right),
            _ => box.Offset(value.X, value.Y)
        };

    public bool FitsInk(TextBox frame)
    {
        if ((Direction != TextDirection.Horizontal) || Font.SimulateBold || Font.SimulateItalic || Font.Face.IsCompactFont)
        {
            return false;
        }

        foreach (ref readonly var value in Runs)
        {
            if (frame.Contains(GetBounds(value)))
            {
                continue;
            }

            var room = new TextBox(frame.Left - value.X, frame.Top - value.Y, frame.Right - value.X - value.Width, frame.Bottom - value.Y);
            if (!Font.FitsInk(Text.AsSpan(value.Start, value.Length), room))
            {
                return false;
            }
        }

        foreach (var rule in Rules)
        {
            if (!frame.Contains(rule))
            {
                return false;
            }
        }

        return true;
    }

    public bool HasHiddenInk(TextBox frame)
    {
        var tolerance = HiddenInkTolerance * Font.PixelSize;
        frame = new TextBox(frame.Left - tolerance, frame.Top - tolerance, frame.Right + tolerance, frame.Bottom + tolerance);
        foreach (ref readonly var value in Runs)
        {
            var direction = GetDirection(value);
            var text = Text.AsSpan(value.Start, value.Length);
            var gap = value.Length > 1 ? (value.Width - Font.Measure(text).Width) / (value.Length - 1) : 0d;
            var x = 0d;
            foreach (var rune in text.EnumerateRunes())
            {
                if (Font.TryMeasureInk(rune, direction == TextDirection.Stacked, out var ink) && !frame.Contains(Place(ink.Offset(x, 0d), value, direction)))
                {
                    return true;
                }

                x += (direction == TextDirection.Horizontal ? Font.MeasureCharacter(rune.Value) : Font.MeasureRotatedCharacter(rune.Value)) + gap;
            }
        }

        return false;
    }
}
