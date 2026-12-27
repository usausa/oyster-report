namespace OysterReport.Internal;

using System.Globalization;
using System.Text;

internal enum TextScript
{
    None,
    Superscript,
    Subscript
}

internal readonly record struct HeaderFooterFields(int PageNumber, int TotalPages, string SheetName, string FileName, DateTimeOffset Now, CultureInfo Culture);

internal readonly record struct HeaderFooterRun(int Start, int Length, ReportFont Font, TextScript Script);

internal sealed class HeaderFooterReader
{
    private const string BodyFontCode = "-";
    private const string HeadingFontCode = "+";

    private const int MaxFontSize = 409;

    private const int ColorLength = 6;
    private const int ThemeIndexLength = 2;
    private const int MaxTint = 100;
    private const uint OpaqueAlpha = 0xFF000000;

    private readonly ReportHeaderFooter headerFooter;
    private readonly ReportFont defaultFont;

    private readonly StringBuilder buffer = new();
    private readonly List<HeaderFooterRun> runs = [];

    private string source = string.Empty;
    private HeaderFooterFields fields;
    private int position;
    private HorizontalAlignment nextAlignment;

    private ReportFont font;
    private TextScript script;
    private int runStart;

    public HorizontalAlignment Alignment { get; private set; }

    public string Text { get; private set; } = string.Empty;

    public IReadOnlyList<HeaderFooterRun> Runs => runs;

    public bool IsPlain { get; private set; }

    public HeaderFooterReader(ReportHeaderFooter headerFooter, double? fontSize)
    {
        this.headerFooter = headerFooter;
        defaultFont = fontSize is { } size ? headerFooter.Font with { Size = size } : headerFooter.Font;
        font = defaultFont;
    }

    public void Open(string? text, in HeaderFooterFields pageFields)
    {
        source = text ?? string.Empty;
        fields = pageFields;
        position = 0;
        nextAlignment = HorizontalAlignment.Center;
    }

    public bool Read()
    {
        while (position < source.Length)
        {
            ReadSection();
            if (buffer.Length > 0)
            {
                Text = buffer.ToString();
                return true;
            }
        }

        return false;
    }

    private void ReadSection()
    {
        buffer.Clear();
        runs.Clear();
        runStart = 0;
        font = defaultFont;
        script = TextScript.None;
        Alignment = nextAlignment;
        IsPlain = true;

        while (position < source.Length)
        {
            var character = source[position++];
            if (character != '&')
            {
                buffer.Append(character);
            }
            else if ((position < source.Length) && IsSectionEnd(Char.ToUpperInvariant(source[position++])))
            {
                break;
            }
        }

        CloseRun();
    }

    private bool IsSectionEnd(char code)
    {
        switch (code)
        {
            case 'L':
                nextAlignment = HorizontalAlignment.Left;
                return true;
            case 'C':
                nextAlignment = HorizontalAlignment.Center;
                return true;
            case 'R':
                nextAlignment = HorizontalAlignment.Right;
                return true;
            default:
                ReadCode(code);
                return false;
        }
    }

    private void ReadCode(char code)
    {
        switch (code)
        {
            case '&':
                buffer.Append('&');
                break;
            case 'P':
                AppendNumber(fields.PageNumber);
                break;
            case 'N':
                AppendNumber(fields.TotalPages);
                break;
            case 'D':
                buffer.Append(fields.Culture, $"{fields.Now:d}");
                break;
            case 'T':
                buffer.Append(fields.Culture, $"{fields.Now:t}");
                break;
            case 'A':
                buffer.Append(fields.SheetName);
                break;
            case 'F':
                buffer.Append(fields.FileName);
                break;
            case '"':
                ReadFontName();
                break;
            case >= '0' and <= '9':
                ReadFontSize();
                break;
            case 'K':
                ReadFontColor();
                break;
            case 'B':
                SetFormat(font with { Bold = !font.Bold }, script);
                break;
            case 'I':
                SetFormat(font with { Italic = !font.Italic }, script);
                break;
            case 'U':
                SetFormat(font with { Underline = font.Underline == UnderlineStyle.Single ? UnderlineStyle.None : UnderlineStyle.Single }, script);
                break;
            case 'E':
                SetFormat(font with { Underline = font.Underline == UnderlineStyle.Double ? UnderlineStyle.None : UnderlineStyle.Double }, script);
                break;
            case 'S':
                SetFormat(font with { Strikeout = !font.Strikeout }, script);
                break;
            case 'X':
                SetFormat(font, script == TextScript.Superscript ? TextScript.None : TextScript.Superscript);
                break;
            case 'Y':
                SetFormat(font, script == TextScript.Subscript ? TextScript.None : TextScript.Subscript);
                break;
        }
    }

    //--------------------------------------------------------------------------------
    // Number
    //--------------------------------------------------------------------------------

    private void AppendNumber(int number)
    {
        if ((position < source.Length) && (source[position] is '+' or '-'))
        {
            var isNegative = source[position++] == '-';
            var start = position;
            while ((position < source.Length - 1) && Char.IsAsciiDigit(source[position]))
            {
                position++;
            }

            if (Int32.TryParse(source.AsSpan(start, position - start), NumberStyles.None, CultureInfo.InvariantCulture, out var offset))
            {
                number += isNegative ? -offset : offset;
            }
        }

        buffer.Append(CultureInfo.InvariantCulture, $"{number}");
    }

    //--------------------------------------------------------------------------------
    // Format
    //--------------------------------------------------------------------------------

    private void ReadFontName()
    {
        var value = source.AsSpan(position);
        var end = value.IndexOf('"');
        if (end < 0)
        {
            position = source.Length;
            return;
        }

        position += end + 1;
        value = value[..end];
        var separator = value.IndexOf(',');
        var name = ResolveFontName(separator < 0 ? value : value[..separator]);
        if (separator < 0)
        {
            SetFormat(font with { Name = name }, script);
            return;
        }

        var style = value[(separator + 1)..];
        var isBoldItalic = IsStyle(style, "Bold Italic", "太字 斜体");
        SetFormat(font with { Name = name, Bold = isBoldItalic || IsStyle(style, "Bold", "太字"), Italic = isBoldItalic || IsStyle(style, "Italic", "斜体") }, script);
    }

    private string ResolveFontName(ReadOnlySpan<char> name) =>
        name switch
        {
            "" => font.Name,
            BodyFontCode => headerFooter.BodyFontName ?? defaultFont.Name,
            HeadingFontCode => headerFooter.HeadingFontName ?? defaultFont.Name,
            _ => name.ToString()
        };

    private static bool IsStyle(ReadOnlySpan<char> value, string name, string japaneseName) =>
        value.Equals(name, StringComparison.OrdinalIgnoreCase) || value.Equals(japaneseName, StringComparison.Ordinal);

    private void ReadFontSize()
    {
        var start = position - 1;
        while ((position < source.Length) && Char.IsAsciiDigit(source[position]))
        {
            position++;
        }

        var isValid = Int32.TryParse(source.AsSpan(start, position - start), NumberStyles.None, CultureInfo.InvariantCulture, out var size);
        SetFormat(font with { Size = isValid ? Math.Clamp(size, 1, MaxFontSize) : MaxFontSize }, script);
    }

    private void ReadFontColor()
    {
        if (source.Length - position < ColorLength)
        {
            return;
        }

        var value = source.AsSpan(position, ColorLength);
        if (TryReadColor(value, out var rgb))
        {
            position += ColorLength;
            SetColor(new ArgbColor(OpaqueAlpha | rgb));
        }
        else if (Int32.TryParse(value[..ThemeIndexLength], NumberStyles.None, CultureInfo.InvariantCulture, out var index) &&
            Int32.TryParse(value[ThemeIndexLength..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var tint))
        {
            position += ColorLength;
            var color = headerFooter.ThemeColors[index < headerFooter.ThemeColors.Count ? index : 0];
            SetColor(ColorHelper.ApplyTint(color, Math.Abs(tint) > MaxTint ? 0d : (double)tint / MaxTint));
        }
    }

    private static bool TryReadColor(ReadOnlySpan<char> value, out uint rgb)
    {
        rgb = 0;
        for (var i = 0; i < value.Length; i += 2)
        {
            if (!Char.IsLetterOrDigit(value[i]) || !Char.IsLetterOrDigit(value[i + 1]))
            {
                return false;
            }

            rgb = (rgb << 8) | (byte)((ToDigit(value[i]) << 4) | ToDigit(value[i + 1]));
        }

        return true;
    }

    private static int ToDigit(char value) =>
        Char.IsAsciiDigit(value) ? value - '0' : Char.ToUpperInvariant(value) - 'A' + 10;

    private void SetColor(ArgbColor color) => SetFormat(font with { ColorHex = ColorHelper.ToHex(color) }, script);

    private void SetFormat(ReportFont value, TextScript textScript)
    {
        if ((value == font) && (textScript == script))
        {
            return;
        }

        CloseRun();
        IsPlain &= buffer.Length == 0;
        font = value;
        script = textScript;
    }

    private void CloseRun()
    {
        if (buffer.Length > runStart)
        {
            runs.Add(new HeaderFooterRun(runStart, buffer.Length - runStart, font, script));
            runStart = buffer.Length;
        }
    }
}
