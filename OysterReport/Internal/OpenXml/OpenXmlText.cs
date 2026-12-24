namespace OysterReport.Internal.OpenXml;

using System.Globalization;
using System.Text;

using DocumentFormat.OpenXml.Spreadsheet;

internal static class OpenXmlText
{
    private const string EscapePrefix = "_x";
    private const char EscapeSuffix = '_';
    private const int EscapeDigits = 4;
    private const int EscapeLength = 7;

    // Extracts plain text from a shared string item or inline string, joining rich text runs
    public static string Extract(RstType item)
    {
        if (item.Text is not null)
        {
            return DecodeCellText(item.Text.Text);
        }

        var sb = new StringBuilder();
        foreach (var child in item.ChildElements)
        {
            if (child is Run run)
            {
                if (run.Text?.Text is { } runText)
                {
                    sb.Append(DecodeCellText(runText));
                }
            }
            else if (child is Text { Text: { } textValue })
            {
                sb.Append(DecodeCellText(textValue));
            }
        }

        return sb.ToString();
    }

    public static string DecodeCellText(string text) => Decode(text).Replace("\r", string.Empty, StringComparison.Ordinal);

    public static string Decode(string text)
    {
        var index = text.IndexOf(EscapePrefix, StringComparison.Ordinal);
        if (index < 0)
        {
            return text;
        }

        var sb = new StringBuilder(text.Length);
        var copied = 0;
        while (index >= 0)
        {
            var next = index + EscapePrefix.Length;
            if (TryDecodeEscape(text, index, out var character))
            {
                next = index + EscapeLength;
                sb.Append(text, copied, index - copied).Append(character);
                copied = next;
            }

            index = text.IndexOf(EscapePrefix, next, StringComparison.Ordinal);
        }

        return sb.Append(text, copied, text.Length - copied).ToString();
    }

    private static bool TryDecodeEscape(string text, int index, out char character)
    {
        character = default;
        if ((index + EscapeLength > text.Length) || (text[index + EscapeLength - 1] != EscapeSuffix) ||
            !UInt16.TryParse(text.AsSpan(index + EscapePrefix.Length, EscapeDigits), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var code))
        {
            return false;
        }

        character = (char)code;
        return true;
    }
}
