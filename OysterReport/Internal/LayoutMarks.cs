namespace OysterReport.Internal;

using System.Text;

internal static class LayoutMarks
{
    public const char Blank = (char)0xFDD0;

    public const char Fill = (char)0xFDD1;

    public const char General = (char)0xFDD2;

    public const char Overflow = (char)0xFDD3;

    public static string GeneralText { get; } = General.ToString();

    public static string NegativeGeneralText { get; } = $"-{General}";

    public static string OverflowText { get; } = Overflow.ToString();

    public static string BlankDigit { get; } = $"{Blank}0";

    public static string BlankComma { get; } = $"{Blank},";

    public static string BlankSlash { get; } = $"{Blank}/";

    public static bool HasMarks(ReadOnlySpan<char> text) => text.ContainsAny(Blank, Fill);

    public static bool HasAnyMark(ReadOnlySpan<char> text) => text.ContainsAnyInRange(Blank, Overflow);

    public static string Exclude(string text) =>
        HasAnyMark(text) ? String.Concat(text.Where(static x => x is < Blank or > Overflow)) : text;

    public static string Remove(ReadOnlySpan<char> text)
    {
        var builder = new StringBuilder(text.Length);
        for (var i = 0; i < text.Length; i++)
        {
            switch (text[i])
            {
                case Blank:
                    builder.Append(' ');
                    i++;
                    break;
                case Fill:
                    i++;
                    break;
                default:
                    builder.Append(text[i]);
                    break;
            }
        }

        return builder.ToString();
    }
}
