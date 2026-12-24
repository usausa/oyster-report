namespace OysterReport.Internal.Pdf;

using System.Buffers;

internal static class VerticalText
{
    private static readonly SearchValues<char> FormCharacters = SearchValues.Create(
        "、。，ー―‐…‥～｜￣＿＝〓→←↑↓（）〔〕［］｛｝〈〉《》「」『』【】ぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶ");

    private static readonly SearchValues<char> TurnedCharacters = SearchValues.Create("()[]{}<>｢｣ｰ");

    public static bool HasForm(int codePoint) => (codePoint <= Char.MaxValue) && FormCharacters.Contains((char)codePoint);

    public static bool IsTurned(int codePoint) => (codePoint <= Char.MaxValue) && TurnedCharacters.Contains((char)codePoint);
}
