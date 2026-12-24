namespace OysterReport.Internal.Pdf;

internal enum TextHorizontal
{
    Near,
    Center,
    Far
}

internal enum TextVertical
{
    Near,
    Center,
    Far
}

internal static class PdfTextLayout
{
    public static void DrawString(PdfPageCanvas canvas, string text, PdfFont font, PdfColor color, double x, double y, double width, double height, TextHorizontal horizontal, TextVertical vertical)
    {
        var textWidth = font.MeasureWidth(text);
        switch (horizontal)
        {
            case TextHorizontal.Center:
                x += (width - textWidth) / 2;
                break;
            case TextHorizontal.Far:
                x += width - textWidth;
                break;
        }

        switch (vertical)
        {
            case TextVertical.Near:
                y += font.CellAscent;
                break;
            case TextVertical.Center:
                y += (font.CellAscent * 3 / 4 / 2) + (height / 2);
                break;
            case TextVertical.Far:
                y += -font.CellDescent + height;
                break;
        }

        canvas.ShowText(new PdfTextStyle(font.Face, font.Size, color, font.SimulateItalic ? PdfFont.ItalicSkew : 0d), x, y, text);
    }
}
