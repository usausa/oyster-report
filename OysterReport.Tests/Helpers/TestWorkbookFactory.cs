namespace OysterReport.Tests.Helpers;

using DocumentFormat.OpenXml.Packaging;

internal static class TestWorkbookFactory
{
    public static MemoryStream CreateWorkbook(Action<IXLWorkbook> configure)
    {
        using var workbook = new XLWorkbook();
        configure(workbook);

        var stream = new MemoryStream();
        workbook.SaveAs(stream);
        stream.Position = 0;
        return stream;
    }

    // Applies raw OpenXML edits (e.g. inline strings, the 1904 date flag) that ClosedXML cannot express
    public static MemoryStream CreateWorkbook(Action<IXLWorkbook> configure, Action<SpreadsheetDocument> postProcess)
    {
        var stream = CreateWorkbook(configure);
        using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            postProcess(document);
        }

        stream.Position = 0;
        return stream;
    }

    // The first sheet when the name is omitted
    public static Worksheet GetWorksheet(SpreadsheetDocument document, string? name = null)
    {
        var workbookPart = document.WorkbookPart!;
        var sheet = workbookPart.Workbook!.Descendants<Sheet>().First(x => (name is null) || (x.Name?.Value == name));
        return ((WorksheetPart)workbookPart.GetPartById(sheet.Id!.Value!)).Worksheet!;
    }

    public static void SetStandardFont(SpreadsheetDocument document, string name, double size)
    {
        var font = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!.Elements<Font>().First();
        font.FontName = new FontName { Val = name };
        font.FontSize = new FontSize { Val = size };
    }

    public static void SetSheetFormat(SpreadsheetDocument document, SheetFormatProperties? format, params IReadOnlyCollection<Column> columns)
    {
        var worksheet = document.WorkbookPart!.WorksheetParts.First().Worksheet!;
        worksheet.RemoveAllChildren<SheetFormatProperties>();
        worksheet.RemoveAllChildren<Columns>();
        var sheetData = worksheet.GetFirstChild<SheetData>()!;
        if (format is not null)
        {
            worksheet.InsertBefore(format, sheetData);
        }

        if (columns.Count > 0)
        {
            worksheet.InsertBefore(new Columns(columns), sheetData);
        }
    }

    // Returns the index of the added cell format
    public static uint AddFillFormat(SpreadsheetDocument document, string color)
    {
        var stylesheet = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        stylesheet.Fills!.Append(new Fill(new PatternFill(new ForegroundColor { Rgb = color }) { PatternType = PatternValues.Solid }));
        stylesheet.CellFormats!.Append(new CellFormat { FillId = (uint)stylesheet.Fills.Elements<Fill>().Count() - 1, ApplyFill = true });
        return (uint)stylesheet.CellFormats.Elements<CellFormat>().Count() - 1;
    }

    public static void SetDefinedNames(SpreadsheetDocument document, params IEnumerable<DefinedName> names) =>
        document.WorkbookPart!.Workbook!.DefinedNames = new DefinedNames(names);

    // The pictures refer to the image as rId1
    public static void SetDrawing(SpreadsheetDocument document, string anchors, byte[]? image = null)
    {
        var worksheet = GetWorksheet(document);
        var worksheetPart = worksheet.WorksheetPart!;
        var drawingsPart = worksheetPart.AddNewPart<DrawingsPart>();
        if (image is not null)
        {
            using var imageStream = new MemoryStream(image, writable: false);
            drawingsPart.AddImagePart(ImagePartType.Png, "rId1").FeedData(imageStream);
        }

        const string namespaces =
            "xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" " +
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes($"<xdr:wsDr {namespaces}>{anchors}</xdr:wsDr>"));
        drawingsPart.FeedData(stream);
        worksheet.InsertBefore(new Drawing { Id = worksheetPart.GetIdOfPart(drawingsPart) }, worksheet.GetFirstChild<TableParts>());
    }

    // Rewrites an ARGB value in the stylesheet (e.g. into the 00RRGGBB form openpyxl writes for 6-digit colors)
    public static void ReplaceRgbColor(SpreadsheetDocument document, string source, string replacement)
    {
        foreach (var color in document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Descendants<ColorType>())
        {
            if (color.Rgb?.Value == source)
            {
                color.Rgb = replacement;
            }
        }
    }
}
