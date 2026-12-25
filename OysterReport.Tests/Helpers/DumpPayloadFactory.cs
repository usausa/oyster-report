namespace OysterReport.Tests.Helpers;

using System.Text.Json.Serialization;

internal static class DumpPayloadFactory
{
    public static readonly JsonSerializerOptions SerializerOptions = new()
    {
        WriteIndented = true,
        Converters = { new CellTextConverter() }
    };

    public static object CreateWorkbookPayload(ReportWorkbook workbook) =>
        new
        {
            workbook.Metadata,
            workbook.MeasurementProfile,
            Sheets = workbook.Sheets.Select(sheet => new
            {
                sheet.Name,
                sheet.ShowGridLines,
                Rows = sheet.Rows.Select(row => new
                {
                    row.Index,
                    row.HeightPoint,
                    row.IsHidden,
                    row.OutlineLevel
                }),
                Columns = sheet.Columns.Select(column => new
                {
                    column.Index,
                    column.WidthPoint,
                    column.IsHidden,
                    column.OutlineLevel,
                    column.OriginalExcelWidth
                }),
                Cells = sheet.Cells.Select(cell => new
                {
                    cell.Row,
                    cell.Column,
                    cell.Address,
                    cell.DisplayText
                }),
                sheet.MergedRanges,
                sheet.Images,
                sheet.PageSetup,
                sheet.HeaderFooter,
                sheet.PrintAreas,
                sheet.HorizontalPageBreaks,
                sheet.VerticalPageBreaks
            })
        };

    public static object CreatePdfPreparationPayload(ReportRenderContext context) =>
        new
        {
            Workbook = CreateWorkbookPayload(context.Workbook),
            RenderPlan = context.SheetPlans.Select((x, i) => CreateSheetPlanPayload(context.Workbook.Sheets[i], x)),
            Environment = new
            {
                OperatingSystem = System.Runtime.InteropServices.RuntimeInformation.OSDescription,
                Architecture = System.Runtime.InteropServices.RuntimeInformation.ProcessArchitecture.ToString(),
                Culture = CultureInfo.CurrentCulture.Name,
                Framework = System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription
            }
        };

    private static object CreateSheetPlanPayload(ReportSheet sheet, PdfRenderSheetPlan sheetPlan) =>
        new
        {
            sheetPlan.SheetName,
            sheetPlan.FileName,
            Pages = sheetPlan.Pages.Select((page, i) => TestHelper.ComposePage(sheet, sheetPlan, i, (cells, images) => JsonSerializer.SerializeToNode(
                new
                {
                    page.PageNumber,
                    page.TotalPages,
                    page.PageBounds,
                    page.PrintableBounds,
                    page.Scale,
                    page.HeaderFooter,
                    Cells = cells,
                    Images = images
                },
                SerializerOptions)))
        };

    private sealed class CellTextConverter : JsonConverter<CellText>
    {
        public override CellText Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) => throw new NotSupportedException();

        public override void Write(Utf8JsonWriter writer, CellText value, JsonSerializerOptions options) =>
            JsonSerializer.Serialize(writer, new { value.Text, value.Direction, Runs = value.Runs.ToArray(), Rules = value.Rules.ToArray(), value.HasHiddenLine }, options);
    }
}
