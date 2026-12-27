namespace OysterReport.Internal;

using OysterReport.Internal.Pdf;

//--------------------------------------------------------------------------------
// Pipeline plan
//--------------------------------------------------------------------------------

[Flags]
internal enum PdfCellSides
{
    None = 0,
    Left = 1,
    Top = 2,
    Right = 4,
    Bottom = 8
}

internal sealed record PdfImageRenderInfo
{
    public string Name { get; init; } = string.Empty;

    public ReportRect Bounds { get; init; }

    public ReportRect? ClipBounds { get; init; }

    public ReportImageFit Fit { get; init; } = ReportImageFit.Fill;

    public bool InCell { get; init; }

    public ReadOnlyMemory<byte> ImageBytes { get; init; }
}

internal sealed record PdfHeaderFooterRenderInfo
{
    public string? HeaderText { get; init; }

    public string? FooterText { get; init; }

    public double Left { get; init; }

    public double Width { get; init; }

    public double HeaderTop { get; init; }

    public double FooterBottom { get; init; }

    public int ScalePercent { get; init; } = PrintUnits.FullScalePercent;
}

internal readonly record struct PdfCellRenderInfo
{
    internal required ReportCell Cell { get; init; }

    public string CellAddress => Cell.Address;

    public required string BackgroundColorHex { get; init; }

    public ReportRect OuterBounds { get; init; }

    public CellText? Text { get; init; }

    public int TextLeft { get; init; }

    public int TextTop { get; init; }

    public TextBox? TextClip { get; init; }

    public PdfCellSides CutSides { get; init; }

    public bool IsOverflowText { get; init; }
}

internal sealed record PdfRenderPagePlan
{
    public int PageNumber { get; init; }

    public int TotalPages { get; init; }

    public ReportRect PageBounds { get; init; }

    public ReportRect PrintableBounds { get; init; }

    public int ScalePercent { get; init; } = PrintUnits.FullScalePercent;

    public double Scale => (double)ScalePercent / PrintUnits.FullScalePercent;

    public double PointsPerDot => PrintUnits.ToPoint(1d) / Scale;

    public PdfHeaderFooterRenderInfo HeaderFooter { get; init; } = new();

    public PrintPage Page { get; init; }
}

internal sealed record PdfRenderSheetPlan
{
    public string SheetName { get; init; } = string.Empty;

    public string FileName { get; init; } = string.Empty;

    public PrintLayout? Layout { get; init; }

    public IReadOnlyList<PdfRenderPagePlan> Pages { get; init; } = [];
}

//--------------------------------------------------------------------------------
// Planner
//--------------------------------------------------------------------------------

internal static class PdfRenderPlanner
{
    //--------------------------------------------------------------------------------
    // Build
    //--------------------------------------------------------------------------------

    public static IReadOnlyList<PdfRenderSheetPlan> BuildPlan(ReportWorkbook workbook, ReportRenderOption? renderOption = null, bool includesHidden = false, PdfFontManager? fonts = null) =>
        BuildPlan([workbook], renderOption, includesHidden, fonts);

    public static IReadOnlyList<PdfRenderSheetPlan> BuildPlan(IEnumerable<ReportWorkbook> documents, ReportRenderOption? renderOption = null, bool includesHidden = false, PdfFontManager? fonts = null)
    {
        var effectiveOptions = renderOption ?? new ReportRenderOption();
        fonts ??= new PdfFontManager(null, FontLocator.Create(effectiveOptions));
        var results = new List<PdfRenderSheetPlan>();
        ReportSheet? firstSheet = null;
        foreach (var document in documents)
        {
            AddDocumentPlans(document, effectiveOptions, includesHidden, fonts, results);
            firstSheet ??= document.Sheets.Count > 0 ? document.Sheets[0] : null;
        }

        if ((firstSheet is not null) && results.TrueForAll(static x => x.Pages.Count == 0))
        {
            results[0] = results[0] with { Pages = [CreateBlankPage(firstSheet, effectiveOptions)] };
        }

        return results;
    }

    private static void AddDocumentPlans(ReportWorkbook document, ReportRenderOption renderOption, bool includesHidden, PdfFontManager fonts, List<PdfRenderSheetPlan> results)
    {
        var sheetPlans = document.Sheets.Select(x => BuildSheetPlan(x, document.MeasurementProfile, renderOption, includesHidden, fonts)).ToList();
        var totalPages = sheetPlans.Sum(static x => x.Pages.Count);

        var pageIndex = 0;
        var pageNumber = 1;
        var previousTemplateIndex = -1;
        for (var i = 0; i < sheetPlans.Count; i++)
        {
            var sheet = document.Sheets[i];
            if (sheetPlans[i].Pages.Count > 0)
            {
                pageNumber = (sheet.TemplateIndex != previousTemplateIndex) && (sheet.PageSetup.FirstPageNumber is { } firstPageNumber) ? firstPageNumber : pageNumber;
                previousTemplateIndex = sheet.TemplateIndex;
            }

            var pages = new List<PdfRenderPagePlan>(sheetPlans[i].Pages.Count);
            foreach (var page in sheetPlans[i].Pages)
            {
                pages.Add(page with
                {
                    PageNumber = pageNumber,
                    TotalPages = totalPages,
                    HeaderFooter = BuildHeaderFooter(sheet, page, pageIndex)
                });
                pageNumber++;
                pageIndex++;
            }

            results.Add(sheetPlans[i] with { FileName = document.Metadata.FileName, Pages = pages });
        }
    }

    private static PdfRenderSheetPlan BuildSheetPlan(ReportSheet sheet, ReportMeasurementProfile profile, ReportRenderOption renderOption, bool includesHidden, PdfFontManager fonts)
    {
        var plan = new PdfRenderSheetPlan { SheetName = sheet.Name };
        if (sheet.IsHidden && !includesHidden)
        {
            return plan;
        }

        var layout = new PrintLayout(sheet, ResolvePageBounds(sheet.PageSetup, renderOption), x => new CellTextStyles(fonts, profile, renderOption, x));
        return layout.Pages.Count == 0 ? plan : plan with { Layout = layout, Pages = layout.Pages.Select(x => CreatePage(layout, x)).ToList() };
    }

    private static PdfRenderPagePlan CreatePage(PrintLayout layout, PrintPage page) =>
        new()
        {
            PageBounds = layout.PageBounds,
            PrintableBounds = layout.PrintableBounds,
            ScalePercent = layout.ScalePercent,
            Page = page
        };

    private static PdfRenderPagePlan CreateBlankPage(ReportSheet sheet, ReportRenderOption renderOption)
    {
        var layout = new PrintLayout(sheet, ResolvePageBounds(sheet.PageSetup, renderOption));
        var page = CreatePage(layout, default) with { PageNumber = sheet.PageSetup.FirstPageNumber ?? 1, TotalPages = 1 };
        return page with { HeaderFooter = BuildHeaderFooter(sheet, page, 0) };
    }

    //--------------------------------------------------------------------------------
    // Page bounds
    //--------------------------------------------------------------------------------

    private static ReportRect ResolvePageBounds(ReportPageSetup pageSetup, ReportRenderOption renderOption)
    {
        // Determines the page bounding rectangle (pt) from paper size and orientation.
        var (width, height) = renderOption.PageSizeResolver(pageSetup.PaperSize);
        return pageSetup.Orientation == PageOrientation.Landscape
            ? new ReportRect { X = 0, Y = 0, Width = height, Height = width }
            : new ReportRect { X = 0, Y = 0, Width = width, Height = height };
    }

    //--------------------------------------------------------------------------------
    // Header / Footer
    //--------------------------------------------------------------------------------

    private static PdfHeaderFooterRenderInfo BuildHeaderFooter(ReportSheet sheet, PdfRenderPagePlan page, int pageIndex)
    {
        var isFirstPage = pageIndex == 0;
        var isEvenPage = (pageIndex % 2) != 0;
        var headerText = sheet.HeaderFooter.DifferentFirst && isFirstPage
            ? sheet.HeaderFooter.FirstHeader
            : sheet.HeaderFooter.DifferentOddEven && isEvenPage
                ? sheet.HeaderFooter.EvenHeader
                : sheet.HeaderFooter.OddHeader;
        var footerText = sheet.HeaderFooter.DifferentFirst && isFirstPage
            ? sheet.HeaderFooter.FirstFooter
            : sheet.HeaderFooter.DifferentOddEven && isEvenPage
                ? sheet.HeaderFooter.EvenFooter
                : sheet.HeaderFooter.OddFooter;

        return new PdfHeaderFooterRenderInfo
        {
            HeaderText = headerText,
            FooterText = footerText,
            Left = page.PrintableBounds.X,
            Width = page.PrintableBounds.Width,
            HeaderTop = sheet.PageSetup.HeaderMarginPoint,
            FooterBottom = page.PageBounds.Height - sheet.PageSetup.FooterMarginPoint,
            ScalePercent = sheet.HeaderFooter.ScaleWithDocument ? page.ScalePercent : PrintUnits.FullScalePercent
        };
    }
}
