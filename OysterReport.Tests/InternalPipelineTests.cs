namespace OysterReport.Tests;

public sealed class InternalPipelineTests
{
    [Fact]
    public void WritePdfShouldProduceValidPdfBinary()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Hello";
            sheet.Cell("A2").Value = "World";
        });

        using var template = new TemplateWorkbook(stream);
        var workbook = template.ReportWorkbook;
        var renderPlan = PdfRenderPlanner.BuildPlan(workbook);
        using var output = new MemoryStream();

        var context = new ReportRenderContext
        {
            Workbook = workbook,
            SheetPlans = renderPlan
        };

        // Act
        PdfGenerator.WritePdf(context, output);

        output.Position = 0;
        using var reader = new StreamReader(output, leaveOpen: true);
        var header = reader.ReadLine();

        // Assert
        Assert.NotNull(header);
        Assert.StartsWith("%PDF", header, StringComparison.Ordinal);
    }

    [Fact]
    public void GeneratePdfShouldPassBoldAndItalicFlagsToFontResolver()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");

            var boldCell = sheet.Cell("A1");
            boldCell.Value = "Bold";
            boldCell.Style.Font.FontName = "CustomEmbeddedFont";
            boldCell.Style.Font.Bold = true;

            var italicCell = sheet.Cell("A2");
            italicCell.Value = "Italic";
            italicCell.Style.Font.FontName = "CustomEmbeddedFont";
            italicCell.Style.Font.Italic = true;
        });

        using var template = new TemplateWorkbook(stream);
        var resolver = new TrackingEmbeddedFontResolver(GetEmbeddedFontBytes());
        var engine = new OysterReportEngine { FontResolver = resolver };
        using var output = new MemoryStream();

        // Act
        engine.GeneratePdf(template, output);

        // Assert
        Assert.Contains(resolver.Requests, request => request is { FamilyName: "CustomEmbeddedFont", Bold: true });
        Assert.Contains(resolver.Requests, request => request is { FamilyName: "CustomEmbeddedFont", Italic: true });
    }

    [Fact]
    public void CreateRenderContextShouldKeepLayoutIndependentFromFontResolver()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            workbook.Style.Font.FontName = "Arial";
            workbook.Style.Font.FontSize = 10d;

            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Hello";
            sheet.Column(1).Width = 12d;
            sheet.PageSetup.CenterHorizontally = true;
        });

        using var template1 = new TemplateWorkbook(stream);
        var baselineEngine = new OysterReportEngine();
        var baselineContext = baselineEngine.CreateRenderContext(template1);

        stream.Position = 0;
        using var template2 = new TemplateWorkbook(stream);
        var resolvedEngine = new OysterReportEngine
        {
            FontResolver = new EmbeddedFontResolver(GetEmbeddedFontBytes())
        };
        var resolvedContext = resolvedEngine.CreateRenderContext(template2);

        // Act
        var baselinePage = Assert.Single(baselineContext.SheetPlans[0].Pages);
        var resolvedPage = Assert.Single(resolvedContext.SheetPlans[0].Pages);
        var baselineCell = TestHelper.ComposePage(baselineContext.Workbook.Sheets[0], baselineContext.SheetPlans[0]).Cells[0];
        var resolvedCell = TestHelper.ComposePage(resolvedContext.Workbook.Sheets[0], resolvedContext.SheetPlans[0]).Cells[0];

        // Assert
        Assert.Equal(baselinePage.PrintableBounds.X, resolvedPage.PrintableBounds.X, 3);
        Assert.Equal(baselinePage.PrintableBounds.Width, resolvedPage.PrintableBounds.Width, 3);
        Assert.Equal(baselineCell.OuterBounds.X, resolvedCell.OuterBounds.X, 3);
        Assert.Equal(baselineCell.OuterBounds.Width, resolvedCell.OuterBounds.Width, 3);
    }

    [Fact]
    public void BuildRenderPlanShouldUseConfiguredPageSizeResolver()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Hello";
            sheet.PageSetup.PaperSize = XLPaperSize.A4Paper;
        });

        using var template = new TemplateWorkbook(stream);
        var options = new ReportRenderOption
        {
            PageSizeResolver = static paperSize => paperSize == PaperSize.A4Paper ? (700d, 900d) : (595.28d, 841.89d)
        };

        // Act
        var renderPlan = PdfRenderPlanner.BuildPlan(template.ReportWorkbook, options);
        var page = Assert.Single(renderPlan[0].Pages);

        // Assert
        Assert.Equal(700d, page.PageBounds.Width, 3);
        Assert.Equal(900d, page.PageBounds.Height, 3);
    }

    [Fact]
    public void BuildRenderPlanShouldPreserveCellHeightForTextLayout()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Row(1).Height = 9.95d;
            var cell = sheet.Cell("A1");
            cell.Value = "担当：";
            cell.Style.Font.FontName = "ＭＳ Ｐゴシック";
            cell.Style.Font.FontSize = 10d;
            cell.Style.Alignment.Vertical = ClosedXML.Excel.XLAlignmentVerticalValues.Center;
        });

        // Act
        using var template = new TemplateWorkbook(stream);
        var renderPlan = PdfRenderPlanner.BuildPlan(template.ReportWorkbook);
        var page = renderPlan[0].Pages[0];
        var cell = TestHelper.ComposePage(template.ReportWorkbook.Sheets[0], renderPlan[0]).Cells.Single(static x => x.CellAddress == "A1");

        // Assert
        Assert.NotNull(cell.Text);
        Assert.Equal(cell.OuterBounds.Height, cell.Text.Height * page.PointsPerDot, 3);
    }

    [Theory]
    [InlineData(false, "A1 C1 D1")]
    [InlineData(true, "A1 B1 C1 D1")]
    public void ComposePageShouldSkipEmptyCellsWithoutFormat(bool hasTable, string expected)
    {
        // Arrange: B1 has only a number format, and a table may color empty cells
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Text";
            sheet.Cell("B1").Style.NumberFormat.Format = "0.00";
            sheet.Cell("C1").Style.Fill.BackgroundColor = ClosedXML.Excel.XLColor.Red;
            sheet.Cell("D1").Style.Border.BottomBorder = ClosedXML.Excel.XLBorderStyleValues.Thin;
            if (hasTable)
            {
                sheet.Range("A3:B4").CreateTable("Items");
            }
        });

        // Act
        using var template = new TemplateWorkbook(stream);
        var renderPlan = PdfRenderPlanner.BuildPlan(template.ReportWorkbook);
        var cells = TestHelper.ComposePage(template.ReportWorkbook.Sheets[0], renderPlan[0]).Cells;

        // Assert
        Assert.Equal(expected, String.Join(' ', cells.Where(static x => x.Cell.Row == 1).Select(static x => x.CellAddress)));
    }

    [Fact]
    public void DebugDumperShouldWriteWorkbookAndPdfPreparationAsJson()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Hello";
        });

        using var template = new TemplateWorkbook(stream);
        var engine = new OysterReportEngine();
        var context = engine.CreateRenderContext(template);
        var dumper = new ReportDebugDumper();

        // Act
        using var workbookDump = new MemoryStream();
        dumper.DumpWorkbook(context, workbookDump);
        var workbookJson = System.Text.Encoding.UTF8.GetString(workbookDump.ToArray());

        using var pdfPreparationDump = new MemoryStream();
        dumper.DumpPdfPreparation(context, pdfPreparationDump);
        var preparationJson = System.Text.Encoding.UTF8.GetString(pdfPreparationDump.ToArray());

        // Assert
        Assert.Contains("\"Sheets\"", workbookJson, StringComparison.Ordinal);
        Assert.Contains("\"RenderPlan\"", preparationJson, StringComparison.Ordinal);
    }

    private static byte[] GetEmbeddedFontBytes() =>
        File.ReadAllBytes(TestHelper.IpaExGothicFontPath);

    private sealed class EmbeddedFontResolver : IReportFontResolver
    {
        private readonly ReadOnlyMemory<byte> fontData;

        public EmbeddedFontResolver(ReadOnlyMemory<byte> fontData)
        {
            this.fontData = fontData;
        }

        public FontResolveInfo? ResolveTypeface(string familyName, bool bold, bool italic) =>
            String.Equals(familyName, "CustomEmbeddedFont", StringComparison.Ordinal)
                ? new FontResolveInfo("IPAexGothic")
                : null;

        public ReadOnlyMemory<byte>? GetFont(string faceName) =>
            String.Equals(faceName, "IPAexGothic", StringComparison.Ordinal)
                ? fontData
                : null;
    }

    private sealed class TrackingEmbeddedFontResolver : IReportFontResolver
    {
        private readonly ReadOnlyMemory<byte> fontData;

        public TrackingEmbeddedFontResolver(ReadOnlyMemory<byte> fontData)
        {
            this.fontData = fontData;
        }

        public List<(string FamilyName, bool Bold, bool Italic)> Requests { get; } = [];

        public FontResolveInfo? ResolveTypeface(string familyName, bool bold, bool italic)
        {
            Requests.Add((familyName, bold, italic));
            return String.Equals(familyName, "CustomEmbeddedFont", StringComparison.Ordinal)
                ? new FontResolveInfo("IPAexGothic")
                : null;
        }

        public ReadOnlyMemory<byte>? GetFont(string faceName) =>
            String.Equals(faceName, "IPAexGothic", StringComparison.Ordinal)
                ? fontData
                : null;
    }
}
