namespace OysterReport.Tests;

using DocumentFormat.OpenXml.Packaging;

public sealed partial class FeatureTests
{
    [Fact]
    public void PageSetupShouldProduceA4Dimensions()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "A4Page";
            sheet.PageSetup.PaperSize = XLPaperSize.A4Paper;
            sheet.PageSetup.PageOrientation = XLPageOrientation.Portrait;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PageSetupShouldProduceA4Dimensions), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var (width, height) = TestHelper.GetPageSize(pdfBytes, 1);
        Assert.Equal(595.28d, width, 0);
        Assert.Equal(841.89d, height, 0);
    }

    [Fact]
    public void PageSetupShouldProduceA4LandscapeDimensions()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "A4Landscape";
            sheet.PageSetup.PaperSize = XLPaperSize.A4Paper;
            sheet.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PageSetupShouldProduceA4LandscapeDimensions), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var (width, height) = TestHelper.GetPageSize(pdfBytes, 1);
        Assert.Equal(841.89d, width, 0);
        Assert.Equal(595.28d, height, 0);
    }

    [Fact]
    public void PageSetupShouldCenterHorizontally()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Centered";
            sheet.PageSetup.CenterHorizontally = true;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PageSetupShouldCenterHorizontally), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("Centered", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void PageSetupShouldGenerateMultiplePagesForOverflow()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.PageSetup.PaperSize = XLPaperSize.A4Paper;
            for (var row = 1; row <= 60; row++)
            {
                sheet.Cell(row, 1).Value = $"Row{row:D2}";
                sheet.Row(row).Height = 20d;
            }
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(PageSetupShouldGenerateMultiplePagesForOverflow),
            stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Equal(2, TestHelper.GetPageCount(pdfBytes));
        Assert.Contains("Row01", TestHelper.GetPageText(pdfBytes, 1), StringComparison.Ordinal);
        Assert.Contains("Row60", TestHelper.GetPageText(pdfBytes, 2), StringComparison.Ordinal);
    }

    [Fact]
    public void PageSetupShouldApplyManualPageBreak()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Page1Content";
            sheet.Cell("A2").Value = "Page2Content";
            sheet.PageSetup.AddHorizontalPageBreak(1);
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PageSetupShouldApplyManualPageBreak), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Equal(2, TestHelper.GetPageCount(pdfBytes));
        Assert.Contains("Page1Content", TestHelper.GetPageText(pdfBytes, 1), StringComparison.Ordinal);
        Assert.Contains("Page2Content", TestHelper.GetPageText(pdfBytes, 2), StringComparison.Ordinal);
    }

    //--------------------------------------------------------------------------------
    // Paper size
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(null, 612d, 792d)]
    [InlineData(1u, 612d, 792d)]
    [InlineData(4u, 1224d, 792d)]
    [InlineData(5u, 612d, 1008d)]
    [InlineData(8u, 841.89d, 1190.55d)]
    [InlineData(9u, 595.28d, 841.89d)]
    [InlineData(11u, 419.53d, 595.28d)]
    [InlineData(12u, 728.5d, 1031.81d)]
    [InlineData(13u, 515.91d, 728.5d)]
    [InlineData(43u, 283.46d, 419.53d)]
    public void PageSetupShouldUsePaperSize(uint? paperSize, double width, double height)
    {
        // Arrange: Excel omits the attribute only for Letter
        using var stream = CreatePagingWorkbook(1, 1, postProcess: document => SetPaperSize(document, paperSize));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PageSetupShouldUsePaperSize)}_{paperSize}", stream);

        // Assert
        var (actualWidth, actualHeight) = TestHelper.GetPageSize(pdfBytes, 1);
        Assert.Equal(width, actualWidth, 2);
        Assert.Equal(height, actualHeight, 2);
    }

    [Fact]
    public void PageSetupShouldUseA4WhenNotDefined()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 1, postProcess: static document => GetPageSetup(document).Remove());

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PageSetupShouldUseA4WhenNotDefined), stream);

        // Assert
        var (width, height) = TestHelper.GetPageSize(pdfBytes, 1);
        Assert.Equal(595.28d, width, 2);
        Assert.Equal(841.89d, height, 2);
    }

    [Theory]
    [InlineData(false, null, 0)]
    [InlineData(true, null, 1)]
    [InlineData(true, 0u, 0)]
    [InlineData(true, 8u, 8)]
    [InlineData(true, 256u, 256)]
    public void PageSetupShouldPassPaperSizeToResolver(bool hasPageSetup, uint? paperSize, int expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 1, postProcess: document =>
        {
            SetPaperSize(document, paperSize);
            if (!hasPageSetup)
            {
                GetPageSetup(document).Remove();
            }
        });
        using var workbook = new TemplateWorkbook(stream);
        var paperSizes = new List<PaperSize>();
        var engine = new OysterReportEngine
        {
            RenderingOptions =
            {
                PageSizeResolver = x =>
                {
                    paperSizes.Add(x);
                    return (300d, 400d);
                }
            }
        };

        // Act
        using var output = new MemoryStream();
        engine.GeneratePdf(workbook, output);

        // Assert
        Assert.Equal(expected, (int)Assert.Single(paperSizes));
        Assert.Equal((300d, 400d), TestHelper.GetPageSize(output.ToArray(), 1));
    }

    private static void SetPaperSize(SpreadsheetDocument document, uint? paperSize) =>
        GetPageSetup(document).PaperSize = paperSize is { } value ? new DocumentFormat.OpenXml.UInt32Value(value) : null;

    //--------------------------------------------------------------------------------
    // Position
    //--------------------------------------------------------------------------------

    [Fact]
    public void PageSetupShouldStartSheetAtFirstRowAndColumn()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(3, 3, static sheet =>
        {
            sheet.Range("A1:C3").Clear();
            sheet.Cell("C3").Style.Fill.BackgroundColor = XLColor.Red;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PageSetupShouldStartSheetAtFirstRowAndColumn), stream);

        // Assert: the blank rows and columns before C3 keep their place
        AssertRect(36d + (110.4d * 2), 36d + (90.6d * 2), 110.4d, 90.6d, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d))));
    }

    [Theory]
    [InlineData(false, false, 36d, 36d, 36d)]
    [InlineData(true, false, 186.24d, 36d, 36d)]
    [InlineData(false, true, 36d, 57.6d, 238.8d)]
    [InlineData(true, true, 186.24d, 57.6d, 238.8d)]
    public void PageSetupShouldCenterEachPage(bool horizontally, bool vertically, double x, double firstPageY, double secondPageY)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(12, 2, sheet =>
        {
            sheet.Cell("A9").Style.Fill.BackgroundColor = XLColor.Red;
            sheet.PageSetup.CenterHorizontally = horizontally;
            sheet.PageSetup.CenterVertically = vertically;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PageSetupShouldCenterEachPage)}_{horizontally}_{vertically}", stream);

        // Assert
        AssertRect(x, firstPageY, 110.4d, 90.6d, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d))));
        AssertRect(x, secondPageY, 110.4d, 90.6d, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 2, (1d, 0d, 0d))));
    }

    [Theory]
    [InlineData(-2, -8, 0)]
    [InlineData(0, -8, -8)]
    [InlineData(9, -4, -4)]
    [InlineData(10, -3, -3)]
    [InlineData(17, 0, 0)]
    [InlineData(18, 1, 1)]
    public void PageSetupShouldCenterFullPage(int blankDots, int expectedLeft, int expectedTop)
    {
        // Arrange: the cell is 920 x 755 dots, and a column does not exceed the page
        using var stream = CreatePagingWorkbook(1, 1, sheet =>
        {
            sheet.PageSetup.CenterHorizontally = true;
            sheet.PageSetup.CenterVertically = true;
            sheet.PageSetup.Margins.Right = (4961d - 300d - 920d - blankDots + 0.5d) / 600d;
            sheet.PageSetup.Margins.Bottom = (7016d - 300d - 755d - blankDots + 0.5d) / 600d;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(PageSetupShouldCenterFullPage)}_{blankDots}", stream);

        // Assert
        var width = (920d + Math.Min(blankDots, 0)) * 0.12d;
        AssertRect(36d + (expectedLeft * 0.12d), 36d + (expectedTop * 0.12d), width, 90.6d, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d))));
    }

    [Fact]
    public void PageSetupShouldTruncateMarginsToPrinterDots()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 1, static sheet =>
        {
            sheet.PageSetup.Margins.Left = 1.015d;
            sheet.PageSetup.Margins.Top = 0.7499d;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(PageSetupShouldTruncateMarginsToPrinterDots), stream);

        // Assert: 608 and 449 dots
        AssertRect(72.96d, 53.88d, 110.4d, 90.6d, Assert.Single(TestHelper.GetFilledRects(pdfBytes, 1, (1d, 0d, 0d))));
    }

    private static void AssertRect(double x, double y, double width, double height, ReportRect actual)
    {
        Assert.Equal(x, actual.X, 2);
        Assert.Equal(y, actual.Y, 2);
        Assert.Equal(width, actual.Width, 2);
        Assert.Equal(height, actual.Height, 2);
    }
}
