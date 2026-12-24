namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Theory]
    [InlineData(14, "ja-JP", "2025/1/15")]
    [InlineData(14, "ja", "2025/1/15")]
    [InlineData(14, "en-US", "01-15-25")]
    [InlineData(22, "ja-JP", "2025/1/15 13:05")]
    [InlineData(22, "en-US", "1/15/25 13:05")]
    [InlineData(58, "ja-JP", "令和7年1月15日")]
    public void NumberFormatShouldFollowCulture(int numberFormatId, string culture, string expected)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var cell = workbook.AddWorksheet("Report").Cell("A1");
            cell.Value = 45672.54524305555;
            cell.Style.NumberFormat.NumberFormatId = numberFormatId;
        });

        // Act
        using var workbook = new TemplateWorkbook(stream, new ReportRenderOption { Culture = CultureInfo.GetCultureInfo(culture) });

        // Assert
        Assert.Equal(expected, workbook.GetSheet("Report").GetCellText(1, 1));
    }

    [Fact]
    public void NumberFormatShouldFollowCurrentCultureWhenCultureNotSpecified()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var cell = workbook.AddWorksheet("Report").Cell("A1");
            cell.Value = 45672;
            cell.Style.NumberFormat.NumberFormatId = 14;
        });

        // Act
        var culture = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("ja-JP");
        try
        {
            using var workbook = new TemplateWorkbook(stream);

            // Assert
            Assert.Equal("2025/1/15", workbook.GetSheet("Report").GetCellText(1, 1));
        }
        finally
        {
            CultureInfo.CurrentCulture = culture;
        }
    }

    [Fact]
    public void NumberFormatShouldApplyToEachCell()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = 1234.5;
            sheet.Cell("A2").Value = 1234.5;
            sheet.Cell("A2").Style.NumberFormat.Format = "#,##0";
            sheet.Cell("A3").Value = 1234.5;
            sheet.Cell("A3").Style.NumberFormat.Format = "0.00";
        });

        // Act
        using var workbook = new TemplateWorkbook(stream);

        // Assert
        var sheet = workbook.GetSheet("Report");
        Assert.Equal("1234.5", sheet.GetCellText(1, 1));
        Assert.Equal("1,235", sheet.GetCellText(2, 1));
        Assert.Equal("1234.50", sheet.GetCellText(3, 1));
    }

    [Fact]
    public void NumberFormatShouldApplyTextSectionToBoolean()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = true;
            sheet.Cell("A2").Value = false;
            sheet.Cell("A2").Style.NumberFormat.Format = "@\"様\"";
            sheet.Cell("A3").Value = true;
            sheet.Cell("A3").Style.NumberFormat.Format = ";;;";
        });

        // Act
        using var workbook = new TemplateWorkbook(stream);

        // Assert
        var sheet = workbook.GetSheet("Report");
        Assert.Equal("TRUE", sheet.GetCellText(1, 1));
        Assert.Equal("FALSE様", sheet.GetCellText(2, 1));
        Assert.Equal(string.Empty, sheet.GetCellText(3, 1));
    }

    [Fact]
    public void NumberFormatShouldNotApplyTextSectionToError()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var cell = workbook.AddWorksheet("Report").Cell("A1");
            cell.Value = XLError.NoValueAvailable;
            cell.Style.NumberFormat.Format = "@\"様\"";
        });

        // Act
        using var workbook = new TemplateWorkbook(stream);

        // Assert
        Assert.Equal("#N/A", workbook.GetSheet("Report").GetCellText(1, 1));
    }

    [Fact]
    public void NumberFormatShouldApplyTextSectionToPlaceholder()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var cell = workbook.AddWorksheet("Report").Cell("A1");
            cell.Value = "{{Name}}";
            cell.Style.NumberFormat.Format = "@\"様\"";
        });

        // Act
        using var workbook = new TemplateWorkbook(stream);
        var sheet = workbook.GetSheet("Report");
        sheet.ReplacePlaceholder("Name", "山田太郎");

        // Assert
        Assert.Equal("山田太郎様", sheet.GetCellText(1, 1));
    }

    [Fact]
    public void NumberFormatShouldRenderColorOfSection()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = -111;
            sheet.Cell("A2").Value = 222;
            sheet.Range("A1:A2").Style.NumberFormat.Format = "#,##0;[Red]-#,##0";
            sheet.Range("A1:A2").Style.Font.FontColor = XLColor.FromArgb(0, 0, 255);
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(NumberFormatShouldRenderColorOfSection), stream);

        // Assert
        Assert.Equal((1d, 0d, 0d), GetLetterColor(pdfBytes, "1"));
        Assert.Equal((0d, 0d, 1d), GetLetterColor(pdfBytes, "2"));
    }

    [Fact]
    public void NumberFormatShouldNotKeepColorOfNumberWhenTextSet()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = -111;
            sheet.Cell("A1").Style.NumberFormat.Format = "#,##0;[Red]-#,##0";
            sheet.Cell("A2").Value = "{{Name}}";
            sheet.Cell("A2").Style.NumberFormat.Format = "[Red]@";
        });

        // Act
        using var workbook = new TemplateWorkbook(stream);
        var sheet = workbook.GetSheet("Report");
        sheet.SetCellValue(1, 1, "111");
        sheet.ReplacePlaceholder("Name", "222");
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(NumberFormatShouldNotKeepColorOfNumberWhenTextSet), workbook);

        // Assert
        Assert.Equal((0d, 0d, 0d), GetLetterColor(pdfBytes, "1"));
        Assert.Equal((1d, 0d, 0d), GetLetterColor(pdfBytes, "2"));
    }

    [Fact]
    public void NumberFormatShouldKeepColorOfTextAfterTextIsCleared()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var cell = workbook.AddWorksheet("Report").Cell("A1");
            cell.Value = "{{Name}}";
            cell.Style.NumberFormat.Format = "[Red]@";
        });

        // Act
        using var workbook = new TemplateWorkbook(stream);
        var sheet = workbook.GetSheet("Report");
        sheet.ReplacePlaceholder("Name", string.Empty);
        sheet.SetCellValue(1, 1, "1");
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(NumberFormatShouldKeepColorOfTextAfterTextIsCleared), workbook);

        // Assert
        Assert.Equal((1d, 0d, 0d), GetLetterColor(pdfBytes, "1"));
    }

    private static (double R, double G, double B) GetLetterColor(byte[] pdfBytes, string letter) =>
        Assert.Single(TestHelper.GetLetters(pdfBytes, 1).Where(x => x.Value == letter).Select(static x => x.FillColor.ToRGBValues()).Distinct());
}
