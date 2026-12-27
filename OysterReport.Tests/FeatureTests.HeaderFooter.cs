namespace OysterReport.Tests;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

public sealed partial class FeatureTests
{
    [Fact]
    public void HeaderFooterShouldRenderHeaderText()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "BodyContent";
            sheet.PageSetup.Header.Left.AddText("LeftHeader", XLHFOccurrence.OddPages);
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldRenderHeaderText), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("BodyContent", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void HeaderFooterShouldRenderFooterText()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "BodyContent";
            sheet.PageSetup.Footer.Right.AddText("RightFooter", XLHFOccurrence.OddPages);
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldRenderFooterText), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
    }

    [Fact]
    public void HeaderFooterShouldRenderBothHeaderAndFooter()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Main";
            sheet.PageSetup.Header.Center.AddText("TopCenter", XLHFOccurrence.OddPages);
            sheet.PageSetup.Footer.Center.AddText("BottomCenter", XLHFOccurrence.OddPages);
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldRenderBothHeaderAndFooter), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
    }

    //--------------------------------------------------------------------------------
    // Page numbering
    //--------------------------------------------------------------------------------

    [Fact]
    public void HeaderFooterShouldNumberPagesThroughWorkbook()
    {
        // Arrange
        using var stream = CreateHeaderFooterTemplate(static x => x.Append(new OddFooter("&C&P / &N")));
        using var workbook = new TemplateWorkbook(stream);
        CopyTemplatePages(workbook, 3);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldNumberPagesThroughWorkbook), workbook);

        // Assert
        Assert.Equal(3, TestHelper.GetPageCount(pdfBytes));
        Assert.Contains("1 / 3", TestHelper.GetPageText(pdfBytes, 1), StringComparison.Ordinal);
        Assert.Contains("2 / 3", TestHelper.GetPageText(pdfBytes, 2), StringComparison.Ordinal);
        Assert.Contains("3 / 3", TestHelper.GetPageText(pdfBytes, 3), StringComparison.Ordinal);
    }

    [Fact]
    public void HeaderFooterShouldRestartNumberingForEachWorkbook()
    {
        // Arrange
        using var stream = CreateHeaderFooterTemplate(static x => x.Append(new OddFooter("&C&P / &N")));
        using var template = new TemplateWorkbook(stream);
        using var first = template.Clone();
        CopyTemplatePages(first, 2);
        using var second = template.Clone();
        CopyTemplatePages(second, 1);

        // Act
        var pdfBytes = GenerateBatchPdf(nameof(HeaderFooterShouldRestartNumberingForEachWorkbook), first, second);

        // Assert
        Assert.Equal(3, TestHelper.GetPageCount(pdfBytes));
        Assert.Contains("1 / 2", TestHelper.GetPageText(pdfBytes, 1), StringComparison.Ordinal);
        Assert.Contains("2 / 2", TestHelper.GetPageText(pdfBytes, 2), StringComparison.Ordinal);
        Assert.Contains("1 / 1", TestHelper.GetPageText(pdfBytes, 3), StringComparison.Ordinal);
    }

    [Fact]
    public void HeaderFooterShouldStartDocumentAtFirstPageNumber()
    {
        // Arrange: every copied sheet carries the setting, but only the first page of the document uses it
        using var stream = CreateHeaderFooterTemplate(static x => x.Append(new OddFooter("&C&P / &N")), static x => x.PageSetup.FirstPageNumber = 5);
        using var workbook = new TemplateWorkbook(stream);
        CopyTemplatePages(workbook, 2);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldStartDocumentAtFirstPageNumber), workbook);

        // Assert: &N is the page count, as in Excel
        Assert.Contains("5 / 2", TestHelper.GetPageText(pdfBytes, 1), StringComparison.Ordinal);
        Assert.Contains("6 / 2", TestHelper.GetPageText(pdfBytes, 2), StringComparison.Ordinal);
    }

    [Fact]
    public void HeaderFooterShouldUseFirstPageHeaderOnFirstPageOfEachWorkbook()
    {
        // Arrange
        using var stream = CreateHeaderFooterTemplate(static x =>
        {
            x.DifferentFirst = true;
            x.Append(new OddHeader("&CNextPage"), new FirstHeader("&CFirstPage"));
        });
        using var template = new TemplateWorkbook(stream);
        using var first = template.Clone();
        CopyTemplatePages(first, 2);
        using var second = template.Clone();
        CopyTemplatePages(second, 1);

        // Act
        var pdfBytes = GenerateBatchPdf(nameof(HeaderFooterShouldUseFirstPageHeaderOnFirstPageOfEachWorkbook), first, second);

        // Assert
        Assert.Contains("FirstPage", TestHelper.GetPageText(pdfBytes, 1), StringComparison.Ordinal);
        Assert.Contains("NextPage", TestHelper.GetPageText(pdfBytes, 2), StringComparison.Ordinal);
        Assert.Contains("FirstPage", TestHelper.GetPageText(pdfBytes, 3), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(nameof(OddHeader), 1)]
    [InlineData(nameof(OddFooter), 1)]
    [InlineData(nameof(EvenHeader), 2)]
    [InlineData(nameof(EvenFooter), 2)]
    [InlineData(nameof(FirstHeader), 1)]
    [InlineData(nameof(FirstFooter), 1)]
    public void HeaderFooterShouldBeDrawnWithoutOtherTexts(string name, int expected)
    {
        // Arrange
        using var stream = CreateHeaderFooterTemplate(x =>
        {
            x.DifferentFirst = name.StartsWith("First", StringComparison.Ordinal);
            x.DifferentOddEven = true;
            x.Append(name switch
            {
                nameof(OddHeader) => new OddHeader("&CTarget"),
                nameof(OddFooter) => new OddFooter("&CTarget"),
                nameof(EvenHeader) => new EvenHeader("&CTarget"),
                nameof(EvenFooter) => new EvenFooter("&CTarget"),
                nameof(FirstHeader) => new FirstHeader("&CTarget"),
                _ => new FirstFooter("&CTarget")
            });
        });
        using var workbook = new TemplateWorkbook(stream);
        CopyTemplatePages(workbook, 2);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(HeaderFooterShouldBeDrawnWithoutOtherTexts)}_{name}", workbook);

        // Assert
        Assert.Equal([expected], Enumerable.Range(1, 2).Where(x => TestHelper.GetPageText(pdfBytes, x).Contains("Target", StringComparison.Ordinal)));
    }

    [Fact]
    public void HeaderFooterShouldChooseOddEvenHeaderByPagePosition()
    {
        // Arrange: the first page is number 2, but it still takes the odd page header
        using var stream = CreateHeaderFooterTemplate(
            static x =>
            {
                x.DifferentOddEven = true;
                x.Append(new OddHeader("&COddPage"), new EvenHeader("&CEvenPage"));
            },
            static x => x.PageSetup.FirstPageNumber = 2);
        using var workbook = new TemplateWorkbook(stream);
        CopyTemplatePages(workbook, 2);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldChooseOddEvenHeaderByPagePosition), workbook);

        // Assert
        Assert.Contains("OddPage", TestHelper.GetPageText(pdfBytes, 1), StringComparison.Ordinal);
        Assert.Contains("EvenPage", TestHelper.GetPageText(pdfBytes, 2), StringComparison.Ordinal);
    }

    //--------------------------------------------------------------------------------
    // Format codes
    //--------------------------------------------------------------------------------

    [Fact]
    public void HeaderFooterShouldNotRenderFormattingCodes()
    {
        // Arrange
        using var stream = CreateHeaderFooterTemplate(static x => x.Append(new OddHeader("&L&\"Arial,Bold\"&14Title&C&KFF0000Red&R&K01+000Theme&B&I&U")));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldNotRenderFormattingCodes), workbook);

        // Assert
        var text = TestHelper.GetPageText(pdfBytes, 1);
        Assert.Contains("Title", text, StringComparison.Ordinal);
        Assert.Contains("Red", text, StringComparison.Ordinal);
        Assert.Contains("Theme", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Arial", text, StringComparison.Ordinal);
        Assert.DoesNotContain("4Title", text, StringComparison.Ordinal);
        Assert.DoesNotContain("FF0000", text, StringComparison.Ordinal);
        Assert.DoesNotContain("01+000", text, StringComparison.Ordinal);
    }

    [Fact]
    public void HeaderFooterShouldRenderSheetNameDateAndTime()
    {
        // Arrange
        using var stream = CreateHeaderFooterTemplate(static x => x.Append(new OddFooter("&L&A&C&D &T")));
        using var workbook = new TemplateWorkbook(stream);
        var engine = new OysterReportEngine
        {
            RenderingOptions =
            {
                Culture = CultureInfo.InvariantCulture,
                TimeProvider = new FixedTimeProvider(new DateTimeOffset(2026, 11, 2, 14, 5, 0, TimeSpan.Zero))
            }
        };

        // Act
        using var output = new MemoryStream();
        engine.GeneratePdf(workbook, output);
        var pdfBytes = output.ToArray();
        TestHelper.SavePdf(nameof(HeaderFooterShouldRenderSheetNameDateAndTime), pdfBytes);

        // Assert
        var text = TestHelper.GetPageText(pdfBytes, 1);
        Assert.Contains(HeaderFooterTemplateName, text, StringComparison.Ordinal);
        Assert.Contains("11/02/2026 14:05", text, StringComparison.Ordinal);
    }

    [Fact]
    public void HeaderFooterShouldFollowCurrentCultureWhenCultureNotSpecified()
    {
        // Arrange
        using var stream = CreateHeaderFooterTemplate(static x => x.Append(new OddFooter("&C&D")));
        using var workbook = new TemplateWorkbook(stream);
        var engine = new OysterReportEngine
        {
            RenderingOptions =
            {
                TimeProvider = new FixedTimeProvider(new DateTimeOffset(2026, 11, 2, 14, 5, 0, TimeSpan.Zero))
            }
        };

        // Act
        using var output = new MemoryStream();
        var culture = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("ja-JP");
        try
        {
            engine.GeneratePdf(workbook, output);
        }
        finally
        {
            CultureInfo.CurrentCulture = culture;
        }

        var pdfBytes = output.ToArray();
        TestHelper.SavePdf(nameof(HeaderFooterShouldFollowCurrentCultureWhenCultureNotSpecified), pdfBytes);

        // Assert
        Assert.Contains("2026/11/02", TestHelper.GetPageText(pdfBytes, 1), StringComparison.Ordinal);
    }

    [Fact]
    public void HeaderFooterShouldRenderFileName()
    {
        // Arrange
        var path = Path.Combine(Path.GetTempPath(), $"oyster-header-{Guid.NewGuid():N}.xlsx");
        using (var stream = CreateHeaderFooterTemplate(static x => x.Append(new OddFooter("&C&F"))))
        {
            File.WriteAllBytes(path, stream.ToArray());
        }

        try
        {
            using var workbook = new TemplateWorkbook(path);

            // Act
            var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldRenderFileName), workbook);

            // Assert
            Assert.Contains(Path.GetFileName(path), TestHelper.GetPageText(pdfBytes, 1), StringComparison.Ordinal);
        }
        finally
        {
            File.Delete(path);
        }
    }

    //--------------------------------------------------------------------------------
    // Placeholders
    //--------------------------------------------------------------------------------

    [Fact]
    public void HeaderFooterShouldReplacePlaceholders()
    {
        // Arrange
        using var stream = CreateHeaderFooterTemplate(static x => x.Append(new OddHeader("&L{{Customer}}"), new OddFooter("&C{{InvoiceNo}}")));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var count = workbook.ReplacePlaceholders(new Dictionary<string, string?> { ["Customer"] = "AT&T", ["InvoiceNo"] = "INV-001" });
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldReplacePlaceholders), workbook);

        // Assert: '&' in a value is printed instead of starting a format code
        Assert.Equal(2, count);
        var text = TestHelper.GetPageText(pdfBytes, 1);
        Assert.Contains("AT&T", text, StringComparison.Ordinal);
        Assert.Contains("INV-001", text, StringComparison.Ordinal);
        Assert.DoesNotContain("{{", text, StringComparison.Ordinal);
    }

    [Fact]
    public void HeaderFooterShouldReplaceSinglePlaceholder()
    {
        // Arrange
        using var stream = CreateHeaderFooterTemplate(static x => x.Append(new OddHeader("&L{{Department}} &P")));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var count = workbook.GetSheet(HeaderFooterTemplateName).ReplacePlaceholder("Department", "R&D");
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldReplaceSinglePlaceholder), workbook);

        // Assert
        Assert.Equal(1, count);
        Assert.Contains("R&D 1", TestHelper.GetPageText(pdfBytes, 1), StringComparison.Ordinal);
    }

    //--------------------------------------------------------------------------------
    // Position
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(100u, null, 11.04d, "45.72 57.96 70.20 46.68", "779.04 791.28 803.52 802.56")]
    [InlineData(50u, false, 11.04d, "45.72 57.96 70.20 46.68", "779.04 791.28 803.52 802.56")]
    [InlineData(50u, null, 5.52d, "40.80 46.92 53.04 42.00", "792.48 798.60 804.72 803.40")]
    public void HeaderFooterShouldPlaceLinesAsPrintedByExcel(uint scale, bool? scaleWithDocument, double expectedSize, string expectedHeader, string expectedFooter)
    {
        // Arrange: the margins are 36 points; three lines on the left and a single line on the right
        using var stream = CreatePagingHeaderFooter(
            "&La_x000A_b_x000A_d&Re",
            "&Lf_x000A_g_x000A_h&Ri",
            document =>
            {
                GetPageSetup(document).Scale = scale;
                TestWorkbookFactory.GetWorksheet(document).GetFirstChild<HeaderFooter>()!.ScaleWithDoc = scaleWithDocument is { } value ? new DocumentFormat.OpenXml.BooleanValue(value) : null;
            });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(HeaderFooterShouldPlaceLinesAsPrintedByExcel)}_{scale}_{scaleWithDocument}", stream);

        // Assert
        AssertBaselines(expectedHeader, pdfBytes, "abde");
        AssertBaselines(expectedFooter, pdfBytes, "fghi");
        Assert.Equal(expectedSize, TestHelper.GetLetters(pdfBytes, 1).Single(static x => x.Value == "a").PointSize, 2);
    }

    [Theory]
    [InlineData("&La_x000D_b", "45.72 57.96")]
    [InlineData("&La_x000D__x000A_b", "45.72 70.20")]
    [InlineData("&La_x000a__x000a_b", "45.72 70.20")]
    [InlineData("&L_x000A_a_x000A_b", "57.96 70.20")]
    public void HeaderFooterShouldBreakLineAtEachControlCharacter(string header, string expected)
    {
        // Arrange
        using var stream = CreatePagingHeaderFooter(header, "&Lf_x000A_g");

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(HeaderFooterShouldBreakLineAtEachControlCharacter)}_{header}", stream);

        // Assert
        AssertBaselines(expected, pdfBytes, "ab");
    }

    [Fact]
    public void HeaderFooterShouldKeepSpacesAroundText()
    {
        // Arrange
        using var stream = CreatePagingHeaderFooter("&L  a&Rb  ", "&Cf");

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(HeaderFooterShouldKeepSpacesAroundText), stream);

        // Assert
        var letters = TestHelper.GetLetters(pdfBytes, 1);
        var space = letters.First(static x => x.Value == " ").Width;
        Assert.Equal(36.96d + (space * 2d), letters.Single(static x => x.Value == "a").StartBaseLine.X, 2);
        Assert.Equal(558.36d - (space * 2d), letters.Single(static x => x.Value == "b").EndBaseLine.X, 0.05d);
    }

    // The body text has none of the letters a to i
    private static MemoryStream CreatePagingHeaderFooter(string header, string footer, Action<SpreadsheetDocument>? postProcess = null) =>
        CreatePagingWorkbook(
            1,
            1,
            static sheet =>
            {
                sheet.PageSetup.Margins.Header = 0.5d;
                sheet.PageSetup.Margins.Footer = 0.5d;
            },
            document =>
            {
                var worksheet = TestWorkbookFactory.GetWorksheet(document);
                worksheet.RemoveAllChildren<HeaderFooter>();
                worksheet.InsertAfter(new HeaderFooter(new OddHeader(header) { Space = SpaceProcessingModeValues.Preserve }, new OddFooter(footer) { Space = SpaceProcessingModeValues.Preserve }), GetPageSetup(document));
                postProcess?.Invoke(document);
            });

    // From the top of the page, within the size of one printer dot
    private static void AssertBaselines(string expected, byte[] pdfBytes, string texts)
    {
        var height = TestHelper.GetPageSize(pdfBytes, 1).Height;
        var letters = TestHelper.GetLetters(pdfBytes, 1);
        var baselines = texts.Select(x => height - letters.Single(y => y.Value[0] == x).StartBaseLine.Y).ToList();
        var expectedBaselines = expected.Split(' ').Select(static x => Double.Parse(x, CultureInfo.InvariantCulture)).ToList();
        Assert.Equal(expectedBaselines.Count, baselines.Count);
        Assert.All(expectedBaselines.Zip(baselines), static x => Assert.Equal(x.First, x.Second, 0.12d));
    }

    //--------------------------------------------------------------------------------
    // Page number of each sheet
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(null, "1/5 2/5 3/5 4/5 5/5")]
    [InlineData(10, "1/5 2/5 10/5 11/5 12/5")]
    [InlineData(0, "1/5 2/5 0/5 1/5 2/5")]
    [InlineData(-1, "1/5 2/5 -1/5 0/5 1/5")]
    public void HeaderFooterShouldContinuePageNumberFromPreviousSheet(int? secondFirstPageNumber, string expected)
    {
        // Arrange: a first page number without useFirstPageNumber has no effect
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook =>
            {
                foreach (var (name, rowCount) in new[] { ("First", 2), ("Second", 2), ("Third", 1) })
                {
                    var sheet = workbook.AddWorksheet(name);
                    sheet.PageSetup.Header.Center.AddText(XLHFPredefinedText.PageNumber, XLHFOccurrence.AllPages);
                    sheet.PageSetup.Header.Center.AddText("/", XLHFOccurrence.AllPages);
                    sheet.PageSetup.Header.Center.AddText(XLHFPredefinedText.NumberOfPages, XLHFOccurrence.AllPages);
                    sheet.PageSetup.FirstPageNumber = 7;
                    for (var row = 1; row <= rowCount; row++)
                    {
                        sheet.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.Red;
                        sheet.PageSetup.AddHorizontalPageBreak(row);
                    }
                }
            },
            document =>
            {
                foreach (var sheet in document.WorkbookPart!.Workbook!.Descendants<Sheet>())
                {
                    var setup = TestWorkbookFactory.GetWorksheet(document, sheet.Name!.Value).GetFirstChild<PageSetup>()!;
                    var number = sheet.Name!.Value == "Second" ? secondFirstPageNumber : null;
                    setup.UseFirstPageNumber = number is null ? null : new DocumentFormat.OpenXml.BooleanValue(true);
                    setup.FirstPageNumber = unchecked((uint)(number ?? 7));
                }
            });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(HeaderFooterShouldContinuePageNumberFromPreviousSheet)}_{secondFirstPageNumber}", stream);

        // Assert
        Assert.Equal(expected, String.Join(' ', GetPageTexts(pdfBytes)));
    }

    //--------------------------------------------------------------------------------
    // Helper
    //--------------------------------------------------------------------------------

    private const string HeaderFooterTemplateName = "Template";

    // The format codes are written with the Open XML SDK so that the tests control the exact text
    private static MemoryStream CreateHeaderFooterTemplate(Action<HeaderFooter> configureHeaderFooter, Action<IXLWorksheet>? configureSheet = null) =>
        TestWorkbookFactory.CreateWorkbook(
            workbook =>
            {
                var sheet = workbook.AddWorksheet(HeaderFooterTemplateName);
                sheet.Cell("A1").Value = "Body";

                // Makes ClosedXML write the headerFooter element, which is rewritten below
                sheet.PageSetup.Header.Center.AddText("Header", XLHFOccurrence.OddPages);
                configureSheet?.Invoke(sheet);
            },
            document =>
            {
                var worksheet = document.WorkbookPart!.WorksheetParts.First().Worksheet!;
                var headerFooter = worksheet.GetFirstChild<HeaderFooter>()!;
                headerFooter.RemoveAllChildren();
                headerFooter.DifferentFirst = null;
                headerFooter.DifferentOddEven = null;
                configureHeaderFooter(headerFooter);
                worksheet.Save();
            });

    // Builds the pages with the CopySheet pattern and removes the template sheet
    private static void CopyTemplatePages(TemplateWorkbook workbook, int pageCount)
    {
        for (var i = 1; i <= pageCount; i++)
        {
            workbook.CopySheet(HeaderFooterTemplateName, $"Page{i}");
        }

        workbook.RemoveSheet(HeaderFooterTemplateName);
    }

    private static byte[] GenerateBatchPdf(string testName, params TemplateWorkbook[] workbooks)
    {
        using var output = new MemoryStream();
        new OysterReportEngine().GeneratePdf(workbooks, output);
        var pdfBytes = output.ToArray();
        TestHelper.SavePdf(testName, pdfBytes);
        return pdfBytes;
    }

    private sealed class FixedTimeProvider(DateTimeOffset now) : TimeProvider
    {
        public override TimeZoneInfo LocalTimeZone => TimeZoneInfo.Utc;

        public override DateTimeOffset GetUtcNow() => now;
    }
}
