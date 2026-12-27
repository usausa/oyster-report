namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Fact]
    public void ReplacePlaceholdersShouldReplaceMultipleOnRow()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "name:{{PersonName}} dept:{{PersonDept}} city:{{PersonCity}}";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);
        sheet.GetRow(1).ReplacePlaceholders(new Dictionary<string, string?>
        {
            ["PersonName"] = "tanaka",
            ["PersonDept"] = "sales",
            ["PersonCity"] = "tokyo"
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(ReplacePlaceholdersShouldReplaceMultipleOnRow),
            workbook);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("tanaka", text, StringComparison.Ordinal);
        Assert.Contains("sales", text, StringComparison.Ordinal);
        Assert.Contains("tokyo", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ReplacePlaceholdersShouldTreatNullValueAsEmpty()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Name: {{Name}}";
            sheet.Cell("B1").Value = "Memo: {{Memo}}";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        Assert.Single(workbook.Sheets).GetRow(1).ReplacePlaceholders(new Dictionary<string, string?>
        {
            ["Name"] = "Alice",
            ["Memo"] = null
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(ReplacePlaceholdersShouldTreatNullValueAsEmpty),
            workbook);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("Alice", text, StringComparison.Ordinal);
        Assert.DoesNotContain("{{Memo}}", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ReplacePlaceholdersShouldReplaceMultipleOnRowRange()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Item: {{ItemName}}";
            sheet.Cell("A2").Value = "Price: {{Price}}";
            sheet.Cell("A3").Value = "Qty: {{Qty}}";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        Assert.Single(workbook.Sheets).FindRows("ItemName").ReplacePlaceholders(new Dictionary<string, string?>
        {
            ["ItemName"] = "Widget",
            ["Price"] = "980",
            ["Qty"] = "5"
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(ReplacePlaceholdersShouldReplaceMultipleOnRowRange),
            workbook);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("Widget", text, StringComparison.Ordinal);
        Assert.Contains("980", text, StringComparison.Ordinal);
        Assert.Contains("5", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ReplacePlaceholdersShouldReplaceAcrossAllSheets()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            workbook.AddWorksheet("Cover").Cell("A1").Value = "{{DocTitle}}";
            workbook.AddWorksheet("Body").Cell("A1").Value = "Author: {{Author}}";
            workbook.AddWorksheet("Appendix").Cell("A1").Value = "{{DocTitle}} - Appendix";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        workbook.ReplacePlaceholders(new Dictionary<string, string?>
        {
            ["DocTitle"] = "AnnualReport",
            ["Author"] = "Smith"
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(ReplacePlaceholdersShouldReplaceAcrossAllSheets),
            workbook);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("AnnualReport", text, StringComparison.Ordinal);
        Assert.Contains("Smith", text, StringComparison.Ordinal);
        Assert.DoesNotContain("{{DocTitle}}", text, StringComparison.Ordinal);
        Assert.DoesNotContain("{{Author}}", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ReplacePlaceholdersSequentialShouldFillConsecutiveRowsFromMarkers()
    {
        // Arrange — markers on row 22 (A22 = {{No}}, B22 = {{Item}}); rows 23+ are empty cells.
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A22").Value = "{{No}}";
            sheet.Cell("B22").Value = "{{Item}}";
            // Pre-allocate empty cells so the underlying model has them available.
            for (var r = 23; r <= 26; r++)
            {
                sheet.Cell($"A{r}").Value = string.Empty;
                sheet.Cell($"B{r}").Value = string.Empty;
            }
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        var rows = new[]
        {
            new Dictionary<string, string?> { ["No"] = "1", ["Item"] = "Alpha" },
            new Dictionary<string, string?> { ["No"] = "2", ["Item"] = "Beta" },
            new Dictionary<string, string?> { ["No"] = "3", ["Item"] = "Gamma" }
        };

        // Act
        var written = sheet.ReplacePlaceholders(rows);

        // Assert
        Assert.Equal(6, written);
        Assert.Equal("1", sheet.GetCellText(22, 1));
        Assert.Equal("Alpha", sheet.GetCellText(22, 2));
        Assert.Equal("2", sheet.GetCellText(23, 1));
        Assert.Equal("Beta", sheet.GetCellText(23, 2));
        Assert.Equal("3", sheet.GetCellText(24, 1));
        Assert.Equal("Gamma", sheet.GetCellText(24, 2));

        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(ReplacePlaceholdersSequentialShouldFillConsecutiveRowsFromMarkers),
            workbook);
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("Alpha", text, StringComparison.Ordinal);
        Assert.Contains("Gamma", text, StringComparison.Ordinal);
        Assert.DoesNotContain("{{No}}", text, StringComparison.Ordinal);
        Assert.DoesNotContain("{{Item}}", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ReplacePlaceholdersSequentialShouldCreateCellsWhenMissing()
    {
        // Arrange — only the marker row has cells; rows 23+ are missing entirely.
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A22").Value = "{{Code}}";
            sheet.Cell("C22").Value = "{{Label}}";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        var rows = new[]
        {
            new Dictionary<string, string?> { ["Code"] = "001", ["Label"] = "Alpha" },
            new Dictionary<string, string?> { ["Code"] = "002", ["Label"] = "Beta" }
        };

        // Act
        sheet.ReplacePlaceholders(rows);

        // Assert
        Assert.Equal("001", sheet.GetCellText(22, 1));
        Assert.Equal("Alpha", sheet.GetCellText(22, 3));
        Assert.Equal("002", sheet.GetCellText(23, 1));
        Assert.Equal("Beta", sheet.GetCellText(23, 3));
    }

    [Fact]
    public void ReplacePlaceholdersSequentialShouldTreatNullValueAsEmpty()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "{{Name}}";
            sheet.Cell("B1").Value = "{{Memo}}";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        var rows = new[]
        {
            new Dictionary<string, string?> { ["Name"] = "Alice", ["Memo"] = null }
        };

        // Act
        sheet.ReplacePlaceholders(rows);

        // Assert
        Assert.Equal("Alice", sheet.GetCellText(1, 1));
        Assert.Equal(string.Empty, sheet.GetCellText(1, 2));
    }

    [Fact]
    public void ReplacePlaceholdersSequentialShouldIgnoreUnknownMarkers()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "{{Known}}";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        var rows = new[]
        {
            new Dictionary<string, string?> { ["Known"] = "yes", ["Missing"] = "ignored" }
        };

        // Act
        var written = sheet.ReplacePlaceholders(rows);

        // Assert
        Assert.Equal(1, written);
        Assert.Equal("yes", sheet.GetCellText(1, 1));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void ReplacePlaceholdersSequentialShouldKeepTextAroundMarkers(bool isExpanded, bool isRange)
    {
        // Arrange: the rows are blank below the markers, or are copied before filling
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A2").Value = "{{Code}}:{{Name}}";
            sheet.Cell("B2").Value = "{{Amount}} yen";
            sheet.Cell("C2").Value = "{{Memo}}";
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);
        if (isExpanded)
        {
            sheet.FindRow("Code").InsertCopyBelow().InsertCopyBelow();
        }

        var rows = Enumerable.Range(1, 3).Select(static x => new Dictionary<string, string?> { ["Name"] = $"N{x}", ["Code"] = $"C{x}", ["Amount"] = $"{x}00", ["Memo"] = $"M{x}" });

        // Act
        var count = isRange ? sheet.GetRows(2, 4).ReplacePlaceholders(rows) : sheet.ReplacePlaceholders(rows);

        // Assert
        Assert.Equal(12, count);
        for (var i = 1; i <= 3; i++)
        {
            Assert.Equal($"C{i}:N{i}", sheet.GetCellText(i + 1, 1));
            Assert.Equal($"{i}00 yen", sheet.GetCellText(i + 1, 2));
            Assert.Equal($"M{i}", sheet.GetCellText(i + 1, 3));
        }

        Assert.Equal(string.Empty, sheet.GetCellText(5, 1));
    }

    [Theory]
    [InlineData("Total", false)]
    [InlineData("Total", true)]
    [InlineData("{{Total}}", false)]
    [InlineData("{{Total}} yen", true)]
    public void ReplacePlaceholdersSequentialShouldNotOverwriteValueBelowRows(string value, bool isRange)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("B2").Value = "{{Item}}";
            sheet.Cell("B3").Value = " ";
            sheet.Cell("B5").Value = value;
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);
        var rows = Enumerable.Range(1, 4).Select(static x => new Dictionary<string, string?> { ["Item"] = $"I{x}" });

        // Act
        var exception = Assert.Throws<InvalidOperationException>(() => isRange ? sheet.GetRows(2, 2).ReplacePlaceholders(rows) : sheet.ReplacePlaceholders(rows));

        // Assert
        Assert.Contains("sheet=[Report], cell=[B5]", exception.Message, StringComparison.Ordinal);
        Assert.Equal(["I1", "I2", "I3", value], Enumerable.Range(2, 4).Select(x => sheet.GetCellText(x, 2)));
    }

    [Theory]
    [InlineData("")]
    [InlineData(":")]
    public void ReplacePlaceholdersSequentialShouldNotOverwritePreviousRowOfSameColumn(string suffix)
    {
        // Arrange: a record of two rows cannot be repeated without copying the rows
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "{{Name}}" + suffix;
            sheet.Cell("A2").Value = "{{Address}}" + suffix;
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);
        var row = new Dictionary<string, string?> { ["Name"] = "N", ["Address"] = "A" };

        // Act / Assert
        Assert.Throws<InvalidOperationException>(() => sheet.ReplacePlaceholders([row, row]));
        Assert.Equal("A" + suffix, sheet.GetCellText(2, 1));
    }

    [Fact]
    public void ReplacePlaceholdersSequentialShouldKeepMarkersWithoutRows()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook => workbook.AddWorksheet("Report").Cell("A1").Value = "{{Item}}");
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        var count = sheet.ReplacePlaceholders([]);

        // Assert
        Assert.Equal(0, count);
        Assert.Equal("{{Item}}", sheet.GetCellText(1, 1));
        sheet.FindRow("Item").Delete();
        Assert.False(sheet.TryFindMarkerPosition("Item", out _));
    }

    [Fact]
    public void ReplacePlaceholdersSequentialShouldAllowRowsWithoutSomeKeys()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "{{Item}}";
            sheet.Cell("B1").Value = "{{Code}}/{{Memo}}";
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        var count = sheet.ReplacePlaceholders(
        [
            new Dictionary<string, string?> { ["Item"] = "I1" },
            new Dictionary<string, string?> { ["Code"] = "C2" },
            new Dictionary<string, string?> { ["Memo"] = "M3", ["Code"] = null, ["Item"] = "I3" }
        ]);

        // Assert
        Assert.Equal(5, count);
        Assert.Equal(["I1", string.Empty, "I3"], Enumerable.Range(1, 3).Select(x => sheet.GetCellText(x, 1)));
        Assert.Equal(["{{Code}}/{{Memo}}", "C2/{{Memo}}", "/M3"], Enumerable.Range(1, 3).Select(x => sheet.GetCellText(x, 2)));
    }

    [Theory]
    [InlineData("{{Item}}", "{{Code}}{{Item}}", "I1|C1I1|I2|C2I2")]
    [InlineData("{{Code}}{{Item}}", "{{Item}}", "C1I1|{{Item}}|C2I2|")]
    public void ReplacePlaceholdersSequentialShouldStartFromFirstCellOfMarker(string first, string second, string expected)
    {
        // Arrange: the marker of the item is in two cells
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = first;
            sheet.Cell("B1").Value = second;
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);
        var rows = Enumerable.Range(1, 2).Select(static x => new Dictionary<string, string?> { ["Code"] = $"C{x}", ["Item"] = $"I{x}" });

        // Act
        sheet.ReplacePlaceholders(rows);

        // Assert
        Assert.Equal(expected, string.Join('|', from row in Enumerable.Range(1, 2) from column in Enumerable.Range(1, 2) select sheet.GetCellText(row, column)));
    }

    [Theory]
    [InlineData("Code", "Name")]
    [InlineData("Name", "Code")]
    public void ReplacePlaceholdersSequentialShouldStartFromFirstFilledCellOfMarker(string first, string second)
    {
        // Arrange: the marker of the memo is used after its cells are filled
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "{{Code}}{{Memo}}";
            sheet.Cell("B1").Value = "{{Name}}{{Memo}}";
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        sheet.ReplacePlaceholders([new Dictionary<string, string?> { [first] = "1", [second] = "1" }, new Dictionary<string, string?> { ["Memo"] = "M" }]);

        // Assert
        Assert.Equal("{{Code}}M", sheet.GetCellText(2, 1));
        Assert.Equal(string.Empty, sheet.GetCellText(2, 2));
    }

    [Fact]
    public void ReplacePlaceholdersSequentialShouldFindMarkersInRange()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "{{Item}}";
            sheet.Cell("A3").Value = "{{Item}}";
            sheet.Cell("A5").Value = "{{Total}}";
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        var count = sheet.GetRows(3, 4).ReplacePlaceholders([new Dictionary<string, string?> { ["Item"] = "I", ["Total"] = "T" }]);

        // Assert
        Assert.Equal(1, count);
        Assert.Equal("{{Item}}", sheet.GetCellText(1, 1));
        Assert.Equal("I", sheet.GetCellText(3, 1));
        Assert.Equal("{{Total}}", sheet.GetCellText(5, 1));
    }

    [Theory]
    [InlineData("{{{Item}}}", "{I}")]
    [InlineData("{{Unknown{{Item}}", "{{UnknownI")]
    public void ReplacePlaceholdersShouldFindMarkerAfterOtherBraces(string text, string expected)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = text;
            sheet.Cell("B1").Value = text;
        });
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);
        var values = new Dictionary<string, string?> { ["Item"] = "I" };

        // Act
        sheet.ReplacePlaceholders([values]);
        var filled = sheet.GetCellText(1, 1);
        sheet.ReplacePlaceholders(values);

        // Assert
        Assert.Equal(expected, filled);
        Assert.Equal(expected, sheet.GetCellText(1, 2));
    }

    [Fact]
    public void ReplacePlaceholdersShouldCountCellsPerKeyAndReplaceAllInOnePass()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "{{A}}+{{A}}+{{B}}";
            sheet.Cell("B1").Value = "{{B}} and {{Unknown}}";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        var count = sheet.ReplacePlaceholders(new Dictionary<string, string?>
        {
            ["A"] = "1",
            ["B"] = "2"
        });

        // Assert — one count per (cell, key) pair: A1 counts A and B, B1 counts B
        Assert.Equal(3, count);
        Assert.Equal("1+1+2", sheet.GetCellText(1, 1));
        Assert.Equal("2 and {{Unknown}}", sheet.GetCellText(1, 2));
    }

    [Fact]
    public void FindMarkerPositionShouldReturnRowAndColumn()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("C5").Value = "{{Target}}";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        var position = sheet.FindMarkerPosition("Target");
        var found = sheet.TryFindMarkerPosition("Target", out var got);
        var notFound = sheet.TryFindMarkerPosition("Missing", out _);

        // Assert
        Assert.Equal((5, 3), position);
        Assert.True(found);
        Assert.Equal((5, 3), got);
        Assert.False(notFound);
    }

    [Fact]
    public void FindMarkerPositionShouldThrowWhenMissing()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "{{Other}}";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act & Assert
        Assert.Throws<InvalidOperationException>(() => sheet.FindMarkerPosition("Missing"));
    }

    [Fact]
    public void SetCellValueShouldOverwriteExistingCellAndCreateMissing()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "old";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);

        // Act
        sheet.SetCellValue(1, 1, "new");
        sheet.SetCellValue(2, 2, "fresh");
        sheet.SetCellValue(3, 3, null);

        // Assert
        Assert.Equal("new", sheet.GetCellText(1, 1));
        Assert.Equal("fresh", sheet.GetCellText(2, 2));
        Assert.Equal(string.Empty, sheet.GetCellText(3, 3));
    }

    [Fact]
    public void ReplacePlaceholdersShouldWorkWithExpandedRowsInLoop()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "HEADER";
            sheet.Cell("A2").Value = "{{Code}}";
            sheet.Cell("B2").Value = "{{Label}}";
            sheet.Cell("C2").Value = "{{Value}}";
            sheet.Cell("A3").Value = "FOOTER";
        });

        stream.Position = 0;
        using var workbook = new TemplateWorkbook(stream);
        var sheet = Assert.Single(workbook.Sheets);
        var template = sheet.FindRow("Code");

        var items = new[]
        {
            new Dictionary<string, string?> { ["Code"] = "001", ["Label"] = "Alpha", ["Value"] = "100" },
            new Dictionary<string, string?> { ["Code"] = "002", ["Label"] = "Beta",  ["Value"] = "200" },
            new Dictionary<string, string?> { ["Code"] = "003", ["Label"] = "Gamma", ["Value"] = "300" }
        };

        var last = template;
        foreach (var item in items)
        {
            last = template.InsertCopyAfter(last);
            last.ReplacePlaceholders(item);
        }

        template.Delete();

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            nameof(ReplacePlaceholdersShouldWorkWithExpandedRowsInLoop),
            workbook);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("001", text, StringComparison.Ordinal);
        Assert.Contains("Alpha", text, StringComparison.Ordinal);
        Assert.Contains("002", text, StringComparison.Ordinal);
        Assert.Contains("Beta", text, StringComparison.Ordinal);
        Assert.Contains("003", text, StringComparison.Ordinal);
        Assert.Contains("Gamma", text, StringComparison.Ordinal);
        Assert.DoesNotContain("{{Code}}", text, StringComparison.Ordinal);
    }
}
