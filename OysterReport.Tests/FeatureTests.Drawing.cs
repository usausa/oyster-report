namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    // 10 pixels of a column (46/8 dots each) and 10 points of a row (102/13.5 dots each)
    private const double PrintedTenPixels = 10d * 46d / 8d * 0.12d;
    private const double PrintedTenPoints = 10d * 102d / 13.5d * 0.12d;

    //--------------------------------------------------------------------------------
    // Position
    //--------------------------------------------------------------------------------

    [Fact]
    public void DrawingShouldFillCellsOfTwoCellAnchor()
    {
        // Arrange: the size in the picture itself is not used
        using var stream = CreateDrawingWorkbook(4, 4, TwoCellAnchor(1, 1, 3, 3, Picture("Logo")));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldFillCellsOfTwoCellAnchor), stream);

        // Assert
        AssertRect(146.4d, 126.6d, 220.8d, 181.2d, Assert.Single(GetImageRects(pdfBytes, 1)));
    }

    [Fact]
    public void DrawingShouldScaleOffsetsWithCells()
    {
        // Arrange: from 10 pixels and 10 points inside B2 to 20 pixels and 20 points inside D4
        using var stream = CreateDrawingWorkbook(
            4,
            4,
            $"<xdr:twoCellAnchor>{Marker("from", 1, 1, 95250, 127000)}{Marker("to", 3, 3, 190500, 254000)}{Picture("Logo")}<xdr:clientData/></xdr:twoCellAnchor>");

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldScaleOffsetsWithCells), stream);

        // Assert
        AssertRect(146.4d + PrintedTenPixels, 126.6d + PrintedTenPoints, 220.8d + PrintedTenPixels, 181.2d + PrintedTenPoints, Assert.Single(GetImageRects(pdfBytes, 1)));
    }

    [Theory]
    [InlineData("OneCell", """<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>95250</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>127000</xdr:rowOff></xdr:from><xdr:ext cx="635000" cy="381000"/>{0}</xdr:oneCellAnchor>""", 146.4d + PrintedTenPixels, 126.6d + PrintedTenPoints)]
    [InlineData("Absolute", """<xdr:absoluteAnchor><xdr:pos x="254000" y="508000"/><xdr:ext cx="635000" cy="381000"/>{0}</xdr:absoluteAnchor>""", 56d, 76d)]
    public void DrawingShouldKeepSizeOfOneCellAndAbsoluteAnchor(string name, string anchor, double x, double y)
    {
        // Arrange
        using var stream = CreateDrawingWorkbook(4, 4, anchor.Replace("{0}", Picture("Logo") + "<xdr:clientData/>", StringComparison.Ordinal));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldKeepSizeOfOneCellAndAbsoluteAnchor)}_{name}", stream);

        // Assert
        AssertRect(x, y, 50d, 30d, Assert.Single(GetImageRects(pdfBytes, 1)));
    }

    [Fact]
    public void DrawingShouldLimitOffsetsToCells()
    {
        // Arrange: the pictures start at the end of B2, and the first one ends at the end of C3
        using var stream = CreateDrawingWorkbook(
            4,
            4,
            TwoCellAnchor("1+300 1+300", "2+300 2+300", Picture("Logo")) +
            $"""<xdr:oneCellAnchor>{Marker("from", "1+300 1+300")}<xdr:ext cx="635000" cy="381000"/>{Picture("Stamp")}<xdr:clientData/></xdr:oneCellAnchor>""");

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldLimitOffsetsToCells), stream);

        // Assert
        var rects = GetImageRects(pdfBytes, 1);
        Assert.Equal(2, rects.Count);
        AssertRect(256.8d, 217.2d, 110.4d, 90.6d, rects[0]);
        AssertRect(256.8d, 217.2d, 50d, 30d, rects[1]);
    }

    [Fact]
    public void DrawingShouldFollowScaleOfPage()
    {
        // Arrange
        using var stream = CreateDrawingWorkbook(
            4,
            4,
            TwoCellAnchor(1, 1, 3, 3, Picture("Logo")) + """<xdr:absoluteAnchor><xdr:pos x="254000" y="508000"/><xdr:ext cx="635000" cy="381000"/>""" + Picture("Stamp") + "<xdr:clientData/></xdr:absoluteAnchor>",
            static document => GetPageSetup(document).Scale = 50u);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldFollowScaleOfPage), stream);

        // Assert: a column is 460 dots and a row is 378 dots
        var rects = GetImageRects(pdfBytes, 1);
        Assert.Equal(2, rects.Count);
        AssertRect(91.2d, 81.36d, 110.4d, 90.72d, rects[0]);
        AssertRect(46d, 56d, 25d, 15d, rects[1]);
    }

    [Fact]
    public void DrawingShouldPlacePicturesInsideGroups()
    {
        // Arrange: the inner group takes the right half of the outer group, and its picture takes the lower half
        var inner = $"<xdr:grpSp>{NonVisual("grpSp", "Inner")}{GroupTransform(200, 0, 100, 100, 0, 0, 10, 10)}{Picture("Second", transform: Transform(0, 5, 10, 5))}</xdr:grpSp>";
        var outer = $"<xdr:grpSp>{NonVisual("grpSp", "Outer")}{GroupTransform(0, 0, 1, 1, 100, 0, 200, 100)}{Picture("First", transform: Transform(100, 25, 50, 50))}{inner}</xdr:grpSp>";
        using var stream = CreateDrawingWorkbook(4, 4, TwoCellAnchor(1, 1, 3, 3, outer));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldPlacePicturesInsideGroups), stream);

        // Assert
        var rects = GetImageRects(pdfBytes, 1);
        Assert.Equal(2, rects.Count);
        AssertRect(146.4d, 126.6d + 45.3d, 55.2d, 90.6d, rects[0]);
        AssertRect(146.4d + 110.4d, 126.6d + 90.6d, 110.4d, 90.6d, rects[1]);
    }

    //--------------------------------------------------------------------------------
    // Page
    //--------------------------------------------------------------------------------

    [Fact]
    public void DrawingShouldExtendPrintedRange()
    {
        // Arrange: only A1 has a value, and the picture is on the last of the four pages
        using var stream = CreateDrawingWorkbook(1, 1, TwoCellAnchor(5, 9, 6, 10, Picture("Logo")), SetSizeOfBlankCells);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldExtendPrintedRange), stream);

        // Assert
        Assert.Equal("1/1 - - -", TestHelper.GetPageCells(pdfBytes));
        Assert.Equal([0, 0, 0, 1], Enumerable.Range(1, 4).Select(x => TestHelper.GetImageCount(pdfBytes, x)));
        AssertRect(146.4d, 126.6d, 110.4d, 90.6d, Assert.Single(GetImageRects(pdfBytes, 4)));
    }

    [Theory]
    [InlineData(3, 159, 1)]
    [InlineData(3, 160, 2)]
    [InlineData(4, 0, 2)]
    public void DrawingShouldExtendPrintedRangeToEndOfTwoCellAnchor(int toColumn, int toPixel, int expected)
    {
        // Arrange: the cells fill the page, and a column is 160 pixels
        using var stream = CreateDrawingWorkbook(
            8,
            4,
            $"<xdr:twoCellAnchor>{Marker("from", 3, 1)}{Marker("to", toColumn, 2, toPixel * 9525)}{Picture("Logo")}<xdr:clientData/></xdr:twoCellAnchor>",
            SetSizeOfBlankCells);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldExtendPrintedRangeToEndOfTwoCellAnchor)}_{toColumn}_{toPixel}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCount(pdfBytes));
    }

    [Theory]
    [InlineData(3, 100, 1, 0, 55, 20, 1)]
    [InlineData(3, 100, 1, 0, 56, 20, 2)]
    [InlineData(3, 10, 1, 0, 137, 20, 1)]
    [InlineData(3, 10, 1, 0, 138, 20, 2)]
    [InlineData(1, 0, 7, 10, 20, 108, 1)]
    [InlineData(1, 0, 7, 10, 20, 109, 2)]
    [InlineData(7, 5, 1, 10, 0, 0, 1)]
    [InlineData(7, 5, 1, 10, 0, 20, 1)]
    [InlineData(7, 5, 1, 10, 20, 0, 2)]
    public void DrawingShouldExtendPrintedRangeToEndOfOneCellAnchor(int column, int columnPixel, int row, int rowPoint, int width, int height, int expected)
    {
        // Arrange: the size is 6.25 dots per pixel, and a cell is 920 x 755 dots
        using var stream = CreateDrawingWorkbook(
            8,
            4,
            OneCellAnchor($"{column}+{columnPixel} {row}+{rowPoint}", width, height, Picture("Logo")),
            SetSizeOfBlankCells);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldExtendPrintedRangeToEndOfOneCellAnchor)}_{width}_{height}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCount(pdfBytes));
    }

    [Theory]
    [InlineData("1 5", "2 7+99", 1)]
    [InlineData("1 5", "2 7+100", 2)]
    [InlineData("1 5", "2 8", 2)]
    [InlineData("1 8", "2 8+50", 1)]
    [InlineData("1 8", "2 9", 1)]
    [InlineData("1 8", "2 9+10", 2)]
    [InlineData("1 9", "2 9", 1)]
    [InlineData("7+5 1+10", "7+40 1+10", 2)]
    [InlineData("7+5 1+10", "7+5 1+40", 1)]
    [InlineData("7+5 1+10", "7+5 3+10", 1)]
    public void DrawingShouldExtendPrintedRangeOnlyByVisiblePicture(string from, string to, int expected)
    {
        // Arrange: the cells fill the page, and row 9 is hidden
        using var stream = CreateDrawingWorkbook(8, 4, TwoCellAnchor(from, to, Picture("Logo")), SetSizeOfBlankCells, static sheet => sheet.Row(9).Hide());

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldExtendPrintedRangeOnlyByVisiblePicture)}_{from}_{to}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCount(pdfBytes));
    }

    [Theory]
    [InlineData("4 1", "4 3", 2)]
    [InlineData("7 1", "7 1", 2)]
    [InlineData("1 9", "2 9", 2)]
    [InlineData("1 8", "2 8", 1)]
    [InlineData("1 8", "2 8+50", 1)]
    [InlineData("1 8", "2 9", 1)]
    public void DrawingShouldExtendPrintedRangeByShapeWithoutSize(string from, string to, int expected)
    {
        // Arrange: the cells fill the page, and row 9 is hidden
        using var stream = CreateDrawingWorkbook(8, 4, TwoCellAnchor(from, to, Connector("Line")), SetSizeOfBlankCells, static sheet => sheet.Row(9).Hide());

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldExtendPrintedRangeByShapeWithoutSize)}_{from}_{to}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetPageCount(pdfBytes));
    }

    [Theory]
    [InlineData("1 1", "2 2", "0 1 0")]
    [InlineData("1 1", "2 9", "0 1 0")]
    [InlineData("1 2", "2 9", "0 0")]
    [InlineData("1 1", null, "0 1 0")]
    [InlineData("1 2", null, "0 0")]
    [InlineData("1 7", null, "0 0")]
    public void DrawingShouldNotExtendPrintedRangeOverRowsHiddenByDefault(string from, string? to, string expected)
    {
        // Arrange
        using var stream = CreateHiddenRowsWorkbook(to is null ? OneCellAnchor(from, 60, 800, Picture("Logo")) : TwoCellAnchor(from, to, Picture("Logo")));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldNotExtendPrintedRangeOverRowsHiddenByDefault)}_{from}_{to}", stream);

        // Assert
        Assert.Equal(expected, GetImageCounts(pdfBytes));
    }

    [Theory]
    [InlineData(2, "0 1")]
    [InlineData(3, "0 0")]
    [InlineData(7, "0 0")]
    public void DrawingShouldNotExtendPrintedRangeByImageInHiddenCell(int row, string expected)
    {
        // Arrange
        using var stream = CreateHiddenRowsWorkbook(string.Empty);
        using var workbook = new TemplateWorkbook(stream);

        // Act
        Assert.Single(workbook.Sheets).SetCellImage(row, 2, OnePxPng);
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldNotExtendPrintedRangeByImageInHiddenCell)}_{row}", workbook);

        // Assert
        Assert.Equal(expected, GetImageCounts(pdfBytes));
    }

    [Theory]
    [InlineData("0 1", "1 2", "1 0")]
    [InlineData("0 1", "8 2", "1 0")]
    [InlineData("1 1", "8 2", "0")]
    [InlineData("0 1", null, "1")]
    [InlineData("1 1", null, "0")]
    [InlineData("7 1", null, "0")]
    public void DrawingShouldNotExtendPrintedRangeOverColumnsHiddenToEnd(string from, string? to, string expected)
    {
        // Arrange
        using var stream = CreateHiddenColumnsWorkbook(to is null ? OneCellAnchor(from, 60, 20, Picture("Logo")) : TwoCellAnchor(from, to, Picture("Logo")));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldNotExtendPrintedRangeOverColumnsHiddenToEnd)}_{from}_{to}", stream);

        // Assert
        Assert.Equal(expected, GetImageCounts(pdfBytes));
    }

    [Fact]
    public void DrawingShouldNotBeRenderedOnPageOfHiddenColumns()
    {
        // Arrange: the picture is wider than column A
        using var stream = CreateHiddenColumnsWorkbook(OneCellAnchor("0 1", 2000, 20, Picture("Logo")));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldNotBeRenderedOnPageOfHiddenColumns), stream);

        // Assert
        Assert.Equal("1 0", GetImageCounts(pdfBytes));
    }

    [Theory]
    [InlineData(true, 13.5d)]
    [InlineData(false, 0d)]
    public void DrawingShouldExtendPrintedRangeOnlyToNextHiddenRow(bool zeroHeight, double defaultHeight)
    {
        // Arrange: the margins leave no space, so every row is on its own page
        using var stream = CreateDrawingWorkbook(
            2,
            1,
            OneCellAnchor("0 1", 60, 800, Picture("Logo")),
            document => TestWorkbookFactory.SetSheetFormat(document, new SheetFormatProperties { DefaultRowHeight = defaultHeight, CustomHeight = true, ZeroHeight = zeroHeight }),
            static sheet =>
            {
                sheet.Row(6).Hide();
                sheet.Row(9).Height = 0d;
                sheet.PageSetup.Margins.SetTop(6d).SetBottom(6d);
            });
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var layout = new PrintLayout(workbook.ReportWorkbook.Sheets[0], new ReportRect { Width = 595.2d, Height = 841.92d });

        // Assert
        Assert.Equal(3, layout.Pages.Count);
    }

    [Theory]
    [InlineData(null, 16384)]
    [InlineData(0d, 9)]
    public void DrawingShouldExtendPrintedRangeOnlyToNextHiddenColumn(double? defaultWidth, int lastHiddenColumn)
    {
        // Arrange: the margins leave no space, so every column is on its own page
        using var stream = CreateDrawingWorkbook(
            1,
            2,
            OneCellAnchor("1 0", 800, 20, Picture("Logo")),
            document => TestWorkbookFactory.SetSheetFormat(
                document,
                new SheetFormatProperties { DefaultRowHeight = 13.5d, DefaultColumnWidth = defaultWidth },
                new Column { Min = 1, Max = 2, Width = 20d, CustomWidth = true },
                new Column { Min = 3, Max = 6, Width = 0d, CustomWidth = true },
                new Column { Min = 7, Max = (uint)lastHiddenColumn, Width = 0d, Hidden = true, CustomWidth = true }),
            static sheet => sheet.PageSetup.Margins.SetLeft(6d).SetRight(6d));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var layout = new PrintLayout(workbook.ReportWorkbook.Sheets[0], new ReportRect { Width = 595.2d, Height = 841.92d });

        // Assert
        Assert.Equal(3, layout.Pages.Count);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DrawingShouldNotBeRenderedWhenAllRowsOrColumnsAreHidden(bool hidesRows)
    {
        // Arrange
        using var stream = CreateDrawingWorkbook(
            2,
            1,
            OneCellAnchor("0 1", 60, 20, Picture("Logo")),
            document => TestWorkbookFactory.SetSheetFormat(document, new SheetFormatProperties { DefaultRowHeight = 13.5d, ZeroHeight = hidesRows, DefaultColumnWidth = hidesRows ? null : 0d }),
            sheet =>
            {
                if (hidesRows)
                {
                    sheet.Rows(1, 2).Hide();
                }
            });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldNotBeRenderedWhenAllRowsOrColumnsAreHidden)}_{hidesRows}", stream);

        // Assert
        Assert.Equal("0", GetImageCounts(pdfBytes));
    }

    [Fact]
    public void DrawingShouldPrintSheetWithoutCells()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            using var image = new MemoryStream(OnePxPng, writable: false);
            sheet.AddPicture(image, XLPictureFormat.Png, "Logo").MoveTo(sheet.Cell("B2")).WithSize(40, 30);
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldPrintSheetWithoutCells), stream);

        // Assert
        Assert.Equal(1, TestHelper.GetPageCount(pdfBytes));
        Assert.Equal(1, TestHelper.GetImageCount(pdfBytes, 1));
    }

    [Fact]
    public void DrawingShouldBeClippedAtPageBoundary()
    {
        // Arrange: from the last row and column of the first page to the second row and column of the last page
        using var stream = CreateDrawingWorkbook(12, 7, TwoCellAnchor(3, 7, 6, 10, Picture("Logo")));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldBeClippedAtPageBoundary), stream);

        // Assert
        Assert.Equal(4, TestHelper.GetPageCount(pdfBytes));
        (double X, double Y)[] expected = [(367.2d, 670.2d), (367.2d, -54.6d), (-74.4d, 670.2d), (-74.4d, -54.6d)];
        for (var i = 0; i < expected.Length; i++)
        {
            AssertRect(expected[i].X, expected[i].Y, 331.2d, 271.8d, Assert.Single(GetImageRects(pdfBytes, i + 1)));
            var operators = TestHelper.GetOperators(pdfBytes, i + 1).TakeWhile(static x => x != "Do").ToList();
            Assert.True(operators.LastIndexOf("W") > operators.LastIndexOf("Q"));
        }
    }

    [Fact]
    public void DrawingShouldBeClippedAtBottomMargin()
    {
        // Arrange: row 2 is taller than the page, and the picture fills B2
        using var stream = CreateDrawingWorkbook(2, 4, TwoCellAnchor(1, 1, 2, 2, Picture("Logo")), configure: static sheet =>
        {
            sheet.Row(2).Height = 400d;
            sheet.PageSetup.Margins.Bottom = 8d;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldBeClippedAtBottomMargin), stream);

        // Assert: the page has 1916 dots between the margins, and the clips of the texts come first
        AssertRect(146.4d, 36d, 110.4d, 362.52d, Assert.Single(GetImageRects(pdfBytes, 2)));
        AssertRect(36d, 36d, 441.6d, 229.92d, TestHelper.GetClipRects(pdfBytes, 2)[^1]);
    }

    [Fact]
    public void DrawingShouldBeClippedAtRightMargin()
    {
        // Arrange: columns A to D are repeated, and the picture fills E2
        using var stream = CreateDrawingWorkbook(3, 5, TwoCellAnchor(4, 1, 5, 2, Picture("Logo")), configure: static sheet => sheet.PageSetup.SetColumnsToRepeatAtLeft(1, 4));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldBeClippedAtRightMargin), stream);

        // Assert: the page has 4361 dots between the margins
        AssertRect(477.6d, 126.6d, 110.4d, 90.6d, Assert.Single(GetImageRects(pdfBytes, 2)));
        AssertRect(477.6d, 36d, 81.72d, 271.8d, TestHelper.GetClipRects(pdfBytes, 2)[^1]);
    }

    [Theory]
    [InlineData("""<xdr:clientData fPrintsWithSheet="0"/>""", "")]
    [InlineData("<xdr:clientData/>", """hidden="1" """)]
    [InlineData("<xdr:clientData/>", """hidden="true" """)]
    public void DrawingShouldOmitPictureThatIsNotPrinted(string clientData, string attributes)
    {
        // Arrange
        using var stream = CreateDrawingWorkbook(
            4,
            4,
            TwoCellAnchor(1, 1, 2, 2, Picture("Omitted", attributes: attributes), clientData: clientData) + TwoCellAnchor(2, 2, 3, 3, Picture("Printed")));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldOmitPictureThatIsNotPrinted), stream);

        // Assert
        AssertRect(256.8d, 217.2d, 110.4d, 90.6d, Assert.Single(GetImageRects(pdfBytes, 1)));
    }

    [Fact]
    public void DrawingShouldReadAlternateContent()
    {
        // Arrange
        var content = $"""<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">{TwoCellAnchor(1, 1, 2, 2, Picture("Choice"))}</mc:Choice><mc:Fallback>{TwoCellAnchor(2, 2, 3, 3, Picture("Fallback"))}</mc:Fallback></mc:AlternateContent>""";
        using var stream = CreateDrawingWorkbook(4, 4, content);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(DrawingShouldReadAlternateContent), stream);

        // Assert
        AssertRect(146.4d, 126.6d, 110.4d, 90.6d, Assert.Single(GetImageRects(pdfBytes, 1)));
    }

    //--------------------------------------------------------------------------------
    // Row edit
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(null, 126.6d, 271.8d)]
    [InlineData("twoCell", 126.6d, 271.8d)]
    [InlineData("oneCell", 126.6d, 181.2d)]
    [InlineData("absolute", 126.6d, 181.2d)]
    public void DrawingShouldFollowPlacementWhenRowIsInsertedInside(string? editAs, double y, double height)
    {
        // Arrange
        using var stream = CreateDrawingWorkbook(6, 4, TwoCellAnchor(1, 1, 3, 3, Picture("Logo"), EditAs(editAs)));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        workbook.Sheets[0].GetRow(2).InsertCopyBelow();
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldFollowPlacementWhenRowIsInsertedInside)}_{editAs}", workbook);

        // Assert
        AssertRect(146.4d, y, 220.8d, height, Assert.Single(GetImageRects(pdfBytes, 1)));
    }

    [Theory]
    [InlineData("twoCell", 217.2d)]
    [InlineData("oneCell", 217.2d)]
    [InlineData("absolute", 126.6d)]
    public void DrawingShouldFollowPlacementWhenRowIsInsertedAbove(string editAs, double y)
    {
        // Arrange
        using var stream = CreateDrawingWorkbook(6, 4, TwoCellAnchor(1, 1, 3, 3, Picture("Logo"), EditAs(editAs)));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        workbook.Sheets[0].GetRow(1).InsertCopyBelow();
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldFollowPlacementWhenRowIsInsertedAbove)}_{editAs}", workbook);

        // Assert
        AssertRect(146.4d, y, 220.8d, 181.2d, Assert.Single(GetImageRects(pdfBytes, 1)));
    }

    [Theory]
    [InlineData("twoCell", 1, 36d, 181.2d)]
    [InlineData("twoCell", 3, 126.6d, 90.6d)]
    [InlineData("oneCell", 3, 126.6d, 181.2d)]
    [InlineData("absolute", 1, 126.6d, 181.2d)]
    [InlineData("absolute", 3, 126.6d, 181.2d)]
    public void DrawingShouldFollowPlacementWhenRowIsDeleted(string editAs, int row, double y, double height)
    {
        // Arrange
        using var stream = CreateDrawingWorkbook(6, 4, TwoCellAnchor(1, 1, 3, 3, Picture("Logo"), EditAs(editAs)));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        workbook.Sheets[0].DeleteRows(row, row);
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldFollowPlacementWhenRowIsDeleted)}_{editAs}_{row}", workbook);

        // Assert
        AssertRect(146.4d, y, 220.8d, height, Assert.Single(GetImageRects(pdfBytes, 1)));
    }

    [Theory]
    [InlineData(4, 181.2d)]
    [InlineData(3, 90.6d)]
    public void DrawingShouldEndAtDeletedRows(int startRow, double height)
    {
        // Arrange: the picture ends in the middle of row 4
        using var stream = CreateDrawingWorkbook(6, 4, TwoCellAnchor("1 1", "3 3+50", Picture("Logo")));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        workbook.Sheets[0].DeleteRows(startRow, 4);
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldEndAtDeletedRows)}_{startRow}", workbook);

        // Assert
        AssertRect(146.4d, 126.6d, 220.8d, height, Assert.Single(GetImageRects(pdfBytes, 1)));
    }

    [Theory]
    [InlineData("1 1", "2+300 2+300", 146.4d, 126.6d, 220.8d, 181.2d)]
    [InlineData("1+300 1+300", "3 3", 256.8d, 217.2d, 110.4d, 90.6d)]
    public void DrawingShouldKeepLimitedSizeWhenRowIsInserted(string from, string to, double x, double y, double width, double height)
    {
        // Arrange: the offsets are larger than the cells
        using var stream = CreateDrawingWorkbook(6, 4, TwoCellAnchor(from, to, Picture("Logo"), EditAs("oneCell")));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        workbook.Sheets[0].GetRow(2).InsertCopyBelow();
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(DrawingShouldKeepLimitedSizeWhenRowIsInserted)}_{from}", workbook);

        // Assert
        AssertRect(x, y, width, height, Assert.Single(GetImageRects(pdfBytes, 1)));
    }

    [Theory]
    [InlineData("8 12", "1+10 2+10")]
    [InlineData("8 2", "1+10 5+10")]
    [InlineData("1 12", "3+10 2+10")]
    public void DrawingShouldNotBeRenderedWhenItEndsBeforeItsStart(string from, string to)
    {
        // Arrange
        using var stream = CreateDrawingWorkbook(6, 4, TwoCellAnchor(from, to, Picture("Logo")) + TwoCellAnchor(from, to, Shape("Box")));
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var (pdfBytes, warnings) = GenerateWithWarnings($"{nameof(DrawingShouldNotBeRenderedWhenItEndsBeforeItsStart)}_{from}", workbook);

        // Assert
        Assert.Equal(1, TestHelper.GetPageCount(pdfBytes));
        Assert.Equal(0, TestHelper.GetImageCount(pdfBytes, 1));
        Assert.Empty(warnings);
    }

    //--------------------------------------------------------------------------------
    // Helper
    //--------------------------------------------------------------------------------

    private static MemoryStream CreateDrawingWorkbook(
        int rowCount,
        int columnCount,
        string anchors,
        Action<DocumentFormat.OpenXml.Packaging.SpreadsheetDocument>? postProcess = null,
        Action<IXLWorksheet>? configure = null) =>
        CreatePagingWorkbook(rowCount, columnCount, configure, document =>
        {
            TestWorkbookFactory.SetDrawing(document, anchors, OnePxPng);
            postProcess?.Invoke(document);
        });

    private static void SetSizeOfBlankCells(DocumentFormat.OpenXml.Packaging.SpreadsheetDocument document) => HideColumns(document);

    // Row 2 is taller than the page, and the rows that are not in the sheet are hidden
    private static MemoryStream CreateHiddenRowsWorkbook(string anchors) =>
        CreateDrawingWorkbook(
            2,
            4,
            anchors,
            static document => TestWorkbookFactory.SetSheetFormat(document, new SheetFormatProperties { DefaultRowHeight = 13.5d, ZeroHeight = true }),
            static sheet =>
            {
                sheet.Row(2).Height = 400d;
                sheet.PageSetup.Margins.Bottom = 8d;
            });

    // Column A is as wide as the page, and the other columns are hidden
    private static MemoryStream CreateHiddenColumnsWorkbook(string anchors) =>
        CreateDrawingWorkbook(
            4,
            1,
            anchors,
            static document => TestWorkbookFactory.SetSheetFormat(
                document,
                new SheetFormatProperties { DefaultRowHeight = 13.5d },
                new Column { Min = 1, Max = 1, Width = 200d, CustomWidth = true },
                new Column { Min = 2, Max = 16384, Width = 0d, Hidden = true, CustomWidth = true }));

    // One number per page (e.g. "0 1 0")
    private static string GetImageCounts(byte[] pdfBytes) =>
        String.Join(' ', Enumerable.Range(1, TestHelper.GetPageCount(pdfBytes)).Select(x => TestHelper.GetImageCount(pdfBytes, x)));

    // In report coordinates (origin at the top left)
    private static List<ReportRect> GetImageRects(byte[] pdfBytes, int pageNumber)
    {
        var height = TestHelper.GetPageSize(pdfBytes, pageNumber).Height;
        return TestHelper.GetImageBounds(pdfBytes, pageNumber)
            .Select(x => new ReportRect { X = x.Left, Y = height - x.Top, Width = x.Width, Height = x.Height })
            .ToList();
    }

    // Zero-based cells, as in the file
    private static string TwoCellAnchor(int fromColumn, int fromRow, int toColumn, int toRow, string content, string attributes = "", string clientData = "<xdr:clientData/>") =>
        $"<xdr:twoCellAnchor {attributes}>{Marker("from", fromColumn, fromRow)}{Marker("to", toColumn, toRow)}{content}{clientData}</xdr:twoCellAnchor>";

    private static string TwoCellAnchor(string from, string to, string content, string attributes = "") =>
        $"<xdr:twoCellAnchor {attributes}>{Marker("from", from)}{Marker("to", to)}{content}<xdr:clientData/></xdr:twoCellAnchor>";

    private static string OneCellAnchor(string from, int widthPixel, int heightPixel, string content) =>
        $"""<xdr:oneCellAnchor>{Marker("from", from)}<xdr:ext cx="{widthPixel * 9525}" cy="{heightPixel * 9525}"/>{content}<xdr:clientData/></xdr:oneCellAnchor>""";

    private static string EditAs(string? value) => value is null ? string.Empty : $"""editAs="{value}" """;

    private static string Marker(string name, int column, int row, int columnOffset = 0, int rowOffset = 0) =>
        $"<xdr:{name}><xdr:col>{column}</xdr:col><xdr:colOff>{columnOffset}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{rowOffset}</xdr:rowOff></xdr:{name}>";

    // "column row" with the offsets in pixels and points (e.g. "1+10 2+50")
    private static string Marker(string name, string position)
    {
        var values = position.Split(' ').SelectMany(static x => $"{x}+0".Split('+').Take(2)).Select(static x => Int32.Parse(x, CultureInfo.InvariantCulture)).ToList();
        return Marker(name, values[0], values[2], values[1] * 9525, values[3] * 12700);
    }

    private static string NonVisual(string element, string name, string attributes = "") =>
        $"""<xdr:nv{Char.ToUpperInvariant(element[0])}{element[1..]}Pr><xdr:cNvPr id="2" name="{name}" {attributes}/><xdr:cNv{Char.ToUpperInvariant(element[0])}{element[1..]}Pr/></xdr:nv{Char.ToUpperInvariant(element[0])}{element[1..]}Pr>""";

    private static string Picture(string name, string source = """r:embed="rId1" """, string attributes = "", string? transform = null) =>
        $"""<xdr:pic>{NonVisual("pic", name, attributes)}<xdr:blipFill><a:blip {source}/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>{transform ?? Transform(0, 0, 12700, 12700)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>""";

    private static string Shape(string name, string attributes = "") =>
        $"""<xdr:sp macro="" textlink="">{NonVisual("sp", name, attributes)}<xdr:spPr>{Transform(0, 0, 12700, 12700)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>""";

    private static string Connector(string name) =>
        $"""<xdr:cxnSp macro="">{NonVisual("cxnSp", name)}<xdr:spPr>{Transform(0, 0, 12700, 12700)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom></xdr:spPr></xdr:cxnSp>""";

    private static string Chart(string name) =>
        $"""<xdr:graphicFrame macro="">{NonVisual("graphicFrame", name)}<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"/></a:graphic></xdr:graphicFrame>""";

    private static string Transform(int x, int y, int width, int height) =>
        $"""<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{width}" cy="{height}"/></a:xfrm>""";

    private static string GroupTransform(int x, int y, int width, int height, int childX, int childY, int childWidth, int childHeight) =>
        $"""<xdr:grpSpPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{width}" cy="{height}"/><a:chOff x="{childX}" y="{childY}"/><a:chExt cx="{childWidth}" cy="{childHeight}"/></a:xfrm></xdr:grpSpPr>""";
}
