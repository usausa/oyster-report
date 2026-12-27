namespace OysterReport.Tests;

public sealed partial class FeatureTests
{
    [Theory]
    [InlineData(XLBorderStyleValues.Thin, "ThinBorder")]
    [InlineData(XLBorderStyleValues.Medium, "MediumBorder")]
    [InlineData(XLBorderStyleValues.Thick, "ThickBorder")]
    [InlineData(XLBorderStyleValues.Double, "DoubleBorder")]
    [InlineData(XLBorderStyleValues.Dashed, "DashedBorder")]
    [InlineData(XLBorderStyleValues.Dotted, "DottedBorder")]
    public void BorderShouldRenderCellWithBorder(XLBorderStyleValues borderStyle, string cellValue)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("B2");
            cell.Value = cellValue;
            cell.Style.Border.OutsideBorder = borderStyle;
            cell.Style.Border.OutsideBorderColor = XLColor.Black;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(
            $"{nameof(BorderShouldRenderCellWithBorder)}_{borderStyle}",
            stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains(cellValue, TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void BorderShouldRenderColoredBorder()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("B2");
            cell.Value = "ColoredBorder";
            cell.Style.Border.OutsideBorder = XLBorderStyleValues.Medium;
            cell.Style.Border.OutsideBorderColor = XLColor.FromArgb(255, 0, 0);
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(BorderShouldRenderColoredBorder), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        Assert.Contains("ColoredBorder", TestHelper.ExtractAllText(pdfBytes), StringComparison.Ordinal);
    }

    [Fact]
    public void BorderShouldIgnoreAlphaOfRgbColor()
    {
        // Arrange — openpyxl writes 6-digit colors as 00RRGGBB; Excel draws the border without looking at the alpha
        using var stream = TestWorkbookFactory.CreateWorkbook(
            workbook =>
            {
                var sheet = workbook.AddWorksheet("Report");
                var cell = sheet.Cell("B2");
                cell.Value = "ZeroAlphaBorder";
                cell.Style.Border.OutsideBorder = XLBorderStyleValues.Medium;
                cell.Style.Border.OutsideBorderColor = XLColor.FromArgb(0, 255, 0);
            },
            document => TestWorkbookFactory.ReplaceRgbColor(document, "FF00FF00", "0000FF00"));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(BorderShouldIgnoreAlphaOfRgbColor), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var fillColors = TestHelper.GetFillColors(pdfBytes, 1);
        Assert.Equal(4, fillColors.Count(static x => x == (0d, 1d, 0d)));
        Assert.DoesNotContain((0d, 0d, 0d), fillColors);
    }

    [Fact]
    public void BorderShouldRenderTableWithAllSideBorders()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            for (var row = 1; row <= 3; row++)
            {
                for (var col = 1; col <= 3; col++)
                {
                    var cell = sheet.Cell(row, col);
                    cell.Value = $"R{row}C{col}";
                    cell.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                }
            }
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(BorderShouldRenderTableWithAllSideBorders), stream);

        // Assert
        Assert.True(TestHelper.IsValidPdf(pdfBytes));
        var text = TestHelper.ExtractAllText(pdfBytes);
        Assert.Contains("R1C1", text, StringComparison.Ordinal);
        Assert.Contains("R3C3", text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(XLBorderStyleValues.Thin)]
    [InlineData(XLBorderStyleValues.Medium)]
    [InlineData(XLBorderStyleValues.Thick)]
    public void BorderShouldFillCornersOfFrame(XLBorderStyleValues borderStyle)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var range = sheet.Range("B2:C3");
            foreach (var cell in range.Cells())
            {
                cell.Value = "Frame";
            }

            range.Style.Border.OutsideBorder = borderStyle;
            range.Style.Border.OutsideBorderColor = XLColor.Black;
            range.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
            range.Style.Border.InsideBorderColor = XLColor.Black;
        });
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(BorderShouldFillCornersOfFrame)}_{borderStyle}", workbook);

        // Assert: the corners are filled up to the outer edge of the frame, and nothing goes past it
        var options = new ReportRenderOption();
        var width = borderStyle switch
        {
            XLBorderStyleValues.Thick => options.ThickBorderWidth,
            XLBorderStyleValues.Medium => options.MediumBorderWidth,
            _ => options.NormalBorderWidth
        };
        var half = width / 2;
        var topLeft = GetCellBounds(workbook, "B2");
        var bottomRight = GetCellBounds(workbook, "C3");
        var rects = TestHelper.GetFilledRects(pdfBytes, 1, (0d, 0d, 0d));
        Assert.True(IsFilled(rects, topLeft.X - (half / 2), topLeft.Y - (half / 2)));
        Assert.True(IsFilled(rects, bottomRight.Right + (half / 2), topLeft.Y - (half / 2)));
        Assert.True(IsFilled(rects, bottomRight.Right + (half / 2), bottomRight.Bottom + (half / 2)));
        Assert.True(IsFilled(rects, topLeft.X - (half / 2), bottomRight.Bottom + (half / 2)));
        Assert.False(IsFilled(rects, topLeft.X - half - 0.1, topLeft.Y - (half / 2)));
        Assert.False(IsFilled(rects, topLeft.X - (half / 2), topLeft.Y - half - 0.1));
        Assert.False(IsFilled(rects, topLeft.Right, topLeft.Y - half - 0.1));
    }

    [Fact]
    public void BorderShouldJoinDoubleFrameAtCorners()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("B2");
            cell.Value = "Double";
            cell.Style.Border.OutsideBorder = XLBorderStyleValues.Double;
            cell.Style.Border.OutsideBorderColor = XLColor.Black;
        });
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(BorderShouldJoinDoubleFrameAtCorners), workbook);

        // Assert: outer strokes meet at the outer corner, inner strokes at the inner corner, and the gap stays open
        var width = new ReportRenderOption().NormalBorderWidth;
        var offset = Math.Max(RenderConstants.MinimumDoubleBorderGap, width * RenderConstants.DoubleBorderGapWidthMultiplier) / 2;
        var bounds = GetCellBounds(workbook, "B2");
        var rects = TestHelper.GetFilledRects(pdfBytes, 1, (0d, 0d, 0d));
        Assert.True(IsFilled(rects, bounds.X - offset, bounds.Y - offset));
        Assert.True(IsFilled(rects, bounds.X + offset, bounds.Y + offset));
        Assert.False(IsFilled(rects, bounds.X, bounds.Y));
        Assert.False(IsFilled(rects, bounds.X + 0.1, bounds.Y + offset));
        Assert.False(IsFilled(rects, bounds.X + offset, bounds.Y + 0.1));
    }

    [Fact]
    public void BorderShouldKeepFreeLineEndsAtCellEdges()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            var cell = sheet.Cell("B2");
            cell.Value = "Underline";
            cell.Style.Border.BottomBorder = XLBorderStyleValues.Thick;
            cell.Style.Border.BottomBorderColor = XLColor.Black;
        });
        using var workbook = new TemplateWorkbook(stream);

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(BorderShouldKeepFreeLineEndsAtCellEdges), workbook);

        // Assert
        var bounds = GetCellBounds(workbook, "B2");
        var rects = TestHelper.GetFilledRects(pdfBytes, 1, (0d, 0d, 0d));
        Assert.True(IsFilled(rects, bounds.X + 0.1, bounds.Bottom));
        Assert.True(IsFilled(rects, bounds.Right - 0.1, bounds.Bottom));
        Assert.False(IsFilled(rects, bounds.X - 0.1, bounds.Bottom));
        Assert.False(IsFilled(rects, bounds.Right + 0.1, bounds.Bottom));
    }

    [Theory]
    [InlineData(2, new int[0])]
    [InlineData(null, new[] { 2 })]
    public void BorderShouldNotBeRenderedOnHiddenCell(int? hiddenRow, int[] hiddenColumns)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(
            3,
            3,
            sheet =>
            {
                sheet.Cell("B2").Style.Border.OutsideBorder = XLBorderStyleValues.Thick;
                sheet.Cell("B2").Style.Border.OutsideBorderColor = XLColor.Blue;
                if (hiddenRow is { } row)
                {
                    sheet.Row(row).Hide();
                }
            },
            document => HideColumns(document, hiddenColumns));

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(BorderShouldNotBeRenderedOnHiddenCell)}_{hiddenRow}", stream);

        // Assert
        Assert.Empty(TestHelper.GetFilledRects(pdfBytes, 1, (0d, 0d, 1d)));
    }

    [Fact]
    public void BorderShouldNotJoinLinesOfPreviousPage()
    {
        // Arrange: A9 is at the place of A1 on the second page
        using var stream = CreatePagingWorkbook(9, 1, static sheet =>
        {
            sheet.Cell("A1").Style.Border.OutsideBorder = XLBorderStyleValues.Thick;
            sheet.Cell("A9").Style.Border.TopBorder = XLBorderStyleValues.Thin;
            sheet.Cell("A9").Style.Border.TopBorderColor = XLColor.Blue;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(BorderShouldNotJoinLinesOfPreviousPage), stream);

        // Assert
        var line = Assert.Single(TestHelper.GetFilledRects(pdfBytes, 2, (0d, 0d, 1d)));
        Assert.Equal(36d, line.X, 2);
        Assert.Equal(110.4d, line.Width, 2);
    }

    [Fact]
    public void BorderShouldDrawStraightLinesAtOnce()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(3, 4, static sheet =>
        {
            sheet.Range("A1:D3").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            sheet.Range("A1:D3").Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(BorderShouldDrawStraightLinesAtOnce), stream);

        // Assert
        Assert.Equal(
            "-4,-4,3688,8 916,-4,8,2273 -4,751,3688,8 -4,-4,8,2273 1836,-4,8,2273 2756,-4,8,2273 3676,-4,8,2273 -4,1506,3688,8 -4,2261,3688,8",
            TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Theory]
    [InlineData("A1:D1", XLBorderStyleValues.Thin, "0,751,3680,8")]
    [InlineData("C1", XLBorderStyleValues.Medium, "0,751,1840,8 2760,751,920,8 1840,747,920,16")]
    [InlineData("C1", XLBorderStyleValues.None, "0,751,1840,8 2760,751,920,8")]
    public void BorderShouldDrawLineOfOtherStyleSeparately(string range, XLBorderStyleValues style, string expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 4, sheet =>
        {
            sheet.Range("A1:D1").Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            sheet.Range(range).Style.Border.BottomBorder = style;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(BorderShouldDrawLineOfOtherStyleSeparately)}_{style}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Theory]
    [InlineData(XLBorderStyleValues.Dotted, "920,0→920,759 8 [4 4]4 0,755→924,755 8 [4 4]4")]
    [InlineData(XLBorderStyleValues.Dashed, "920,0→920,759 8 [24 8]12 0,755→924,755 8 [24 8]12")]
    [InlineData(XLBorderStyleValues.DashDot, "920,0→920,759 8 [72 24 24 24]12 0,755→924,755 8 [72 24 24 24]12")]
    [InlineData(XLBorderStyleValues.DashDotDot, "920,0→920,759 8 [72 24 24 24 24 24]108 0,755→924,755 8 [72 24 24 24 24 24]108")]
    [InlineData(XLBorderStyleValues.MediumDashed, "920,0→920,763 16 [72 24]12 0,755→928,755 16 [72 24]12")]
    [InlineData(XLBorderStyleValues.MediumDashDot, "920,0→920,763 16 [72 24 24 24]12 0,755→928,755 16 [72 24 24 24]12")]
    [InlineData(XLBorderStyleValues.MediumDashDotDot, "920,0→920,763 16 [72 24 24 24 24 24]108 0,755→928,755 16 [72 24 24 24 24 24]108")]
    [InlineData(XLBorderStyleValues.SlantDashDot, "920,0→920,763 16 [72 24 24 24]12 0,755→928,755 16 [72 24 24 24]12")]
    public void BorderShouldDrawPatternOfStyle(XLBorderStyleValues style, string expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 1, sheet =>
        {
            sheet.Cell("A1").Style.Border.BottomBorder = style;
            sheet.Cell("A1").Style.Border.RightBorder = style;
        });

        // Act
        var pdfBytes = GeneratePdfWithoutCompression(stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetStrokePositions(pdfBytes));
    }

    [Fact]
    public void BorderShouldSlantPattern()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 1, static sheet =>
        {
            sheet.Cell("A1").Style.Border.BottomBorder = XLBorderStyleValues.SlantDashDot;
            sheet.Cell("A1").Style.Border.RightBorder = XLBorderStyleValues.SlantDashDot;
        });

        // Act
        var content = Encoding.Latin1.GetString(GeneratePdfWithoutCompression(stream));

        // Assert: each line is cut at its own bounds, and leans to the right around its center
        Assert.Contains("q\n36 714.33 111.36 1.92 re W n\n1 0 1 1 -715.29 0 cm\nq\n0 0 0 RG\n1.92 w", content, StringComparison.Ordinal);
        Assert.Contains("q\n145.44 714.33 1.92 91.56 re W n\n1 1 0 1 0 -146.4 cm\nq\n0 0 0 RG\n1.92 w", content, StringComparison.Ordinal);
        Assert.Equal(3, content.Split(" l S\nQ\nQ\n").Length);
    }

    [Fact]
    public void BorderShouldStartPatternOutsidePage()
    {
        // Arrange: the line is extended to the outer edge of the vertical line on the edge of the paper
        using var stream = CreatePagingWorkbook(1, 1, static sheet =>
        {
            sheet.PageSetup.Margins.Left = 0d;
            sheet.Cell("A1").Style.Border.BottomBorder = XLBorderStyleValues.Dashed;
            sheet.Cell("A1").Style.Border.LeftBorder = XLBorderStyleValues.Medium;
        });

        // Act
        var content = Encoding.Latin1.GetString(GeneratePdfWithoutCompression(stream));

        // Assert
        Assert.Contains("[2.88 0.96]2.88 d -0.96 ", content, StringComparison.Ordinal);
    }

    [Fact]
    public void BorderShouldJoinPatternLines()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(2, 3, static sheet =>
        {
            sheet.Range("A1:C1").Style.Border.BottomBorder = XLBorderStyleValues.Dashed;
            sheet.Range("B1:B2").Style.Border.RightBorder = XLBorderStyleValues.Thin;
        });

        // Act
        var pdfBytes = GeneratePdfWithoutCompression(stream);

        // Assert
        Assert.Equal("0,755→2760,755 8 [24 8]12", TestHelper.GetStrokePositions(pdfBytes));
    }

    [Fact]
    public void BorderShouldContinuePatternOverLinesOfOtherColors()
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 2, static sheet =>
        {
            sheet.Range("A1:B1").Style.Border.BottomBorder = XLBorderStyleValues.Dashed;
            sheet.Cell("B1").Style.Border.BottomBorderColor = XLColor.Blue;
        });

        // Act
        var pdfBytes = GeneratePdfWithoutCompression(stream);

        // Assert
        Assert.Equal("0,755→920,755 8 [24 8]12 920,755→1840,755 8 [24 8]4", TestHelper.GetStrokePositions(pdfBytes));
    }

    [Theory]
    [InlineData(XLBorderStyleValues.Hair, XLBorderStyleValues.DashDotDot)]
    [InlineData(XLBorderStyleValues.DashDotDot, XLBorderStyleValues.DashDot)]
    [InlineData(XLBorderStyleValues.DashDot, XLBorderStyleValues.Dotted)]
    [InlineData(XLBorderStyleValues.Dotted, XLBorderStyleValues.Dashed)]
    [InlineData(XLBorderStyleValues.Dashed, XLBorderStyleValues.Thin)]
    [InlineData(XLBorderStyleValues.Thin, XLBorderStyleValues.MediumDashDotDot)]
    [InlineData(XLBorderStyleValues.MediumDashDotDot, XLBorderStyleValues.SlantDashDot)]
    [InlineData(XLBorderStyleValues.SlantDashDot, XLBorderStyleValues.MediumDashDot)]
    [InlineData(XLBorderStyleValues.MediumDashDot, XLBorderStyleValues.MediumDashed)]
    [InlineData(XLBorderStyleValues.MediumDashed, XLBorderStyleValues.Medium)]
    [InlineData(XLBorderStyleValues.Medium, XLBorderStyleValues.Thick)]
    [InlineData(XLBorderStyleValues.Thick, XLBorderStyleValues.Double)]
    public void BorderShouldDrawStrongerStyleOfAdjacentCells(XLBorderStyleValues weaker, XLBorderStyleValues stronger)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(2, 2, sheet =>
        {
            foreach (var (address, style, color) in new[] { ("A1", weaker, XLColor.Blue), ("B1", stronger, XLColor.Lime) })
            {
                sheet.Cell(address).Style.Border.BottomBorder = style;
                sheet.Cell(address).Style.Border.BottomBorderColor = color;
            }

            foreach (var (address, style, color) in new[] { ("A2", stronger, XLColor.Lime), ("B2", weaker, XLColor.Blue) })
            {
                sheet.Cell(address).Style.Border.TopBorder = style;
                sheet.Cell(address).Style.Border.TopBorderColor = color;
            }
        });

        // Act
        var content = Encoding.Latin1.GetString(GeneratePdfWithoutCompression(stream));

        // Assert
        Assert.Contains("0 1 0 rg", content, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("0 0 1 rg", content, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(XLBorderStyleValues.Thin, 0xFF0000, 0x0000FF, "0,0,255")]
    [InlineData(XLBorderStyleValues.Double, 0x808080, 0x000000, "0,0,0")]
    [InlineData(XLBorderStyleValues.Hair, 0x020000, 0x000003, "0,0,3")]
    [InlineData(XLBorderStyleValues.Medium, 0x020000, 0x000005, "2,0,0")]
    [InlineData(XLBorderStyleValues.Thick, 0x000100, 0x000004, "0,0,4")]
    [InlineData(XLBorderStyleValues.Thin, 0x000100, 0x000006, "0,1,0")]
    [InlineData(XLBorderStyleValues.Thin, 0x000100, 0x000005, "0,0,5")]
    [InlineData(XLBorderStyleValues.Thin, 0x050000, 0x000200, "0,2,0")]
    [InlineData(XLBorderStyleValues.Thin, 0x05FF00, 0x00FF0A, "0,255,10")]
    [InlineData(XLBorderStyleValues.Thin, 0x123456, 0x123456, "18,52,86")]
    public void BorderShouldDrawDarkerColorOfAdjacentCells(XLBorderStyleValues style, int first, int second, string expected)
    {
        // Arrange: the lightness is 2R + 5G + B, and more blue or green is preferred in the same lightness
        using var stream = CreatePagingWorkbook(3, 4, sheet =>
        {
            foreach (var (address, color) in new[] { ("A1", first), ("C1", second) })
            {
                sheet.Cell(address).Style.Border.BottomBorder = style;
                sheet.Cell(address).Style.Border.BottomBorderColor = XLColor.FromArgb((0xFF << 24) | color);
            }

            foreach (var (address, color) in new[] { ("A2", second), ("C2", first) })
            {
                sheet.Cell(address).Style.Border.TopBorder = style;
                sheet.Cell(address).Style.Border.TopBorderColor = XLColor.FromArgb((0xFF << 24) | color);
            }

            foreach (var (address, color) in new[] { ("A3", first), ("C3", second) })
            {
                sheet.Cell(address).Style.Border.RightBorder = style;
                sheet.Cell(address).Style.Border.RightBorderColor = XLColor.FromArgb((0xFF << 24) | color);
            }

            foreach (var (address, color) in new[] { ("B3", second), ("D3", first) })
            {
                sheet.Cell(address).Style.Border.LeftBorder = style;
                sheet.Cell(address).Style.Border.LeftBorderColor = XLColor.FromArgb((0xFF << 24) | color);
            }
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(BorderShouldDrawDarkerColorOfAdjacentCells)}_{style}_{first:X6}_{second:X6}", stream);

        // Assert: the page and the background of A1 are filled first
        var colors = TestHelper.GetFillColors(pdfBytes, 1).Skip(2).ToList();
        Assert.Equal(style == XLBorderStyleValues.Double ? 8 : 4, colors.Count);
        Assert.All(colors, x => Assert.Equal(expected, String.Create(CultureInfo.InvariantCulture, $"{x.R * 255:0},{x.G * 255:0},{x.B * 255:0}")));
    }

    [Theory]
    [InlineData(XLBorderStyleValues.Hair, 100, "0,754.5,920,1")]
    [InlineData(XLBorderStyleValues.Hair, 50, "0,377.5,460,1")]
    [InlineData(XLBorderStyleValues.Thin, 50, "0,376,460,4")]
    [InlineData(XLBorderStyleValues.Double, 100, "0,743,920,8 0,759,920,8")]
    [InlineData(XLBorderStyleValues.Double, 50, "0,372,460,4 0,380,460,4")]
    public void BorderShouldScaleWidthsExceptHair(XLBorderStyleValues style, int scale, string expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(1, 1, sheet =>
        {
            sheet.PageSetup.Scale = scale;
            sheet.Cell("A1").Style.Border.BottomBorder = style;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(BorderShouldScaleWidthsExceptHair)}_{style}_{scale}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Theory]
    [InlineData("B1", "Lime", "0,743,920,8 0,759,920,8 920,743,916,8 920,759,932,8 1844,743,916,8 1828,759,932,8")]
    [InlineData("B2", "Lime", "0,743,920,8 0,759,920,8 920,743,932,8 920,759,916,8 1828,743,932,8 1844,759,916,8")]
    [InlineData("B1", "Black", "0,743,920,8 0,759,920,8 1828,0,8,751 1844,0,8,751 920,743,916,8 920,759,932,8 1844,743,916,8 1828,759,932,8")]
    public void BorderShouldStopDoubleLinesAtDoubleLine(string doubleLine, string color, string expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(2, 3, sheet =>
        {
            sheet.Range("A1:C1").Style.Border.BottomBorder = XLBorderStyleValues.Double;
            sheet.Cell(doubleLine).Style.Border.RightBorder = XLBorderStyleValues.Double;
            sheet.Cell(doubleLine).Style.Border.RightBorderColor = XLColor.FromName(color);
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(BorderShouldStopDoubleLinesAtDoubleLine)}_{doubleLine}_{color}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Theory]
    [InlineData("A1:D1", "B1:B2", "0,751,1836,8 1844,751,1836,8")]
    [InlineData("A1:B1", "B1", "0,751,1852,8")]
    [InlineData("A1:B1", "B2", "0,751,1852,8")]
    public void BorderShouldStopLinesAtDoubleLine(string lines, string doubleLine, string expected)
    {
        // Arrange
        using var stream = CreatePagingWorkbook(2, 4, sheet =>
        {
            sheet.Range(lines).Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            sheet.Range(doubleLine).Style.Border.RightBorder = XLBorderStyleValues.Double;
            sheet.Range(doubleLine).Style.Border.RightBorderColor = XLColor.Blue;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave($"{nameof(BorderShouldStopLinesAtDoubleLine)}_{doubleLine.Replace(':', '-')}", stream);

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Fact]
    public void BorderShouldKeepOrderOfColors()
    {
        // Arrange: the right line of A1, the left line of B1:B2, and the right line of A2 overlap
        using var stream = CreatePagingWorkbook(2, 2, static sheet =>
        {
            sheet.Range("B1:B2").Merge();
            sheet.Range("A1:A2").Style.Border.RightBorder = XLBorderStyleValues.Thin;
            sheet.Range("B1:B2").Style.Border.LeftBorder = XLBorderStyleValues.Thin;
            sheet.Range("B1:B2").Style.Border.LeftBorderColor = XLColor.Blue;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(BorderShouldKeepOrderOfColors), stream);

        // Assert
        Assert.Equal([(1d, 1d, 1d), (1d, 0d, 0d), (0d, 0d, 0d), (0d, 0d, 1d), (0d, 0d, 0d)], TestHelper.GetFillColors(pdfBytes, 1));
    }

    [Fact]
    public void BorderShouldDrawOverlappingLinesOfMergedCell()
    {
        // Arrange: the bottom line of A1:B1 and the top lines of A2 and B2 overlap
        using var stream = CreatePagingWorkbook(2, 4, static sheet =>
        {
            sheet.Range("A1:B1").Merge();
            sheet.Range("A1:D1").Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            sheet.Range("A2:D2").Style.Border.TopBorder = XLBorderStyleValues.Thin;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(BorderShouldDrawOverlappingLinesOfMergedCell), stream);

        // Assert
        Assert.Equal("0,751,3680,8 0,751,1840,8", TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Fact]
    public void BorderShouldDrawLongerLineOfMergedCell()
    {
        // Arrange: the top line of B2:C2 starts in the middle of the bottom line of A1:B1
        using var stream = CreatePagingWorkbook(2, 4, static sheet =>
        {
            sheet.Range("B2:C2").Merge();
            sheet.Range("A1:B1").Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            sheet.Range("B2:C2").Style.Border.TopBorder = XLBorderStyleValues.Thin;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(BorderShouldDrawLongerLineOfMergedCell), stream);

        // Assert
        Assert.Equal("0,751,1840,8 920,751,1840,8", TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    [Fact]
    public void BorderShouldReachEdgeOfThickestLine()
    {
        // Arrange: the bottom line of A1:B1 and the top line of A2 overlap
        using var stream = CreatePagingWorkbook(2, 2, static sheet =>
        {
            sheet.Range("A1:B1").Merge();
            sheet.Range("A1:B1").Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            sheet.Cell("A1").Style.Border.LeftBorder = XLBorderStyleValues.Thin;
            sheet.Cell("A2").Style.Border.TopBorder = XLBorderStyleValues.Thick;
        });

        // Act
        var pdfBytes = TestHelper.GeneratePdfAndSave(nameof(BorderShouldReachEdgeOfThickestLine), stream);

        // Assert
        Assert.Equal("-4,751,1844,8 -4,0,8,767 -4,743,924,24", TestHelper.GetRectPositions(pdfBytes, (0d, 0d, 0d)));
    }

    private static byte[] GeneratePdfWithoutCompression(MemoryStream stream)
    {
        using var workbook = new TemplateWorkbook(stream);
        using var output = new MemoryStream();
        new OysterReportEngine { CompressContentStreams = false }.GeneratePdf(workbook, output);
        return output.ToArray();
    }

    private static bool IsFilled(IEnumerable<ReportRect> rects, double x, double y) =>
        rects.Any(r => (r.X <= x) && (x <= r.Right) && (r.Y <= y) && (y <= r.Bottom));
}
