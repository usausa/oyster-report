namespace OysterReport.Tests;

using System.Buffers.Binary;
using System.IO.Compression;

using OysterReport.Internal.Pdf;

using UglyToad.PdfPig;

public sealed class RenderOptionTests
{
    private static readonly byte[] OnePxPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+kZs8AAAAASUVORK5CYII=");

    // Not decodable by the built-in decoders (RIFF/WEBP container)
    private static readonly byte[] FakeWebp = "RIFF\u0010\0\0\0WEBPVP8 \u0004\0\0\0\0\0\0\0"u8.ToArray();

    //--------------------------------------------------------------------------------
    // Image converter
    //--------------------------------------------------------------------------------

    [Fact]
    public void ImageConverterShouldEmbedConvertedImage()
    {
        // Arrange
        var converted = new List<int>();
        var options = new ReportRenderOption
        {
            ImageConverter = bytes =>
            {
                converted.Add(bytes.Length);
                return OnePxPng;
            }
        };
        var warnings = new List<ReportRenderWarning>();
        options.OnRenderWarning = warnings.Add;

        // Act
        var pdf = Render(CreateWorkbookWithImage(FakeWebp), options);

        // Assert
        Assert.Equal(new[] { FakeWebp.Length }, converted);
        Assert.Empty(warnings);
        Assert.Equal(1, TestHelper.GetImageCount(pdf, 1));
    }

    [Theory]
    [InlineData("jpg", 3, new byte[] { 0xFE })]
    [InlineData("bmp", 18, new byte[] { 0, 0, 0, 0 })]
    [InlineData("bmp", 18, new byte[] { 0xFF, 0xFF, 0xFF, 0xFF })]
    [InlineData("bmp", 22, new byte[] { 0, 0, 0, 0 })]
    [InlineData("bmp", 28, new byte[] { 0, 0 })]
    [InlineData("png", 16, new byte[] { 0, 0, 0, 0 })]
    [InlineData("png", 20, new byte[] { 0xFF, 0xFF, 0xFF, 0xFF })]
    [InlineData("png", 24, new byte[] { 32 })]
    [InlineData("png", 41, new byte[] { 0x78, 0xBB })]
    public void ImageConverterShouldReceiveBrokenImage(string format, int offset, byte[] value)
    {
        // Arrange: 1 x 1 images with a broken size, bit depth or compression header
        var image = format switch
        {
            "jpg" => [0xFF, 0xD8, 0xFF, 0xC0, 0, 11, 8, 0, 1, 0, 1, 1, 1, 0x11, 0],
            "bmp" => Convert.FromBase64String("Qk06AAAAAAAAADYAAAAoAAAAAQAAAAEAAAABABgAAAAAAAQAAAAAAAAAAAAAAAAAAAAAAAAA/wAAAA=="),
            _ => Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
        };
        value.CopyTo(image, offset);
        var converted = new List<int>();
        var warnings = new List<ReportRenderWarning>();
        var options = new ReportRenderOption
        {
            ImageConverter = bytes =>
            {
                converted.Add(bytes.Length);
                return OnePxPng;
            },
            OnRenderWarning = warnings.Add
        };

        // Act
        var pdf = Render(CreateWorkbookWithImage(image), options);

        // Assert
        Assert.Equal(new[] { image.Length }, converted);
        Assert.Empty(warnings);
        Assert.Equal(1, TestHelper.GetImageCount(pdf, 1));
    }

    [Fact]
    public void ImageConverterShouldWarnWhenItReturnsNull()
    {
        // Arrange
        var warnings = new List<ReportRenderWarning>();
        var options = new ReportRenderOption { ImageConverter = static _ => null, OnRenderWarning = warnings.Add };

        // Act
        var pdf = Render(CreateWorkbookWithImage(FakeWebp), options);

        // Assert
        Assert.Contains(warnings, static x => x.Kind == ReportRenderWarningKind.ImageDecodeFailed);
        Assert.Equal(0, TestHelper.GetImageCount(pdf, 1));
    }

    //--------------------------------------------------------------------------------
    // Warnings
    //--------------------------------------------------------------------------------

    [Fact]
    public void MissingGlyphShouldRaiseWarning()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var cell = workbook.AddWorksheet("Report").Cell("A1");
            cell.Value = "日本語\U0001F600";
            cell.Style.Font.FontName = "ＭＳ ゴシック";
        });
        var warnings = new List<ReportRenderWarning>();
        var options = new ReportRenderOption { OnRenderWarning = warnings.Add };

        // Act
        Render(stream, options, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        var warning = Assert.Single(warnings, static x => x.Kind == ReportRenderWarningKind.MissingGlyph);
        Assert.Equal("Report", warning.SheetName);
        Assert.Equal("IPAexGothic", warning.Source);
        Assert.Contains("\U0001F600", warning.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("日", warning.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void MissingGlyphShouldIgnoreInvisibleLetter()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var cell = workbook.AddWorksheet("Report").Cell("A1");
            cell.Value = "日本\t\U0001F600";
            cell.Style.Font.FontName = "ＭＳ ゴシック";
        });
        var warnings = new List<ReportRenderWarning>();
        var options = new ReportRenderOption { OnRenderWarning = warnings.Add };

        // Act
        Render(stream, options, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        var warning = Assert.Single(warnings, static x => x.Kind == ReportRenderWarningKind.MissingGlyph);
        Assert.Contains("characters=[\U0001F600]", warning.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RestrictedFontShouldRaiseWarningAndStillEmbed()
    {
        // Arrange: OS/2 fsType = 0x0002 (Restricted License embedding)
        var font = File.ReadAllBytes(TestHelper.IpaExGothicFontPath);
        BinaryPrimitives.WriteUInt16BigEndian(font.AsSpan(FindTable(font, "OS/2") + 8), 0x0002);
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var cell = workbook.AddWorksheet("Report").Cell("A1");
            cell.Value = "埋め込み";
            cell.Style.Font.FontName = "Restricted";
        });
        var warnings = new List<ReportRenderWarning>();
        var options = new ReportRenderOption { OnRenderWarning = warnings.Add };

        // Act
        var pdf = Render(stream, options, new SingleFontResolver("Restricted", font));

        // Assert
        var warning = Assert.Single(warnings, static x => x.Kind == ReportRenderWarningKind.FontEmbeddingRestricted);
        Assert.Contains("restricted license", warning.Message, StringComparison.Ordinal);
        Assert.Contains("埋め込み", TestHelper.ExtractAllText(pdf), StringComparison.Ordinal);
    }

    //--------------------------------------------------------------------------------
    // Cell text
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(null, 100, "左@16,91 中@173,212 右@322,333")]
    [InlineData(0d, 100, "左@0,91 中@173,212 右@338,333")]
    [InlineData(6d, 100, "左@50,91 中@173,212 右@288,333")]
    [InlineData(6d, 50, "左@25,48 中@88,109 右@144,170")]
    public void HorizontalCellTextPaddingShouldMoveText(double? padding, int scale, string expected)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.PageSetup.Scale = scale;
            sheet.PageSetup.Margins.SetLeft(0.5d).SetTop(0.5d);
            sheet.Range("A1:A3").Style.Font.FontName = "ＭＳ ゴシック";
            sheet.Cell("A1").Value = "左";
            sheet.Cell("A2").Value = "中";
            sheet.Cell("A2").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            sheet.Cell("A3").Value = "右";
            sheet.Cell("A3").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
        });

        // Act
        var pdf = Render(stream, new ReportRenderOption { HorizontalCellTextPadding = padding }, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        Assert.Equal(expected, TestHelper.GetTextPositions(pdf));
    }

    [Theory]
    [InlineData(null, XLFontUnderlineValues.Single, 100, "16,102,92,5 16,49,92,7")]
    [InlineData(3d, XLFontUnderlineValues.Single, 100, "16,102,92,25 16,49,92,50")]
    [InlineData(3d, XLFontUnderlineValues.Single, 50, "10,54,46,12.5 10,27,46,25")]
    [InlineData(3d, XLFontUnderlineValues.Double, 100, "16,93,92,5 16,104,92,5 16,49,92,50")]
    public void LineWidthShouldWidenThinLine(double? width, XLFontUnderlineValues underline, int scale, string expected)
    {
        // Arrange: double lines keep their width
        using var stream = TestWorkbookFactory.CreateWorkbook(workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.PageSetup.Scale = scale;
            sheet.PageSetup.Margins.SetLeft(0.5d).SetTop(0.5d);
            sheet.Cell("A1").Value = "線";
            sheet.Cell("A1").Style.Font.FontName = "ＭＳ ゴシック";
            sheet.Cell("A1").Style.Font.Underline = underline;
            sheet.Cell("A1").Style.Font.Strikethrough = true;
            sheet.Cell("A1").Style.Font.FontColor = XLColor.Red;
        });
        var options = new ReportRenderOption();
        if (width is { } value)
        {
            options.UnderlineWidth = value;
            options.StrikeoutWidth = value * 2;
        }

        // Act
        var pdf = Render(stream, options, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdf, (1d, 0d, 0d)));
    }

    [Theory]
    [InlineData(100, "158,106,53,25 158,70,53,50")]
    [InlineData(50, "158,57,27,12.5 158,40,27,25")]
    public void LineWidthShouldWidenThinLineOfHeader(int scale, string expected)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            workbook =>
            {
                var sheet = workbook.AddWorksheet("Report");
                sheet.PageSetup.Scale = scale;
                sheet.Cell("A1").Value = "Text";
            },
            static document => TestWorkbookFactory.GetWorksheet(document).Append(new HeaderFooter(new OddHeader("&L&KFF0000&U&SA"))));

        // Act
        var pdf = Render(stream, new ReportRenderOption { UnderlineWidth = 3d, StrikeoutWidth = 6d }, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        Assert.Equal(expected, TestHelper.GetRectPositions(pdf, (1d, 0d, 0d)));
    }

    [Fact]
    public void DefaultCellFontSizeShouldBeUsedForFontOfZeroSize()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(
            static workbook =>
            {
                var cell = workbook.AddWorksheet("Report").Cell("A1");
                cell.Value = "A";
                cell.Style.Font.FontName = "ＭＳ ゴシック";
            },
            static document =>
            {
                foreach (var size in document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!.Descendants<FontSize>().Skip(1))
                {
                    size.Val = 0d;
                }
            });

        // Act
        var pdf = Render(stream, new ReportRenderOption { DefaultCellFontSize = 18d }, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        Assert.Equal(18d, TestHelper.GetLetters(pdf, 1)[0].PointSize, 2);
    }

    //--------------------------------------------------------------------------------
    // Font collections
    //--------------------------------------------------------------------------------

    [Fact]
    public void FontCollectionFaceShouldBeSelectedByNameOrIndex()
    {
        // Arrange
        var collection = BuildCollection(
            File.ReadAllBytes(AssetPath("OysterTestCompactFont.otf")),
            File.ReadAllBytes(AssetPath("OysterTestCompactFontCid.otf")));

        // Act
        var byName = ResolveFace(collection, "Oyster Test CFF CID", null);
        var byIndex = ResolveFace(collection, "Oyster Test CFF CID", 0);
        var fallback = ResolveFace(collection, "Unknown Face", null);

        // Assert
        Assert.Equal(1, TrueTypeFont.FindFaceIndex(collection, "Oyster Test CFF CID"));
        Assert.True(byName.CompactFont!.IsCidKeyed);
        Assert.False(byIndex.CompactFont!.IsCidKeyed);
        Assert.False(fallback.CompactFont!.IsCidKeyed);
    }

    //--------------------------------------------------------------------------------
    // Font discovery
    //--------------------------------------------------------------------------------

    [Fact]
    public void FontDirectoriesAndAliasesShouldBeUsedWithoutSystemFonts()
    {
        // Arrange
        var directory = CreateFontDirectory();
        try
        {
            var options = new ReportRenderOption
            {
                UseSystemFonts = false,
                FontDirectories = [directory.FullName],
                FontAliases = new Dictionary<string, IReadOnlyList<string>> { ["My Report Font"] = ["IPAexGothic"] },
                HeaderFooterFallbackFonts = ["IPAexGothic"]
            };
            using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
            {
                var sheet = workbook.AddWorksheet("Report");
                sheet.Cell("A1").Value = "直接指定";
                sheet.Cell("A1").Style.Font.FontName = "IPAexGothic";
                sheet.Cell("A2").Value = "別名";
                sheet.Cell("A2").Style.Font.FontName = "my report font";
            });

            // Act
            var pdf = Render(stream, options);

            // Assert
            var text = TestHelper.ExtractAllText(pdf);
            Assert.Contains("直接指定", text, StringComparison.Ordinal);
            Assert.Contains("別名", text, StringComparison.Ordinal);
        }
        finally
        {
            directory.Delete(true);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void VariableFontShouldBeUsedInWeightOfCell(bool isResolver)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Range("A1:A2").Style.Font.FontName = "Oyster Test Variable";
            sheet.Cell("A1").Value = "A";
            sheet.Cell("A2").Value = "B";
            sheet.Cell("A2").Style.Font.Bold = true;
        });
        var options = new ReportRenderOption
        {
            UseSystemFonts = false,
            FontDirectories = isResolver ? [] : [Path.GetDirectoryName(TestHelper.VariableFontPath)!]
        };

        // Act
        var pdf = Render(stream, options, isResolver ? new SingleFontResolver("Oyster Test Variable", File.ReadAllBytes(TestHelper.VariableFontPath)) : null);

        // Assert
        Assert.Equal("A:OysterTestVariable-Regular B:OysterTestVariable-Bold", String.Join(' ', TestHelper.GetLetters(pdf, 1).Select(static x => $"{x.Value}:{x.FontName![7..]}")));
    }

    [Fact]
    public void VariableFontShouldBeBoldWhenNameOfFaceIsUsed()
    {
        // Arrange: the resolver does not know the name of the face
        var resolver = new SingleFontResolver("Requested", File.ReadAllBytes(TestHelper.VariableFontPath), "Face");
        var manager = new PdfFontManager(resolver, FontLocator.Create(new ReportRenderOption { UseSystemFonts = false }));
        manager.Resolve(new ReportFont { Name = "Requested" }, 11);

        // Act
        var font = manager.Resolve(new ReportFont { Name = "Face", Bold = true }, 11);

        // Assert
        Assert.Equal("OysterTestVariable-Bold", font.Face.PostScriptName);
        Assert.False(font.SimulateBold);
    }

    [Fact]
    public void VariableFontShouldNotBeBoldWhenResolverSimulatesBold()
    {
        // Arrange
        var resolver = new SingleFontResolver("Requested", File.ReadAllBytes(TestHelper.VariableFontPath), mustSimulateBold: true);
        var manager = new PdfFontManager(resolver, FontLocator.Create(new ReportRenderOption { UseSystemFonts = false }));

        // Act
        var font = manager.Resolve(new ReportFont { Name = "Requested", Bold = true }, 11);

        // Assert
        Assert.Equal("OysterTestVariable-Regular", font.Face.PostScriptName);
        Assert.True(font.SimulateBold);
    }

    [Fact]
    public void DisabledSystemFontsShouldFailWhenNoFontIsAvailable()
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook => workbook.AddWorksheet("Report").Cell("A1").Value = "Text");
        var options = new ReportRenderOption { UseSystemFonts = false };

        // Act / Assert
        Assert.Throws<InvalidOperationException>(() => Render(stream, options));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("&L&B&C&R")]
    public void HeaderFooterFontShouldNotBeRequiredWithoutText(string? header)
    {
        // Arrange
        using var stream = CreateHeaderWorkbook("Cell Font", header);

        // Act
        var pdf = Render(stream, new ReportRenderOption { UseSystemFonts = false }, new SingleFontResolver("Cell Font", File.ReadAllBytes(TestHelper.IpaExGothicFontPath)));

        // Assert
        Assert.Equal("日本", TestHelper.ExtractAllText(pdf));
    }

    [Fact]
    public void HeaderFooterFontShouldFailWhenNoFontIsAvailable()
    {
        // Arrange
        using var stream = CreateHeaderWorkbook("Cell Font", "&LAB");
        var resolver = new SingleFontResolver("Cell Font", File.ReadAllBytes(TestHelper.IpaExGothicFontPath));

        // Act / Assert
        Assert.Throws<InvalidOperationException>(() => Render(stream, new ReportRenderOption { UseSystemFonts = false }, resolver));
    }

    [Fact]
    public void HeaderFooterFontShouldBeResolvedByFontResolver()
    {
        // Arrange
        var directory = CreateFontDirectory();
        try
        {
            using var stream = CreateHeaderWorkbook("IPAexGothic", "&LAB");
            var options = new ReportRenderOption { UseSystemFonts = false, FontDirectories = [directory.FullName], HeaderFooterFallbackFonts = ["Missing Font", "Header Font"] };

            // Act
            var pdf = Render(stream, options, new SingleFontResolver("Header Font", File.ReadAllBytes(AssetPath("OysterTestCompactFont.otf"))));

            // Assert
            var letters = TestHelper.GetLetters(pdf, 1);
            Assert.EndsWith("IPAexGothic", letters.Single(static x => x.Value == "日").FontName, StringComparison.Ordinal);
            Assert.EndsWith("OysterTestCff", letters.Single(static x => x.Value == "A").FontName, StringComparison.Ordinal);
        }
        finally
        {
            directory.Delete(true);
        }
    }

    [Theory]
    [InlineData("&LA漢B字", "A@450:OysterTestCff:92 漢@505:IPAexGothic:92 B@597:OysterTestCff:92 字@654:IPAexGothic:92", false)]
    [InlineData("&LA漢 字B", "A@450:OysterTestCff:92 漢@505:IPAexGothic:92 字@620:IPAexGothic:92 B@712:OysterTestCff:92", false)]
    [InlineData("&LC漢C", "C@450:OysterTestVariable-Regular:92 漢@519:IPAexGothic:92 C@611:IPAexGothic:92", false)]
    [InlineData("&L&XA漢", "A@450:OysterTestCff:61 漢@487:IPAexGothic:61", false)]
    [InlineData("&LA\U0001F600B", "A@450:OysterTestCff:92 B@551:OysterTestCff:92", true)]
    public void HeaderFooterFontShouldBeReplacedForMissingGlyph(string header, string expected, bool isMissing)
    {
        // Arrange
        using var stream = CreateHeaderWorkbook("Header Font", header, "Header Font");
        var warnings = new List<ReportRenderWarning>();
        var options = new ReportRenderOption
        {
            UseSystemFonts = false,
            FontDirectories = [Path.GetDirectoryName(TestHelper.IpaExGothicFontPath)!, Path.GetDirectoryName(TestHelper.VariableFontPath)!],
            HeaderFooterFallbackFonts = ["Missing Font", "Oyster Test Variable", "IPAexGothic"],
            OnRenderWarning = warnings.Add
        };

        // Act
        var pdf = Render(stream, options, new SingleFontResolver("Header Font", File.ReadAllBytes(AssetPath("OysterTestCompactFont.otf"))));

        // Assert
        var top = TestHelper.GetPageSize(pdf, 1).Height - 50d;
        var letters = TestHelper.GetLetters(pdf, 1).Where(x => (x.StartBaseLine.Y > top) && (x.Value[0] >= 'A'));
        Assert.Equal(expected, String.Join(' ', letters.Select(static x => $"{x.Value}@{x.StartBaseLine.X / 0.12d:0}:{x.FontName![7..]}:{x.PointSize / 0.12d:0}")));
        Assert.Equal(isMissing, warnings.Any(static x => (x.Kind == ReportRenderWarningKind.MissingGlyph) && x.Message.Contains("\U0001F600", StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData(null, 11.04d)]
    [InlineData(9d, 9d)]
    public void HeaderFooterFontSizeShouldReplaceStandardSize(double? fontSize, double expected)
    {
        // Arrange
        using var stream = CreateHeaderWorkbook("ＭＳ ゴシック", "&LAB&14C", "ＭＳ ゴシック");

        // Act
        var pdf = Render(stream, new ReportRenderOption { HeaderFooterFontSize = fontSize }, new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        var letters = TestHelper.GetLetters(pdf, 1);
        Assert.Equal(expected, letters.Single(static x => x.Value == "A").PointSize, 2);
        Assert.Equal(14.04d, letters.Single(static x => x.Value == "C").PointSize, 2);
    }

    [Fact]
    public void TemplateWorkbookShouldMeasureColumnsWithConfiguredFonts()
    {
        // Arrange
        var directory = CreateFontDirectory();
        try
        {
            // The workbook standard font (11pt) is mapped to IPAexGothic in the configured directory
            using var stream = TestWorkbookFactory.CreateWorkbook(
                static workbook => workbook.AddWorksheet("Report").Cell("A1").Value = "Text",
                static document => TestWorkbookFactory.SetStandardFont(document, "Corporate Gothic", 11d));
            var bytes = stream.ToArray();
            var aliases = new Dictionary<string, IReadOnlyList<string>> { ["Corporate Gothic"] = ["IPAexGothic"] };

            // Act
            using var configured = new TemplateWorkbook(new MemoryStream(bytes), new ReportRenderOption { UseSystemFonts = false, FontDirectories = [directory.FullName], FontAliases = aliases });
            using var unavailable = new TemplateWorkbook(new MemoryStream(bytes), new ReportRenderOption { UseSystemFonts = false });

            // Assert: 11pt IPAexGothic digits are 9 px at 96 dpi; without any font the 7 px fallback is used
            Assert.Equal(9d, configured.ReportWorkbook.MeasurementProfile.MaxDigitWidth);
            Assert.Equal(7d, unavailable.ReportWorkbook.MeasurementProfile.MaxDigitWidth);
        }
        finally
        {
            directory.Delete(true);
        }
    }

    //--------------------------------------------------------------------------------
    // Document
    //--------------------------------------------------------------------------------

    [Fact]
    public void MetadataShouldIncludeCreationDateAndFileIdentifier()
    {
        // Arrange
        var bytes = CreateTextWorkbook();

        // Act
        var pdf = Render(new MemoryStream(bytes), new ReportRenderOption(), new TestFontResolver(TestHelper.IpaExGothicFontPath));

        // Assert
        using var document = PdfDocument.Open(pdf);
        Assert.False(String.IsNullOrEmpty(document.Information.CreationDate));
        Assert.Contains("/ID [<", Encoding.Latin1.GetString(pdf), StringComparison.Ordinal);
    }

    [Fact]
    public void OutputWithoutMetadataShouldBeDeterministic()
    {
        // Arrange
        var bytes = CreateTextWorkbook();

        // Act
        var first = Render(new MemoryStream(bytes), new ReportRenderOption(), new TestFontResolver(TestHelper.IpaExGothicFontPath), embedMetadata: false);
        var second = Render(new MemoryStream(bytes), new ReportRenderOption(), new TestFontResolver(TestHelper.IpaExGothicFontPath), embedMetadata: false);

        // Assert
        Assert.Equal(first, second);
        using var document = PdfDocument.Open(first);
        Assert.True(String.IsNullOrEmpty(document.Information.CreationDate));
        Assert.Contains("/ID [<", Encoding.Latin1.GetString(first), StringComparison.Ordinal);
    }

    [Fact]
    public void GeneratePdfShouldWriteToNonSeekableStream()
    {
        // Arrange
        using var template = new TemplateWorkbook(new MemoryStream(CreateTextWorkbook()));
        var engine = new OysterReportEngine { FontResolver = new TestFontResolver(TestHelper.IpaExGothicFontPath) };
        using var buffer = new MemoryStream();
        using var output = new ForwardOnlyStream(buffer);

        // Act
        engine.GeneratePdf(template, output);

        // Assert
        Assert.True(TestHelper.IsValidPdf(buffer.ToArray()));
        Assert.Contains("帳票", TestHelper.ExtractAllText(buffer.ToArray()), StringComparison.Ordinal);
    }

    //--------------------------------------------------------------------------------
    // Helper
    //--------------------------------------------------------------------------------

    private static string AssetPath(string fileName) => Path.Combine(AppContext.BaseDirectory, "Assets", fileName);

    [Theory]
    [InlineData(0d, 0)]
    [InlineData(0.5d, 1)]
    public void NormalBorderWidthShouldBeUsedForPattern(double width, int expected)
    {
        // Arrange
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
            workbook.AddWorksheet("Report").Cell("B2").Style.Border.BottomBorder = XLBorderStyleValues.Dashed);

        // Act
        var pdf = Render(stream, new ReportRenderOption { NormalBorderWidth = width });

        // Assert
        Assert.Equal(expected, TestHelper.GetOperators(pdf, 1).Count(static x => x == "S"));
    }

    private static byte[] Render(MemoryStream workbookStream, ReportRenderOption options, IReportFontResolver? resolver = null, bool embedMetadata = true)
    {
        workbookStream.Position = 0;
        using var template = new TemplateWorkbook(workbookStream, options);
        var engine = new OysterReportEngine { FontResolver = resolver, RenderingOptions = options, EmbedDocumentMetadata = embedMetadata };
        using var output = new MemoryStream();
        engine.GeneratePdf(template, output);
        return output.ToArray();
    }

    private static byte[] CreateTextWorkbook()
    {
        using var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var cell = workbook.AddWorksheet("Report").Cell("A1");
            cell.Value = "帳票";
            cell.Style.Font.FontName = "ＭＳ ゴシック";
        });
        return stream.ToArray();
    }

    private static MemoryStream CreateHeaderWorkbook(string fontName, string? header, string? standardFontName = null) =>
        TestWorkbookFactory.CreateWorkbook(
            workbook =>
            {
                var cell = workbook.AddWorksheet("Report").Cell("A1");
                cell.Value = "日本";
                cell.Style.Font.FontName = fontName;
            },
            document =>
            {
                if (standardFontName is not null)
                {
                    TestWorkbookFactory.SetStandardFont(document, standardFontName, 11d);
                }

                if (header is not null)
                {
                    TestWorkbookFactory.GetWorksheet(document).Append(new HeaderFooter(new OddHeader(header)));
                }
            });

    // Workbook whose picture part holds the given bytes (ClosedXML only accepts known formats, so the part is replaced)
    private static MemoryStream CreateWorkbookWithImage(byte[] imageBytes)
    {
        var stream = TestWorkbookFactory.CreateWorkbook(static workbook =>
        {
            var sheet = workbook.AddWorksheet("Report");
            sheet.Cell("A1").Value = "Image";
            sheet.Cell("D6").Value = "End";
            using var image = new MemoryStream(OnePxPng, writable: false);
            sheet.AddPicture(image, XLPictureFormat.Png, "Picture").MoveTo(sheet.Cell("B2")).WithSize(40, 30);
        });

        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = archive.Entries.First(static x => x.FullName.StartsWith("xl/media/", StringComparison.Ordinal));
            using var entryStream = entry.Open();
            entryStream.SetLength(0);
            entryStream.Write(imageBytes);
        }

        stream.Position = 0;
        return stream;
    }

    [Theory]
    [InlineData(100, "Corrupted font data.")]
    [InlineData(Int32.MaxValue, "Invalid font header. unitsPerEm=[0], numGlyphs=[12239]")]
    public void FontResolverShouldReportNameOfBrokenFont(int length, string expected)
    {
        // Arrange
        var font = File.ReadAllBytes(TestHelper.IpaExGothicFontPath);
        TestHelper.FindFontTable(font, "head").Slice(18, 2).Clear();

        // Act
        var ex = Assert.Throws<InvalidDataException>(() => ResolveFace([.. font.Take(length)], "Broken", null));

        // Assert
        Assert.Equal("Invalid font data. name=[Broken]", ex.Message);
        Assert.Equal(expected, ex.InnerException!.Message);
    }

    private static DirectoryInfo CreateFontDirectory()
    {
        var directory = Directory.CreateTempSubdirectory("oyster-fonts-");
        File.Copy(TestHelper.IpaExGothicFontPath, Path.Combine(directory.FullName, "ipaexg.ttf"));
        return directory;
    }

    private static TrueTypeFont ResolveFace(byte[] collection, string faceName, int? faceIndex)
    {
        var manager = new PdfFontManager(new SingleFontResolver("Requested", collection, faceName, faceIndex), FontLocator.Create(new ReportRenderOption { UseSystemFonts = false }));
        return manager.Resolve(new ReportFont { Name = "Requested" }, 11).Face;
    }

    private static int FindTable(byte[] font, string tag)
    {
        int numTables = BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(4));
        for (var i = 0; i < numTables; i++)
        {
            var record = 12 + (i * 16);
            if (Encoding.ASCII.GetString(font, record, 4) == tag)
            {
                return (int)BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(record + 8));
            }
        }

        throw new InvalidDataException(tag);
    }

    // Combines standalone sfnt fonts into a collection (each face keeps its own tables)
    private static byte[] BuildCollection(params byte[][] fonts)
    {
        var headerSize = 12 + (fonts.Length * 4);
        using var result = new MemoryStream();
        result.Write(new byte[headerSize]);
        var directoryOffsets = new List<long>();
        foreach (var font in fonts)
        {
            directoryOffsets.Add(result.Position);
            int numTables = BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(4));
            result.Write(font.AsSpan(0, 12 + (numTables * 16)));
        }

        for (var face = 0; face < fonts.Length; face++)
        {
            var font = fonts[face];
            int numTables = BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(4));
            var directorySize = 12 + (numTables * 16);
            var shift = (int)result.Position - directorySize;
            result.Write(font.AsSpan(directorySize));
            var buffer = result.GetBuffer();
            for (var table = 0; table < numTables; table++)
            {
                var record = buffer.AsSpan((int)directoryOffsets[face] + 12 + (table * 16) + 8);
                BinaryPrimitives.WriteUInt32BigEndian(record, BinaryPrimitives.ReadUInt32BigEndian(record) + (uint)shift);
            }
        }

        var output = result.ToArray();
        "ttcf"u8.CopyTo(output);
        BinaryPrimitives.WriteUInt32BigEndian(output.AsSpan(4), 0x00010000);
        BinaryPrimitives.WriteUInt32BigEndian(output.AsSpan(8), (uint)fonts.Length);
        for (var face = 0; face < fonts.Length; face++)
        {
            BinaryPrimitives.WriteUInt32BigEndian(output.AsSpan(12 + (face * 4)), (uint)directoryOffsets[face]);
        }

        return output;
    }

    private sealed class SingleFontResolver(string family, byte[] data, string? face = null, int? faceIndex = null, bool mustSimulateBold = false) : IReportFontResolver
    {
        public FontResolveInfo? ResolveTypeface(string familyName, bool bold, bool italic) =>
            String.Equals(familyName, family, StringComparison.Ordinal) ? new FontResolveInfo(face ?? family) { FaceIndex = faceIndex, MustSimulateBold = mustSimulateBold } : null;

        public ReadOnlyMemory<byte>? GetFont(string faceName) => data;
    }

    private sealed class ForwardOnlyStream(Stream inner) : Stream
    {
        public override bool CanRead => false;

        public override bool CanSeek => false;

        public override bool CanWrite => true;

        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Flush() => inner.Flush();

        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => inner.Write(buffer, offset, count);
    }
}
