namespace OysterReport.Tests.Helpers;

using System.Buffers.Binary;
using System.Text.RegularExpressions;

using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.DocumentLayoutAnalysis.WordExtractor;
using UglyToad.PdfPig.Graphics.Operations.ClippingPaths;
using UglyToad.PdfPig.Graphics.Operations.PathConstruction;
using UglyToad.PdfPig.Graphics.Operations.SpecialGraphicsState;

internal static partial class TestHelper
{
    private const double PointsPerDot = 0.12d;
    private const double MarginDots = 300d;

    private static readonly string TestOutputDirectory =
        Path.Combine(AppContext.BaseDirectory, "TestOutput");

    public static string VariableFontPath =>
        Path.Combine(AppContext.BaseDirectory, "Assets", "OysterTestVariableFont.ttf");

    public static string IpaExGothicFontPath =>
        Path.Combine(AppContext.BaseDirectory, "ipaexg.ttf");

    public static Span<byte> FindFontTable(byte[] font, string tag)
    {
        var record = font.AsSpan(12 + font.AsSpan(12).IndexOf(Encoding.ASCII.GetBytes(tag)));
        return font.AsSpan((int)BinaryPrimitives.ReadUInt32BigEndian(record[8..]), (int)BinaryPrimitives.ReadUInt32BigEndian(record[12..]));
    }

    public static byte[] AddFontTables(byte[] font, params (string Tag, byte[] Data)[] tables)
    {
        int count = BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(4));
        var directorySize = 12 + (count * 16);
        var shift = tables.Length * 16;
        var result = new List<byte>([.. font.AsSpan(0, directorySize), .. new byte[shift], .. font.AsSpan(directorySize)]);
        var offsets = tables.Select(x =>
        {
            var offset = result.Count;
            result.AddRange(x.Data);
            return offset;
        }).ToList();

        var bytes = result.ToArray();
        BinaryPrimitives.WriteUInt16BigEndian(bytes.AsSpan(4), (ushort)(count + tables.Length));
        for (var i = 0; i < count; i++)
        {
            var offset = bytes.AsSpan(12 + (i * 16) + 8);
            BinaryPrimitives.WriteUInt32BigEndian(offset, BinaryPrimitives.ReadUInt32BigEndian(offset) + (uint)shift);
        }

        for (var i = 0; i < tables.Length; i++)
        {
            var record = bytes.AsSpan(directorySize + (i * 16));
            Encoding.ASCII.GetBytes(tables[i].Tag, record);
            BinaryPrimitives.WriteUInt32BigEndian(record[8..], (uint)offsets[i]);
            BinaryPrimitives.WriteUInt32BigEndian(record[12..], (uint)tables[i].Data.Length);
        }

        return bytes;
    }

    public static byte[] GeneratePdfAndSave(string testName, TemplateWorkbook workbook, IReportFontResolver? fontResolver = null)
    {
        var engine = new OysterReportEngine { FontResolver = fontResolver };
        using var ms = new MemoryStream();
        engine.GeneratePdf(workbook, ms);
        var bytes = ms.ToArray();
        SavePdf(testName, bytes);
        return bytes;
    }

    public static byte[] GeneratePdfAndSave(string testName, MemoryStream workbookStream, IReportFontResolver? fontResolver = null)
    {
        workbookStream.Position = 0;
        using var workbook = new TemplateWorkbook(workbookStream);
        return GeneratePdfAndSave(testName, workbook, fontResolver);
    }

    public static byte[] GenerateSheetPdfAndSave(string testName, TemplateSheet sheet, IReportFontResolver? fontResolver = null)
    {
        var engine = new OysterReportEngine { FontResolver = fontResolver };
        using var ms = new MemoryStream();
        engine.GeneratePdf(sheet, ms);
        var bytes = ms.ToArray();
        SavePdf(testName, bytes);
        return bytes;
    }

    public static (IReadOnlyList<PdfCellRenderInfo> Cells, IReadOnlyList<PdfImageRenderInfo> Images) ComposePage(ReportSheet sheet, PdfRenderSheetPlan sheetPlan) =>
        ComposePage(sheet, sheetPlan, 0, static (cells, images) => (cells, images));

    public static T ComposePage<T>(ReportSheet sheet, PdfRenderSheetPlan sheetPlan, int pageIndex, Func<IReadOnlyList<PdfCellRenderInfo>, IReadOnlyList<PdfImageRenderInfo>, T> selector)
    {
        var layout = sheetPlan.Layout!;
        using var composer = new PdfPageComposer(sheet, layout, layout.TextStyles!, new ReportRenderOption());
        using var cells = new PooledList<PdfCellRenderInfo>();
        var images = new List<PdfImageRenderInfo>();
        composer.Compose(sheetPlan.Pages[pageIndex].Page, cells, images);
        return selector(cells.Items.ToArray(), images);
    }

    public static void SavePdf(string testName, byte[] pdfBytes)
    {
        Directory.CreateDirectory(TestOutputDirectory);
        var safeName = MakeSafeFileName(testName);
        var path = Path.Combine(TestOutputDirectory, safeName + ".pdf");
        File.WriteAllBytes(path, pdfBytes);
    }

    public static string ExtractAllText(byte[] pdfBytes)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        var parts = new List<string>();
        for (var i = 1; i <= doc.NumberOfPages; i++)
        {
            var page = doc.GetPage(i);
            var words = page.GetWords(NearestNeighbourWordExtractor.Instance);
            parts.AddRange(words.Select(static w => w.Text));
        }

        return String.Join(" ", parts);
    }

    // Letters of one page in drawing order (spaces included)
    public static string GetPageText(byte[] pdfBytes, int pageNumber)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        return doc.GetPage(pageNumber).Text;
    }

    // Rows and columns of every page (e.g. "1-2,9-14/1-4 15-20/1-4"), for sheets whose cells hold their R1C1 address
    public static string GetPageCells(byte[] pdfBytes)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        return String.Join(' ', doc.GetPages().Select(static x =>
        {
            var addresses = CellAddress.Matches(x.Text);
            return FormatCells(addresses.Select(static x => (GetNumber(x, 1), GetNumber(x, 2))));
        }));
    }

    [GeneratedRegex("R([0-9]+)C([0-9]+)")]
    private static partial Regex CellAddress { get; }

    private static int GetNumber(Match address, int group) => Int32.Parse(address.Groups[group].Value, CultureInfo.InvariantCulture);

    // Rows and columns of the cells filled in the color on every page, counted from the first cell of the page
    public static string GetFilledCells(byte[] pdfBytes, (double R, double G, double B) color, double width, double height) =>
        String.Join(' ', Enumerable.Range(1, GetPageCount(pdfBytes)).Select(page => FormatCells(GetFilledRects(pdfBytes, page, color)
            .Select(x => ((int)Math.Round((x.Y - (MarginDots * PointsPerDot)) / height) + 1, (int)Math.Round((x.X - (MarginDots * PointsPerDot)) / width) + 1)))));

    private static string FormatCells(IEnumerable<(int Row, int Column)> cells)
    {
        var list = cells.ToList();
        return list.Count == 0 ? "-" : $"{FormatNumbers(list.Select(static x => x.Row))}/{FormatNumbers(list.Select(static x => x.Column))}";
    }

    private static string FormatNumbers(IEnumerable<int> numbers)
    {
        var ranges = new List<(int First, int Last)>();
        foreach (var number in numbers.Distinct().Order())
        {
            if ((ranges.Count > 0) && (ranges[^1].Last == number - 1))
            {
                ranges[^1] = (ranges[^1].First, number);
            }
            else
            {
                ranges.Add((number, number));
            }
        }

        return String.Join(',', ranges.Select(static x => x.First == x.Last ? $"{x.First}" : $"{x.First}-{x.Last}"));
    }

    public static int GetPageCount(byte[] pdfBytes)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        return doc.NumberOfPages;
    }

    public static IReadOnlyList<Letter> GetLetters(byte[] pdfBytes, int pageNumber)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        return doc.GetPage(pageNumber).Letters;
    }

    // Letters in drawing order, joined while they touch, in dots (1/600 inch) from margins of half an inch (e.g. "あい@16,47 う@16,159").
    // An arrow shows the direction of rotated letters
    public static string GetTextPositions(byte[] pdfBytes, int pageNumber = 1)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        var page = doc.GetPage(pageNumber);
        var runs = new List<(string Text, PdfPoint Start, PdfPoint End)>();
        foreach (var letter in page.Letters)
        {
            if ((runs.Count > 0) && IsNear(runs[^1].End, letter.StartBaseLine))
            {
                runs[^1] = (runs[^1].Text + letter.Value, runs[^1].Start, letter.EndBaseLine);
            }
            else
            {
                runs.Add((letter.Value, letter.StartBaseLine, letter.EndBaseLine));
            }
        }

        return String.Join(' ', runs.Select(x => $"{x.Text}{GetArrow(x.Start, x.End)}@{FormatPosition(page, x.Start)}"));
    }

    // Each letter in the same dots, even if the letters touch
    public static string GetLetterPositions(byte[] pdfBytes, int pageNumber = 1)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        var page = doc.GetPage(pageNumber);
        return String.Join(' ', page.Letters.Select(x => $"{x.Value}@{FormatPosition(page, x.StartBaseLine)}"));
    }

    private static bool IsNear(PdfPoint x, PdfPoint y) =>
        (Math.Abs(x.X - y.X) < PointsPerDot) && (Math.Abs(x.Y - y.Y) < PointsPerDot);

    private static string GetArrow(PdfPoint start, PdfPoint end) => (end.Y - start.Y) switch
    {
        > PointsPerDot => "↑",
        < -PointsPerDot => "↓",
        _ => string.Empty
    };

    private static string FormatPosition(Page page, PdfPoint point) =>
        $"{FormatDots(point.X)},{FormatDots(page.Height - point.Y)}";

    private static string FormatDots(double points) =>
        (Math.Round(points / PointsPerDot, 1) - MarginDots).ToString("0.#", CultureInfo.InvariantCulture);

    // Left, top, width, and height of the filled subpaths in the color, in the same dots (e.g. "16,53,276,8")
    public static string GetRectPositions(byte[] pdfBytes, (double R, double G, double B) color, int pageNumber = 1) =>
        String.Join(' ', GetFilledRects(pdfBytes, pageNumber, color).Select(FormatRect));

    // Left, top, width, and height of the clipping rectangles in the same dots
    public static string GetClipPositions(byte[] pdfBytes, int pageNumber = 1) =>
        String.Join(' ', GetClipRects(pdfBytes, pageNumber).Select(FormatRect));

    // Ends, width, and pattern of the stroked lines in the same dots (e.g. "0,755→920,755 8 [24 8]12"), for a page whose content is not compressed
    public static string GetStrokePositions(byte[] pdfBytes)
    {
        var height = GetPageSize(pdfBytes, 1).Height;
        return String.Join(' ', Stroke.Matches(Encoding.Latin1.GetString(pdfBytes)).Select(x =>
        {
            var pattern = String.Join(' ', x.Groups[2].Value.Split(' ').Select(static x => FormatLength(ParsePoints(x))));
            return $"{FormatPoint(x, 4)}→{FormatPoint(x, 6)} {FormatLength(ParsePoints(x.Groups[1].Value))} [{pattern}]{FormatLength(ParsePoints(x.Groups[3].Value))}";
        }));

        string FormatPoint(Match match, int group) =>
            $"{FormatDots(ParsePoints(match.Groups[group].Value))},{FormatDots(height - ParsePoints(match.Groups[group + 1].Value))}";
    }

    [GeneratedRegex(@"([\d.]+) w 0 J 0 j \[([\d. ]+)\]([\d.]+) d ([\d.]+) ([\d.]+) m ([\d.]+) ([\d.]+) l S")]
    private static partial Regex Stroke { get; }

    private static double ParsePoints(string value) => Double.Parse(value, CultureInfo.InvariantCulture);

    private static string FormatLength(double points) => FormatDots(points + (MarginDots * PointsPerDot));

    private static string FormatRect(ReportRect rect) =>
        $"{FormatDots(rect.X)},{FormatDots(rect.Y)},{FormatDots(rect.Width + (MarginDots * PointsPerDot))},{FormatDots(rect.Height + (MarginDots * PointsPerDot))}";

    // One entry per filled subpath (cell backgrounds and solid borders are drawn as rectangles)
    public static IReadOnlyList<(double R, double G, double B)> GetFillColors(byte[] pdfBytes, int pageNumber)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        return doc.GetPage(pageNumber).Paths
            .Where(static x => x.IsFilled)
            .SelectMany(static x => Enumerable.Repeat(x.FillColor!.ToRGBValues(), x.Count))
            .ToList();
    }

    // Bounds of filled subpaths in the color, in report coordinates (origin at the top left)
    public static IReadOnlyList<ReportRect> GetFilledRects(byte[] pdfBytes, int pageNumber, (double R, double G, double B) color)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        var page = doc.GetPage(pageNumber);
        return page.Paths
            .Where(x => x.IsFilled && (x.FillColor!.ToRGBValues() == color))
            .SelectMany(static x => x.Select(static s => s.GetBoundingRectangle()!.Value))
            .Select(x => new ReportRect { X = x.Left, Y = page.Height - x.Top, Width = x.Width, Height = x.Height })
            .ToList();
    }

    // The writer sets a graphics state only to draw with an alpha below 1
    public static bool HasTransparency(byte[] pdfBytes, int pageNumber)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        return doc.GetPage(pageNumber).Operations.OfType<SetGraphicsStateParametersFromDictionary>().Any();
    }

    public static (double Width, double Height) GetPageSize(byte[] pdfBytes, int pageNumber)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        var page = doc.GetPage(pageNumber);
        return (page.Width, page.Height);
    }

    public static int GetImageCount(byte[] pdfBytes, int pageNumber)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        return doc.GetPage(pageNumber).GetImages().Count();
    }

    // PDF coordinates (origin at the bottom left)
    public static IReadOnlyList<PdfRectangle> GetImageBounds(byte[] pdfBytes, int pageNumber)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        return doc.GetPage(pageNumber).GetImages().Select(static x => x.BoundingBox).ToList();
    }

    // Left, top, width, and height of the images in the same dots
    public static string GetImagePositions(byte[] pdfBytes, int pageNumber = 1)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        var page = doc.GetPage(pageNumber);
        return String.Join(' ', page.GetImages().Select(x => FormatRect(new ReportRect { X = x.BoundingBox.Left, Y = page.Height - x.BoundingBox.Top, Width = x.BoundingBox.Width, Height = x.BoundingBox.Height })));
    }

    // In report coordinates (origin at the top left), for pages that are not scaled
    public static IReadOnlyList<ReportRect> GetClipRects(byte[] pdfBytes, int pageNumber)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        var page = doc.GetPage(pageNumber);
        return page.Operations
            .Zip(page.Operations.Skip(1), static (x, y) => y is ModifyClippingByNonZeroWindingIntersect ? x : null)
            .OfType<AppendRectangle>()
            .Select(x => new ReportRect { X = x.LowerLeftX, Y = page.Height - x.LowerLeftY - x.Height, Width = x.Width, Height = x.Height })
            .ToList();
    }

    public static IReadOnlyList<string> GetOperators(byte[] pdfBytes, int pageNumber)
    {
        using var doc = PdfDocument.Open(pdfBytes);
        return doc.GetPage(pageNumber).Operations.Select(static x => x.Operator).ToList();
    }

    public static bool IsValidPdf(byte[] pdfBytes)
    {
        if (pdfBytes.Length < 4)
        {
            return false;
        }

        // %PDF
        return (pdfBytes[0] == 0x25) && (pdfBytes[1] == 0x50) && (pdfBytes[2] == 0x44) && (pdfBytes[3] == 0x46);
    }

    private static string MakeSafeFileName(string name)
    {
        var invalid = Path.GetInvalidFileNameChars();
        return new string(name.Select(c => Array.IndexOf(invalid, c) >= 0 ? '_' : c).ToArray());
    }
}
