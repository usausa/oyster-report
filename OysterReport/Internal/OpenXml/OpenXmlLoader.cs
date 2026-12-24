namespace OysterReport.Internal.OpenXml;

using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.IO.Packaging;
using System.Xml;

using DocumentFormat.OpenXml.Packaging;

internal static class OpenXmlLoader
{
    private const double DefaultMaxDigitWidth = 7d;

    public static ReportWorkbook Load(Stream stream, ReportRenderOption? renderOption = null)
    {
        var effectiveOptions = renderOption ?? new ReportRenderOption();
        var fileName = stream is FileStream fileStream ? Path.GetFileName(fileStream.Name) : string.Empty;
        if (stream.CanSeek)
        {
            var start = stream.Position;
            if (TryLoadReadOnlyPackage(() => Package.Open(stream, FileMode.Open, FileAccess.Read), effectiveOptions, fileName, out var workbook))
            {
                return workbook;
            }

            stream.Position = start;
        }

        using var doc = SpreadsheetDocument.Open(stream, isEditable: false);
        return Build(doc, effectiveOptions, fileName);
    }

    public static ReportWorkbook Load(string path, ReportRenderOption? renderOption = null)
    {
        var effectiveOptions = renderOption ?? new ReportRenderOption();
        var fileName = Path.GetFileName(path);
        if (TryLoadReadOnlyPackage(() => Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read), effectiveOptions, fileName, out var workbook))
        {
            return workbook;
        }

        using var doc = SpreadsheetDocument.Open(path, isEditable: false);
        return Build(doc, effectiveOptions, fileName);
    }

    private static bool TryLoadReadOnlyPackage(Func<Package> open, ReportRenderOption renderOption, string fileName, [NotNullWhen(true)] out ReportWorkbook? workbook)
    {
        try
        {
            using var package = open();
            using var doc = SpreadsheetDocument.Open(package);
            workbook = Build(doc, renderOption, fileName);
            return true;
        }
        catch (Exception ex) when (ex is IOException or UriFormatException or FormatException or XmlException or InvalidDataException or
                                   OpenXmlPackageException or InvalidOperationException or ArgumentException or NotSupportedException)
        {
            workbook = null;
            return false;
        }
    }

    private static ReportWorkbook Build(SpreadsheetDocument doc, ReportRenderOption renderOption, string fileName)
    {
        var workbookPart = doc.WorkbookPart ?? throw new InvalidOperationException("Workbook part missing.");
        var styles = StyleCatalog.Load(workbookPart, renderOption.Culture ?? CultureInfo.CurrentCulture);
        var sharedStrings = SharedStringCatalog.Load(workbookPart.SharedStringTablePart, styles);
        var measurementProfile = CreateMeasurementProfile(styles, renderOption);

        var metadata = new ReportMetadata
        {
            TemplateName = doc.PackageProperties.Title ?? "Workbook",
            FileName = fileName
        };

        var workbook = new ReportWorkbook
        {
            Metadata = metadata,
            MeasurementProfile = measurementProfile
        };

        var date1904 = workbookPart.Workbook?.WorkbookProperties?.Date1904?.Value ?? false;
        var loader = new WorksheetLoader(styles, sharedStrings, measurementProfile, date1904);

        if (workbookPart.Workbook?.Sheets is null)
        {
            return workbook;
        }

        var definedNames = DefinedNameCatalog.Load(workbookPart.Workbook);
        var sheetIndex = -1;
        var imageBytesByPart = new Dictionary<Uri, byte[]>();
        foreach (var sheetRef in workbookPart.Workbook.Sheets.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>())
        {
            sheetIndex++;
            if (sheetRef.Id?.Value is not { } relId)
            {
                continue;
            }

            if (workbookPart.GetPartById(relId) is not WorksheetPart wsPart)
            {
                continue;
            }

            var name = OpenXmlText.Decode(sheetRef.Name?.Value ?? string.Empty);
            var tables = BuildTables(wsPart, styles.ColorResolver);
            var reportSheet = loader.Load(wsPart, name, definedNames.ResolvePrintNames(sheetIndex), tables);
            reportSheet.TemplateIndex = sheetIndex;
            reportSheet.IsHidden = (sheetRef.State?.Value is { } state) && (state != DocumentFormat.OpenXml.Spreadsheet.SheetStateValues.Visible);

            DrawingLoader.Load(wsPart, reportSheet, measurementProfile, imageBytesByPart);
            workbook.AddSheet(reportSheet);
        }

        return workbook;
    }

    private static ReportMeasurementProfile CreateMeasurementProfile(StyleCatalog styles, ReportRenderOption renderOption)
    {
        if (FontMetricsHelper.Measure(styles.DefaultFontName, styles.DefaultFontSize, renderOption) is { MaxDigitWidth: > 0 } metrics)
        {
            return new ReportMeasurementProfile
            {
                MaxDigitWidth = metrics.MaxDigitWidth,
                PrintMaxDigitWidth = metrics.PrintMaxDigitWidth,
                RowHeight = metrics.RowHeight,
                PrintRowHeight = metrics.PrintRowHeight,
                Low = metrics.Low,
                LowRatio = metrics.LowRatio,
                PrintSpaceWidth = metrics.PrintSpaceWidth,
                ColumnWidthAdjustment = renderOption.ColumnWidthAdjustment
            };
        }

        var maxDigitWidth = renderOption.FallbackMaxDigitWidth > 0d ? renderOption.FallbackMaxDigitWidth : DefaultMaxDigitWidth;
        return new ReportMeasurementProfile
        {
            MaxDigitWidth = maxDigitWidth,
            PrintMaxDigitWidth = maxDigitWidth * PrintUnits.DotsPerPixel,
            ColumnWidthAdjustment = renderOption.ColumnWidthAdjustment
        };
    }

    private static List<ReportTable> BuildTables(WorksheetPart wsPart, ColorResolver colorResolver)
    {
        var result = new List<ReportTable>();
        foreach (var table in TableLoader.Load(wsPart))
        {
            var stripeHex = table.ShowRowStripes && !String.IsNullOrEmpty(table.ThemeName)
                ? ResolveStripeHex(table.ThemeName, colorResolver)
                : string.Empty;

            result.Add(new ReportTable
            {
                Range = table.Range,
                ShowRowStripes = table.ShowRowStripes,
                ShowHeader = table.ShowHeader,
                ShowTotals = table.ShowTotals,
                StripeColorHex = stripeHex
            });
        }

        return result;
    }

    private static readonly Dictionary<string, (int ThemeIndex, double Tint)> StripeBandByStyleName =
        new(StringComparer.OrdinalIgnoreCase)
        {
            ["TableStyleLight2"] = (4, 0.8),
            ["TableStyleLight3"] = (5, 0.8),
            ["TableStyleLight4"] = (6, 0.8),
            ["TableStyleLight5"] = (7, 0.8),
            ["TableStyleLight6"] = (8, 0.8),
            ["TableStyleLight7"] = (9, 0.8),
            ["TableStyleLight9"] = (4, 0.8),
            ["TableStyleLight10"] = (5, 0.8),
            ["TableStyleLight11"] = (6, 0.8),
            ["TableStyleLight12"] = (7, 0.8),
            ["TableStyleLight13"] = (8, 0.8),
            ["TableStyleLight14"] = (9, 0.8),
            ["TableStyleLight16"] = (4, 0.8),
            ["TableStyleLight17"] = (5, 0.8),
            ["TableStyleLight18"] = (6, 0.8),
            ["TableStyleLight19"] = (7, 0.8),
            ["TableStyleLight20"] = (8, 0.8),
            ["TableStyleLight21"] = (9, 0.8),
            ["TableStyleMedium2"] = (4, 0.2),
            ["TableStyleMedium3"] = (5, 0.2),
            ["TableStyleMedium4"] = (6, 0.2),
            ["TableStyleMedium5"] = (7, 0.2),
            ["TableStyleMedium6"] = (8, 0.2),
            ["TableStyleMedium7"] = (9, 0.2),
            ["TableStyleMedium9"] = (4, 0.2),
            ["TableStyleMedium10"] = (5, 0.2),
            ["TableStyleMedium11"] = (6, 0.2),
            ["TableStyleMedium12"] = (7, 0.2),
            ["TableStyleMedium13"] = (8, 0.2),
            ["TableStyleMedium14"] = (9, 0.2),
            ["TableStyleMedium16"] = (4, 0.2),
            ["TableStyleMedium17"] = (5, 0.2),
            ["TableStyleMedium18"] = (6, 0.2),
            ["TableStyleMedium19"] = (7, 0.2),
            ["TableStyleMedium20"] = (8, 0.2),
            ["TableStyleMedium21"] = (9, 0.2),
            ["TableStyleMedium23"] = (4, 0.2),
            ["TableStyleMedium24"] = (5, 0.2),
            ["TableStyleMedium25"] = (6, 0.2),
            ["TableStyleMedium26"] = (7, 0.2),
            ["TableStyleMedium27"] = (8, 0.2),
            ["TableStyleMedium28"] = (9, 0.2)
        };

    private static string ResolveStripeHex(string themeName, ColorResolver colorResolver)
    {
        if (!StripeBandByStyleName.TryGetValue(themeName, out var band) ||
            !colorResolver.TryGetThemeColor(band.ThemeIndex, out var baseColor))
        {
            return string.Empty;
        }

        return ColorHelper.ToHex(ColorHelper.ApplyTint(baseColor, band.Tint));
    }
}
