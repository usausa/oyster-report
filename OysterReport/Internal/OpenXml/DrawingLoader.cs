namespace OysterReport.Internal.OpenXml;

using System.Xml.Linq;

using DocumentFormat.OpenXml.Packaging;

internal sealed class DrawingLoader(DrawingsPart drawingsPart, ReportSheet sheet, ReportMeasurementProfile measurementProfile, Dictionary<Uri, byte[]> imageBytesByPart)
{
    private const double EmuPerPoint = 12_700d;
    private const double EmuPerPixel = 9_525d;

    private static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    private static readonly XName PictureName = Xdr + "pic";
    private static readonly XName GroupName = Xdr + "grpSp";

    public static void Load(WorksheetPart worksheetPart, ReportSheet sheet, ReportMeasurementProfile measurementProfile, Dictionary<Uri, byte[]> imageBytesByPart)
    {
        if (worksheetPart.DrawingsPart is not { } drawingsPart)
        {
            return;
        }

        using var stream = drawingsPart.GetStream();
        if (XDocument.Load(stream).Root is { } root)
        {
            new DrawingLoader(drawingsPart, sheet, measurementProfile, imageBytesByPart).AddAnchors(root);
        }
    }

    //--------------------------------------------------------------------------------
    // Anchor
    //--------------------------------------------------------------------------------

    private void AddAnchors(XElement root)
    {
        foreach (var element in EnumerateContents(root))
        {
            var isPrinted = (bool?)element.Element(Xdr + "clientData")?.Attribute("fPrintsWithSheet") ?? true;
            if (isPrinted && (ReadAnchor(element) is { } anchor))
            {
                AddDrawings(element, anchor, anchor.Part);
            }
        }
    }

    private static IEnumerable<XElement> EnumerateContents(XElement parent) =>
        parent.Elements().SelectMany(static x => x.Name == Mc + "AlternateContent"
            ? (x.Element(Mc + "Choice") ?? x.Element(Mc + "Fallback"))?.Elements() ?? []
            : [x]);

    private ReportDrawing? ReadAnchor(XElement element)
    {
        var from = element.Element(Xdr + "from");
        var to = element.Element(Xdr + "to");
        var size = element.Element(Xdr + "ext");
        switch (element.Name.LocalName)
        {
            case "twoCellAnchor" when (from is not null) && (to is not null):
                return new ReportDrawing
                {
                    Placement = element.Attribute("editAs")?.Value switch
                    {
                        "oneCell" => ReportDrawingPlacement.OneCell,
                        "absolute" => ReportDrawingPlacement.Absolute,
                        _ => ReportDrawingPlacement.TwoCell
                    },
                    FromCellAddress = ReadCellAddress(from),
                    ToCellAddress = ReadCellAddress(to),
                    Offset = ReadPrintedOffset(from),
                    ToOffset = ReadPrintedOffset(to)
                };
            case "oneCellAnchor" when from is not null:
                return new ReportDrawing
                {
                    Placement = ReportDrawingPlacement.OneCell,
                    FromCellAddress = ReadCellAddress(from),
                    Offset = ReadPrintedOffset(from),
                    WidthPoint = ReadAttribute(size, "cx") / EmuPerPoint,
                    HeightPoint = ReadAttribute(size, "cy") / EmuPerPoint
                };
            case "absoluteAnchor":
                var position = element.Element(Xdr + "pos");
                return new ReportDrawing
                {
                    Placement = ReportDrawingPlacement.Absolute,
                    Offset = new ReportOffset { X = ReadAttribute(position, "x") / EmuPerPoint, Y = ReadAttribute(position, "y") / EmuPerPoint },
                    WidthPoint = ReadAttribute(size, "cx") / EmuPerPoint,
                    HeightPoint = ReadAttribute(size, "cy") / EmuPerPoint
                };
            default:
                return null;
        }
    }

    private static string ReadCellAddress(XElement marker) =>
        AddressHelper.ToAddress(((int?)marker.Element(Xdr + "row") ?? 0) + 1, ((int?)marker.Element(Xdr + "col") ?? 0) + 1);

    private ReportOffset ReadPrintedOffset(XElement marker) =>
        new()
        {
            X = PrintUnits.ToColumnOffsetPoint(ReadLength(marker, "colOff") / EmuPerPixel, measurementProfile),
            Y = PrintUnits.ToRowOffsetPoint(ReadLength(marker, "rowOff") / EmuPerPoint, measurementProfile)
        };

    private static double ReadLength(XElement marker, string name) => (long?)marker.Element(Xdr + name) ?? 0L;

    private static double ReadAttribute(XElement? element, string name) => (long?)element?.Attribute(name) ?? 0L;

    //--------------------------------------------------------------------------------
    // Drawing
    //--------------------------------------------------------------------------------

    private void AddDrawings(XElement parent, ReportDrawing anchor, ReportRect parentPart)
    {
        foreach (var element in EnumerateContents(parent))
        {
            var properties = element.Elements().FirstOrDefault(static x => x.Name.LocalName.StartsWith("nv", StringComparison.Ordinal))?
                .Elements().FirstOrDefault(static x => x.Name.LocalName == "cNvPr");
            if ((properties is null) || ((bool?)properties.Attribute("hidden") ?? false))
            {
                continue;
            }

            var part = parent.Name == GroupName ? ResolvePart(parent, element, parentPart) : parentPart;
            if (element.Name == GroupName)
            {
                AddDrawings(element, anchor, part);
                continue;
            }

            var drawing = anchor with { Name = properties.Attribute("name")?.Value ?? string.Empty, Part = part };
            if (element.Name != PictureName)
            {
                sheet.AddUnsupportedDrawing(drawing);
                continue;
            }

            var image = new ReportImage(drawing) { ImageBytes = ReadImageBytes(element) };
            if (image.ImageBytes.IsEmpty)
            {
                sheet.AddUnsupportedDrawing(image);
            }
            else
            {
                sheet.AddImage(image);
            }
        }
    }

    private static ReportRect ResolvePart(XElement group, XElement element, ReportRect groupPart)
    {
        var frame = FindTransform(group);
        var frameOffset = frame?.Element(A + "chOff");
        var frameSize = frame?.Element(A + "chExt");
        var width = ReadAttribute(frameSize, "cx");
        var height = ReadAttribute(frameSize, "cy");
        if ((FindTransform(element) is not { } transform) || (width <= 0d) || (height <= 0d))
        {
            return groupPart;
        }

        var offset = transform.Element(A + "off");
        var size = transform.Element(A + "ext");
        return new ReportRect
        {
            X = groupPart.X + ((ReadAttribute(offset, "x") - ReadAttribute(frameOffset, "x")) / width * groupPart.Width),
            Y = groupPart.Y + ((ReadAttribute(offset, "y") - ReadAttribute(frameOffset, "y")) / height * groupPart.Height),
            Width = ReadAttribute(size, "cx") / width * groupPart.Width,
            Height = ReadAttribute(size, "cy") / height * groupPart.Height
        };
    }

    private static XElement? FindTransform(XElement element) =>
        (element.Element(Xdr + "grpSpPr") ?? element.Element(Xdr + "spPr") ?? element).Elements().FirstOrDefault(static x => x.Name.LocalName == "xfrm");

    private byte[] ReadImageBytes(XElement element)
    {
        if ((element.Descendants(A + "blip").FirstOrDefault()?.Attribute(R + "embed")?.Value is not { Length: > 0 } id) ||
            !drawingsPart.TryGetPartById(id, out var part) ||
            (part is not ImagePart))
        {
            return [];
        }

        if (!imageBytesByPart.TryGetValue(part.Uri, out var bytes))
        {
            using var stream = part.GetStream();
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            bytes = buffer.ToArray();
            imageBytesByPart[part.Uri] = bytes;
        }

        return bytes;
    }
}
