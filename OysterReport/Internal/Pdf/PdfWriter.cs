namespace OysterReport.Internal.Pdf;

using System.Buffers;
using System.Buffers.Binary;
using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Numerics;
using System.Runtime.CompilerServices;
using System.Text;

internal sealed class PdfDocumentWriter
{
    private readonly Stream output;
    private readonly bool compress;
    private readonly CompressionLevel compressionLevel;
    private long position;

    // Two 64-bit lanes over the written bytes; the file ID only needs to be stable and unlikely to collide
    private ulong hashLow = 0xCBF29CE484222325UL;
    private ulong hashHigh = 0x84222325CBF29CE4UL;
    private readonly List<long> offsets = [0];
    private readonly List<int> pageIds = [];
    private readonly List<PdfEmbeddedFont> fonts = [];
    private readonly Dictionary<TrueTypeFont, PdfEmbeddedFont> fontsByFace = [];
    private readonly Dictionary<byte, int> alphaStates = [];
    private readonly int pagesId;

    public PdfDocumentWriter(Stream output, bool compress, CompressionLevel compressionLevel = CompressionLevel.Optimal)
    {
        this.output = output;
        this.compress = compress;
        this.compressionLevel = compressionLevel;
        Write("%PDF-1.7\n%\u00E2\u00E3\u00CF\u00D3\n");
        pagesId = Reserve();
    }

    public string? Title { get; set; }

    public DateTimeOffset? CreationDate { get; set; }

    public IReadOnlyList<PdfEmbeddedFont> Fonts => fonts;

    public int Reserve()
    {
        offsets.Add(-1);
        return offsets.Count - 1;
    }

    public void WriteObject(int id, string body)
    {
        offsets[id] = position;
        using var header = new PdfByteBuffer(body.Length + 32);
        header.WriteInteger(id);
        header.Write(" 0 obj\n"u8);
        header.WriteLatin1(body);
        header.Write("\nendobj\n"u8);
        WriteBytes(header.WrittenSpan);
    }

    public void WriteStream(int id, string dictionary, ReadOnlySpan<byte> data, bool alreadyEncoded = false)
    {
        if (compress && !alreadyEncoded)
        {
            using var compressed = new PdfByteBuffer(Math.Max(256, data.Length / 2));
            DeflateTo(data, compressed);
            WriteStreamCore(id, "/Filter /FlateDecode ", dictionary, compressed.WrittenSpan);
            return;
        }

        WriteStreamCore(id, string.Empty, dictionary, data);
    }

    public void WriteDeflatedStream(int id, string dictionary, ReadOnlySpan<byte> data)
    {
        using var compressed = new PdfByteBuffer(Math.Max(256, data.Length / 2));
        DeflateTo(data, compressed);
        WriteStreamCore(id, string.Empty, dictionary, compressed.WrittenSpan);
    }

    private void WriteStreamCore(int id, string filter, string dictionary, ReadOnlySpan<byte> data)
    {
        offsets[id] = position;
        using var header = new PdfByteBuffer(filter.Length + dictionary.Length + 64);
        header.WriteInteger(id);
        header.Write(" 0 obj\n<< "u8);
        header.WriteLatin1(filter);
        header.WriteLatin1(dictionary);
        header.Write(" /Length "u8);
        header.WriteInteger(data.Length);
        header.Write(" >>\nstream\n"u8);
        WriteBytes(header.WrittenSpan);
        WriteBytes(data);
        WriteBytes("\nendstream\nendobj\n"u8);
    }

    private void DeflateTo(ReadOnlySpan<byte> data, PdfByteBuffer destination)
    {
        using var stream = new PdfByteBufferStream(destination);
        using var z = new ZLibStream(stream, compressionLevel, leaveOpen: true);
        z.Write(data);
    }

    internal PdfEmbeddedFont GetFont(TrueTypeFont face)
    {
        if (!fontsByFace.TryGetValue(face, out var font))
        {
            font = new PdfEmbeddedFont(face, string.Create(CultureInfo.InvariantCulture, $"F{fonts.Count + 1}"), this);
            fonts.Add(font);
            fontsByFace[face] = font;
        }

        return font;
    }

    internal int GetAlphaState(byte alpha)
    {
        if (!alphaStates.TryGetValue(alpha, out var id))
        {
            id = Reserve();
            var a = (alpha / 255d).ToString("0.###", CultureInfo.InvariantCulture);
            WriteObject(id, $"<< /Type /ExtGState /ca {a} /CA {a} >>");
            alphaStates[alpha] = id;
        }

        return id;
    }

    public PdfPageCanvas BeginPage(double width, double height) => new(this, width, height);

    internal void EndPage(PdfPageCanvas page)
    {
        page.CloseFill();
        var contentId = Reserve();
        WriteStream(contentId, string.Empty, page.Content.WrittenSpan);
        page.Content.Dispose();
        var fontRes = string.Join(' ', page.UsedFonts.Select(static f => string.Create(CultureInfo.InvariantCulture, $"/{f.Name} {f.Id} 0 R")));
        var xobjRes = string.Join(' ', page.UsedImages.Select(static i => string.Create(CultureInfo.InvariantCulture, $"/Im{i} {i} 0 R")));
        var gsRes = string.Join(' ', page.UsedStates.Select(static i => string.Create(CultureInfo.InvariantCulture, $"/GS{i} {i} 0 R")));
        var pageId = Reserve();
        WriteObject(pageId, string.Create(CultureInfo.InvariantCulture,
            $"<< /Type /Page /Parent {pagesId} 0 R /MediaBox [0 0 {page.Width:0.####} {page.Height:0.####}] /Contents {contentId} 0 R " +
            $"/Resources << /ProcSet [/PDF /Text /ImageB /ImageC /ImageI] /Font << {fontRes} >> /XObject << {xobjRes} >> /ExtGState << {gsRes} >> >> >>"));
        pageIds.Add(pageId);
    }

    public void Close()
    {
        // Fonts that were resolved but never drawn are not embedded
        foreach (var f in fonts.Where(static x => x.IsUsed))
        {
            f.Embed(this);
        }

        WriteObject(pagesId, string.Create(CultureInfo.InvariantCulture,
            $"<< /Type /Pages /Count {pageIds.Count} /Kids [{string.Join(' ', pageIds.Select(static p => string.Create(CultureInfo.InvariantCulture, $"{p} 0 R")))}] >>"));
        var catalogId = Reserve();
        WriteObject(catalogId, string.Create(CultureInfo.InvariantCulture, $"<< /Type /Catalog /Pages {pagesId} 0 R >>"));
        var infoId = Reserve();
        var title = Title is null ? string.Empty : " /Title " + TextString(Title);
        var created = CreationDate is { } date ? " /CreationDate " + DateString(date) : string.Empty;
        WriteObject(infoId, $"<< /Producer {TextString("OysterReport")}{title}{created} >>");

        // File identifier derived from the content written so far (same input => same ID)
        Span<byte> digest = stackalloc byte[16];
        BinaryPrimitives.WriteUInt64BigEndian(digest, hashHigh);
        BinaryPrimitives.WriteUInt64BigEndian(digest[8..], hashLow);
        var id = Convert.ToHexString(digest);
        var xref = position;
        using var trailer = new PdfByteBuffer((offsets.Count * 20) + 256);
        trailer.Write("xref\n0 "u8);
        trailer.WriteInteger(offsets.Count);
        trailer.Write("\n0000000000 65535 f \n"u8);
        for (var i = 1; i < offsets.Count; i++)
        {
            offsets[i].TryFormat(trailer.GetSpan(20), out var written, "D10", CultureInfo.InvariantCulture);
            trailer.Advance(written);
            trailer.Write(" 00000 n \n"u8);
        }

        trailer.WriteLatin1(string.Create(CultureInfo.InvariantCulture, $"trailer\n<< /Size {offsets.Count} /Root {catalogId} 0 R /Info {infoId} 0 R /ID [<{id}> <{id}>] >>\nstartxref\n{xref}\n%%EOF\n"));
        WriteBytes(trailer.WrittenSpan);
    }

    internal static string TextString(string s) =>
        "<FEFF" + Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes(s)) + ">";

    internal static string DateString(DateTimeOffset value)
    {
        var offset = value.Offset.Duration();
        var sign = value.Offset < TimeSpan.Zero ? '-' : '+';
        return string.Create(CultureInfo.InvariantCulture, $"(D:{value:yyyyMMddHHmmss}{sign}{offset.Hours:00}'{offset.Minutes:00}')");
    }

    private void Write(string s)
    {
        using var bytes = new PdfByteBuffer(s.Length);
        bytes.WriteLatin1(s);
        WriteBytes(bytes.WrittenSpan);
    }

    private void WriteBytes(ReadOnlySpan<byte> bytes)
    {
        output.Write(bytes);
        position += bytes.Length;

        var (low, high) = (hashLow, hashHigh);
        while (!bytes.IsEmpty)
        {
            var length = bytes.Length >= sizeof(ulong) ? sizeof(ulong) : 1;
            var value = length == 1 ? bytes[0] : BinaryPrimitives.ReadUInt64LittleEndian(bytes);
            low = BitOperations.RotateLeft(low ^ value, 29) * 0x9E3779B97F4A7C15UL;
            high = BitOperations.RotateLeft(high ^ value, 47) * 0xC2B2AE3D27D4EB4FUL;
            bytes = bytes[length..];
        }

        (hashLow, hashHigh) = (low, high);
    }
}

internal sealed class PdfPageCanvas
{
    private const double PositionScale = 10000d;

    private static readonly byte[][] ColorComponents = CreateColorComponents();

    private readonly PdfDocumentWriter document;

    private bool isFillOpen;
    private PdfColor fillColor;

    private ReportRect? textClip;
    private bool isTextClipOpen;

    private bool isTextOpen;
    private TextState textState;
    private TextState outerTextState;
    private TextDirection textDirection;
    private double textLeft;
    private double textBottom;

    public PdfPageCanvas(PdfDocumentWriter document, double width, double height)
    {
        this.document = document;
        Width = width;
        Height = height;
    }

    public double Width { get; }

    public double Height { get; }

    public PdfByteBuffer Content { get; } = new(16 * 1024);

    public HashSet<PdfEmbeddedFont> UsedFonts { get; } = [];

    public HashSet<int> UsedImages { get; } = [];

    public HashSet<int> UsedStates { get; } = [];

    private static byte[][] CreateColorComponents()
    {
        var result = new byte[256][];
        for (var i = 0; i < result.Length; i++)
        {
            result[i] = Encoding.ASCII.GetBytes((i / 255d).ToString("0.####", CultureInfo.InvariantCulture));
        }

        return result;
    }

    private static void Op(PdfByteBuffer content, [InterpolatedStringHandlerArgument(nameof(content))] ref PdfOperatorHandler handler) => handler.EndOperator(content);

    public void Save()
    {
        CloseFill();
        Content.Write("q\n"u8);
    }

    public void Restore()
    {
        CloseFill();
        Content.Write("Q\n"u8);
    }

    public void Scale(double scale)
    {
        CloseFill();
        Op(Content, $"{scale} 0 0 {scale} 0 {Height * (1d - scale)} cm");
    }

    public void Slant(bool isHorizontal, double x, double y)
    {
        CloseFill();
        if (isHorizontal)
        {
            Op(Content, $"1 0 1 1 {-Y(y)} 0 cm");
        }
        else
        {
            Op(Content, $"1 1 0 1 0 {-x} cm");
        }
    }

    private double Y(double y) => Height - y;

    public void ClipRect(double x, double y, double w, double h)
    {
        CloseFill();
        Op(Content, $"{x} {Y(y + h)} {w} {h} re W n");
    }

    public void BeginTextClip(ReportRect bounds) => textClip = bounds;

    public void EndTextClip()
    {
        CloseTextClip();
        textClip = null;
    }

    private void OpenTextClip()
    {
        if (isTextClipOpen || (textClip is not { } bounds))
        {
            return;
        }

        CloseText();
        Op(Content, $"q {bounds.X} {Y(bounds.Y + bounds.Height)} {bounds.Width} {bounds.Height} re W n");
        isTextClipOpen = true;
        outerTextState = textState;
    }

    private void CloseTextClip()
    {
        if (isTextClipOpen)
        {
            CloseText();
            Content.Write("Q\n"u8);
            isTextClipOpen = false;
            textState = outerTextState;
        }
    }

    private void OpenFill(PdfColor color)
    {
        if (isFillOpen && (color == fillColor))
        {
            return;
        }

        CloseFill();
        Content.Write("q\n"u8);
        SetFill(color);
        isFillOpen = true;
        fillColor = color;
        textState.Size = Double.NaN;
        textState.Spacing = 0d;
    }

    public void CloseFill()
    {
        CloseTextClip();
        CloseText();
        if (isFillOpen)
        {
            Content.Write("Q\n"u8);
            isFillOpen = false;
        }
    }

    private void SetFill(PdfColor c)
    {
        WriteColor(c);
        Content.Write(" rg\n"u8);
        SetAlpha(c.A);
    }

    private void SetStroke(PdfColor c)
    {
        WriteColor(c);
        Content.Write(" RG\n"u8);
        SetAlpha(c.A);
    }

    private void WriteColor(PdfColor c)
    {
        Content.Write(ColorComponents[c.R]);
        Content.Write((byte)' ');
        Content.Write(ColorComponents[c.G]);
        Content.Write((byte)' ');
        Content.Write(ColorComponents[c.B]);
    }

    private void SetAlpha(byte alpha)
    {
        if (alpha == 255)
        {
            return;
        }

        var id = document.GetAlphaState(alpha);
        UsedStates.Add(id);
        Op(Content, $"/GS{id} gs");
    }

    public void FillRects(PdfColor color, ReadOnlySpan<ReportRect> rects)
    {
        Save();
        SetFill(color);
        foreach (ref readonly var r in rects)
        {
            Op(Content, $"{r.X} {Y(r.Y + r.Height)} {r.Width} {r.Height} re");
        }

        Content.Write("f\n"u8);
        Restore();
    }

    public void FillRect(PdfColor color, double x, double y, double w, double h)
    {
        CloseText();
        OpenFill(color);
        OpenTextClip();
        Op(Content, $"{x} {Y(y + h)} {w} {h} re f");
    }

    public void StrokeLine(PdfColor color, double width, ReadOnlySpan<double> dash, double phase, double x1, double y1, double x2, double y2)
    {
        Save();
        SetStroke(color);
        Content.WriteNumber(width);
        Content.Write(" w 0 J 0 j ["u8);
        for (var i = 0; i < dash.Length; i++)
        {
            if (i > 0)
            {
                Content.Write((byte)' ');
            }

            Content.WriteNumber(dash[i] * width);
        }

        Op(Content, $"]{phase} d {x1} {Y(y1)} m {x2} {Y(y2)} l S");
        Restore();
    }

    public void DrawImage(int imageId, double x, double y, double w, double h)
    {
        CloseFill();
        UsedImages.Add(imageId);
        Op(Content, $"q {w} 0 0 {h} {x} {Y(y + h)} cm /Im{imageId} Do Q");
    }

    // skew: 0 for upright, sin(20deg) for PDFsharp-compatible italic simulation
    public void ShowText(in PdfTextStyle style, double x, double baseline, ReadOnlySpan<char> text, bool isContinued = false)
    {
        OpenFill(style.Color);
        if ((textClip is not null) && !isTextClipOpen)
        {
            CloseText();
            SetTextState(style, text.Length);
            OpenTextClip();
        }

        Content.Write(isTextOpen ? "\n"u8 : "BT "u8);
        isTextOpen = true;
        var font = SetTextState(style, text.Length);
        var y = Y(baseline);
        var left = Math.Round(x * PositionScale);
        var bottom = Math.Round(y * PositionScale);
        if (isContinued && IsSameLine(style, left, bottom))
        {
            Content.WriteNumber((left - textLeft) / style.WidthScale / PositionScale);
            Content.Write((byte)' ');
            Content.WriteNumber((bottom - textBottom) / PositionScale);
            Content.Write(" Td <"u8);
        }
        else
        {
            WriteTextMatrix(style, x, y);
        }

        textDirection = style.Direction;
        textLeft = left;
        textBottom = bottom;
        font.EncodeTo(text, style.Direction == TextDirection.Stacked, Content);
        Content.Write("> Tj"u8);
    }

    private bool IsSameLine(in PdfTextStyle style, double left, double bottom) =>
        (style.Direction == textDirection) && style.Direction switch
        {
            TextDirection.Horizontal => bottom.Equals(textBottom),
            TextDirection.Stacked => left.Equals(textLeft) && style.Skew.Equals(0d),
            _ => false
        };

    private void WriteTextMatrix(in PdfTextStyle style, double x, double y)
    {
        switch (style.Direction)
        {
            case TextDirection.Up:
                Content.Write("0 "u8);
                Content.WriteNumber(style.WidthScale);
                Content.Write(" -1 "u8);
                Content.WriteNumber(style.Skew);
                Content.Write((byte)' ');
                break;
            case TextDirection.Down:
                Content.Write("0 "u8);
                Content.WriteNumber(-style.WidthScale);
                Content.Write(" 1 "u8);
                Content.WriteNumber(-style.Skew);
                Content.Write((byte)' ');
                break;
            default:
                Content.WriteNumber(style.WidthScale);
                Content.Write(" 0 "u8);
                Content.WriteNumber(style.Skew);
                Content.Write(" 1 "u8);
                break;
        }

        Content.WriteNumber(x);
        Content.Write((byte)' ');
        Content.WriteNumber(y);
        Content.Write(" Tm <"u8);
    }

    private PdfEmbeddedFont SetTextState(in PdfTextStyle style, int length)
    {
        if ((textState.Font is not { } font) || !ReferenceEquals(font.Font, style.Face))
        {
            font = document.GetFont(style.Face);
            UsedFonts.Add(font);
            _ = font.Id;
            textState.Font = font;
            textState.Size = Double.NaN;
        }

        if (!style.Size.Equals(textState.Size))
        {
            Content.Write((byte)'/');
            Content.WriteAscii(font.Name);
            Content.Write((byte)' ');
            Content.WriteNumber(style.Size);
            Content.Write(" Tf "u8);
            textState.Size = style.Size;
        }

        if ((length > 1) && !style.CharacterSpacing.Equals(textState.Spacing))
        {
            Content.WriteNumber(style.CharacterSpacing);
            Content.Write(" Tc "u8);
            textState.Spacing = style.CharacterSpacing;
        }

        return font;
    }

    private void CloseText()
    {
        if (isTextOpen)
        {
            Content.Write(" ET\n"u8);
            isTextOpen = false;
        }
    }

    private struct TextState
    {
        public PdfEmbeddedFont? Font;
        public double Size;
        public double Spacing;
    }
}

internal readonly record struct PdfTextStyle(TrueTypeFont Face, double Size, PdfColor Color, double Skew)
{
    public TextDirection Direction { get; init; }

    public double CharacterSpacing { get; init; }

    public double WidthScale { get; init; } = 1d;
}

[InterpolatedStringHandler]
internal readonly ref struct PdfOperatorHandler
{
    private readonly PdfByteBuffer buffer;

    // ReSharper disable UnusedParameter.Local
    public PdfOperatorHandler(int literalLength, int formattedCount, PdfByteBuffer content)
    {
        buffer = content;
    }
    // ReSharper restore UnusedParameter.Local

    public void AppendLiteral(string value) => buffer.WriteAscii(value);

    public void AppendFormatted(double value) => buffer.WriteNumber(value);

    public void AppendFormatted(int value) => buffer.WriteInteger(value);

    public void EndOperator(PdfByteBuffer content)
    {
        Debug.Assert(ReferenceEquals(buffer, content), "Handler target mismatch.");
        buffer.Write((byte)'\n');
    }
}

internal readonly record struct PdfColor(byte A, byte R, byte G, byte B)
{
    public static PdfColor Black { get; } = new(255, 0, 0, 0);

    public static PdfColor White { get; } = new(255, 255, 255, 255);
}

internal sealed class PdfEmbeddedFont(TrueTypeFont font, string name, PdfDocumentWriter owner)
{
    private const int CodeLength = 4;
    private const int AsciiCount = 128;

    private static readonly SearchValues<char> NameCharacters = SearchValues.Create("!\"$&'*+,-.0123456789:;=?@ABCDEFGHIJKLMNOPQRSTUVWXYZ\\^_`abcdefghijklmnopqrstuvwxyz|~");

    private readonly IFontSubset subset = font.CompactFont is { } compactFont ? new CompactFontSubset(compactFont) : new TrueTypeSubset(font);
    private readonly List<(int Width, int CodePoint)> codes = [];
    private readonly ushort[] asciiCodes = new ushort[AsciiCount];
    private int? id;

    public string Name { get; } = name;

    public int Id => id ??= owner.Reserve();

    public bool IsUsed => id.HasValue;

    public TrueTypeFont Font { get; } = font;

    public void EncodeTo(ReadOnlySpan<char> text, bool isStacked, PdfByteBuffer output)
    {
        var destination = output.GetSpan(text.Length * CodeLength);
        var written = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            if (CellFont.IsInvisible(rune.Value))
            {
                continue;
            }

            WriteCode(isStacked ? AddGlyph(Font.GetVerticalGlyphId(rune.Value), rune.Value) : GetCode(rune.Value), destination.Slice(written, CodeLength));
            written += CodeLength;
        }

        output.Advance(written);
    }

    private int GetCode(int codePoint)
    {
        if (codePoint >= AsciiCount)
        {
            return AddGlyph(Font.GetGlyphId(codePoint), codePoint);
        }

        if (asciiCodes[codePoint] == 0)
        {
            asciiCodes[codePoint] = (ushort)AddGlyph(Font.GetGlyphId(codePoint), codePoint);
        }

        return asciiCodes[codePoint];
    }

    private int AddGlyph(int glyphId, int codePoint)
    {
        var code = subset.IncludeGlyph(glyphId);
        AddCode(code, glyphId, codePoint);
        return code;
    }

    private static void WriteCode(int code, Span<byte> destination)
    {
        var digits = "0123456789ABCDEF"u8;
        for (var i = destination.Length - 1; i >= 0; i--)
        {
            destination[i] = digits[code & 0xF];
            code >>= 4;
        }
    }

    private void AddCode(int code, int gid, int codePoint)
    {
        while (codes.Count <= code)
        {
            codes.Add((-1, 0));
        }

        if (codes[code].Width < 0)
        {
            codes[code] = (Font.GetAdvanceWidth(gid), codePoint);
        }
    }

    public void Embed(PdfDocumentWriter doc)
    {
        var scale = 1000d / Font.UnitsPerEm;
        var descent = -Font.CellDescent * scale;
        var fontFileId = doc.Reserve();
        string fontFileKey;
        var fontData = EncodeSubset();
        if (Font.IsCompactFont)
        {
            doc.WriteStream(fontFileId, "/Subtype /CIDFontType0C", fontData);
            fontFileKey = "FontFile3";
        }
        else
        {
            doc.WriteStream(fontFileId, string.Create(CultureInfo.InvariantCulture, $"/Length1 {fontData.Length}"), fontData);
            fontFileKey = "FontFile2";
        }

        var flags = 1 << 2; // symbolic
        if (Font.IsFixedPitch)
        {
            flags |= 1 << 0;
        }

        var familyClass = Font.FamilyClass >> 8;
        if (familyClass is >= 1 and <= 7)
        {
            flags |= 1 << 1;
        }

        if (familyClass == 10)
        {
            flags |= 1 << 3;
        }

        var tag = string.Concat(Enumerable.Range(0, 6).Select(i => (char)('A' + (((Id * 7) + (i * 3)) % 26))));
        var baseFont = $"{tag}+{EscapeName(Font.PostScriptName)}";

        var descriptorId = doc.Reserve();
        doc.WriteObject(descriptorId, string.Create(CultureInfo.InvariantCulture,
            $"<< /Type /FontDescriptor /FontName /{baseFont} /Flags {flags} " +
            $"/FontBBox [{Font.XMin * scale:0.###} {Font.YMin * scale:0.###} {Font.XMax * scale:0.###} {Font.YMax * scale:0.###}] " +
            $"/ItalicAngle {Font.ItalicAngle:0.###} /Ascent {Font.CellAscent * scale:0.###} /Descent {descent:0.###} " +
            $"/CapHeight {Font.CapHeight * scale:0.###} /XHeight {Font.XHeight * scale:0.###} /StemV 0 /{fontFileKey} {fontFileId} 0 R >>"));

        var subtype = Font.IsCompactFont ? "/CIDFontType0" : "/CIDFontType2 /CIDToGIDMap /Identity";
        var cidFontId = doc.Reserve();
        doc.WriteObject(cidFontId, string.Create(CultureInfo.InvariantCulture,
            $"<< /Type /Font /Subtype {subtype} /BaseFont /{baseFont} " +
            $"/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /FontDescriptor {descriptorId} 0 R /W [{BuildWidths()}] >>"));

        var toUnicodeId = doc.Reserve();
        doc.WriteStream(toUnicodeId, string.Empty, Encoding.ASCII.GetBytes(BuildToUnicode()));

        doc.WriteObject(Id, string.Create(CultureInfo.InvariantCulture,
            $"<< /Type /Font /Subtype /Type0 /BaseFont /{baseFont} /Encoding /Identity-H /DescendantFonts [{cidFontId} 0 R] /ToUnicode {toUnicodeId} 0 R >>"));
    }

    private byte[] EncodeSubset()
    {
        try
        {
            return subset.Encode();
        }
        catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException or OverflowException or InvalidDataException)
        {
            throw new InvalidDataException($"Invalid font data. name=[{Font.PostScriptName}]", ex);
        }
    }

    private static string EscapeName(string name)
    {
        var result = name.Replace(' ', '_');
        return result.AsSpan().ContainsAnyExcept(NameCharacters)
            ? String.Concat(Encoding.UTF8.GetBytes(result).Select(static x => NameCharacters.Contains((char)x) ? $"{(char)x}" : String.Create(CultureInfo.InvariantCulture, $"#{x:X2}")))
            : result;
    }

    private string BuildWidths()
    {
        if (codes.Count == 0)
        {
            return string.Empty;
        }

        var start = codes[0].Width < 0 ? 1 : 0;
        var builder = new StringBuilder();
        builder.Append(CultureInfo.InvariantCulture, $"{start} [");
        for (var code = start; code < codes.Count; code++)
        {
            builder.Append(CultureInfo.InvariantCulture, $"{(code == start ? string.Empty : " ")}{codes[code].Width * 1000d / Font.UnitsPerEm:0.###}");
        }

        return builder.Append(']').ToString();
    }

    private string BuildToUnicode()
    {
        static string Format(int code, int cp)
        {
            if (cp <= 0xFFFF)
            {
                return String.Create(CultureInfo.InvariantCulture, $"<{code:x4}> <{cp:x4}>");
            }

            var v = cp - 0x10000;
            return String.Create(CultureInfo.InvariantCulture, $"<{code:x4}> <{((v >> 10) & 0x3FF) | 0xD800:x4}{0xDC00 | (v & 0x3FF):x4}>");
        }

        var entries = codes.Select(static (x, code) => Format(code, x.CodePoint)).Skip(1).ToList();
        var sb = new StringBuilder();
        sb.Append("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n");
        sb.Append("/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n");
        sb.Append("/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<0000><ffff>\nendcodespacerange\n");
        for (var start = 0; start < entries.Count; start += 100)
        {
            var chunk = entries.Skip(start).Take(100).ToList();
            sb.Append(CultureInfo.InvariantCulture, $"{chunk.Count} beginbfchar\n{string.Join('\n', chunk)}\nendbfchar\n");
        }

        sb.Append("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend");
        return sb.ToString();
    }
}
