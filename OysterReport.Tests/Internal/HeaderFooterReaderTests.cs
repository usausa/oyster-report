namespace OysterReport.Tests.Internal;

public sealed class HeaderFooterReaderTests
{
    private static readonly HeaderFooterFields Fields = new(3, 8, "Sheet", "Book.xlsx", new DateTimeOffset(2026, 4, 5, 6, 7, 8, TimeSpan.Zero), CultureInfo.InvariantCulture);

    //--------------------------------------------------------------------------------
    // Text
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(null, "")]
    [InlineData("A", "Center:A")]
    [InlineData("&LA&CB&RC", "Left:A|Center:B|Right:C")]
    [InlineData("&rA&lB", "Right:A|Left:B")]
    [InlineData("&L&C&RC", "Right:C")]
    [InlineData("&A &F &D &T", "Center:Sheet Book.xlsx 04/05/2026 06:07")]
    [InlineData("A&&B&", "Center:A&B")]
    [InlineData("&QA&ZB&GC", "Center:ABC")]
    [InlineData("&\"Arial,BoldA", "")]
    [InlineData("&14 5&8.5", "Center: 5.5")]
    public void ReadShouldReturnTextOfSections(string? source, string expected)
    {
        // Act
        var text = Read(source, static x => $"{x.Alignment}:{x.Text}");

        // Assert
        Assert.Equal(expected, text);
    }

    [Theory]
    [InlineData("&P/&N", "3/8")]
    [InlineData("&P+1 ", "4 ")]
    [InlineData("&N-2 ", "6 ")]
    [InlineData("&P-10 ", "-7 ")]
    [InlineData("&P+1/&N+1/", "4/9/")]
    [InlineData("&P+A", "3A")]
    [InlineData("&P + 1", "3 + 1")]
    [InlineData("&P+1", "31")]
    [InlineData("&P+12", "42")]
    public void ReadShouldAddOffsetToPageNumber(string source, string expected)
    {
        // Act
        var text = Read(source, static x => x.Text);

        // Assert
        Assert.Equal(expected, text);
    }

    //--------------------------------------------------------------------------------
    // Format
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("A", "A:Base 11")]
    [InlineData("&BA&IB&BC", "A:Base 11 Bold|B:Base 11 Bold Italic|C:Base 11 Italic")]
    [InlineData("&UA&EB&EC&SD&SE", "A:Base 11 Single|B:Base 11 Double|C:Base 11|D:Base 11 Strikeout|E:Base 11")]
    [InlineData("&XA&YB&YC&X&XD", "A:Base 11 Superscript|B:Base 11 Subscript|C:Base 11|D:Base 11")]
    [InlineData("&20A&0B&999C&014D&99999999999E", "A:Base 20|B:Base 1|C:Base 409|D:Base 14|E:Base 409")]
    [InlineData("&L&B&XA&CB", "A:Base 11 Bold Superscript|B:Base 11")]
    [InlineData("&\"Arial,Bold\"A&\"Times\"B&\",Italic\"C&\"Arial,bold italic\"D&\"Arial,Regular\"E", "A:Arial 11 Bold|B:Times 11 Bold|C:Times 11 Italic|D:Arial 11 Bold Italic|E:Arial 11")]
    [InlineData("&\"Arial,太字\"A&\"Arial,斜体\"B&\"Arial,太字 斜体\"C&\"Arial,標準\"D", "A:Arial 11 Bold|B:Arial 11 Italic|C:Arial 11 Bold Italic|D:Arial 11")]
    [InlineData("&\"-,Bold\"A&\"+\"B", "A:Body 11 Bold|B:Heading 11 Bold")]
    [InlineData("&14A&L&BB&CC", "A:Base 14|B:Base 11 Bold|C:Base 11")]
    [InlineData("A&14&11B", "A:Base 11|B:Base 11")]
    public void ReadShouldReturnFontOfRuns(string source, string expected)
    {
        // Act
        var runs = Read(source, static x => String.Join('|', x.Runs.Select(y => $"{x.Text.Substring(y.Start, y.Length)}:{FormatFont(y)}")));

        // Assert
        Assert.Equal(expected, runs);
    }

    [Theory]
    [InlineData("&KFF8000A", "A:#FFFF8000")]
    [InlineData("&K00+000A&K01-050B", "A:#FF102030|B:#FF808080")]
    [InlineData("&KFF80A", "FF80A:#FF000000")]
    [InlineData("&KG0000HA&K1+0000B&K0+0000C", "A1+0000B0+0000C:#FF000011")]
    public void ReadShouldReturnColorOfRuns(string source, string expected)
    {
        // Act
        var runs = Read(source, static x => String.Join('|', x.Runs.Select(y => $"{x.Text.Substring(y.Start, y.Length)}:{y.Font.ColorHex}")));

        // Assert
        Assert.Equal(expected, runs);
    }

    [Theory]
    [InlineData("&14&BA", true)]
    [InlineData("A&11", true)]
    [InlineData("A&B", false)]
    [InlineData("A&BB", false)]
    public void ReadShouldDetectSingleFormat(string source, bool expected)
    {
        // Act
        var isPlain = Read(source, static x => $"{x.IsPlain}");

        // Assert
        Assert.Equal($"{expected}", isPlain);
    }

    [Fact]
    public void ReadShouldUseSpecifiedFontSize()
    {
        // Act
        var runs = Read("A&8B", static x => String.Join('|', x.Runs.Select(FormatFont)), 9.5d);

        // Assert
        Assert.Equal("Base 9.5|Base 8", runs);
    }

    //--------------------------------------------------------------------------------
    // Helpers
    //--------------------------------------------------------------------------------

    private static string Read(string? source, Func<HeaderFooterReader, string> selector, double? fontSize = null)
    {
        var headerFooter = new ReportHeaderFooter
        {
            Font = new ReportFont { Name = "Base" },
            BodyFontName = "Body",
            HeadingFontName = "Heading",
            ThemeColors = [new ArgbColor(0xFF102030), new ArgbColor(0xFFFFFFFF)]
        };
        var reader = new HeaderFooterReader(headerFooter, fontSize);
        var sections = new List<string>();
        reader.Open(source, Fields);
        while (reader.Read())
        {
            sections.Add(selector(reader));
        }

        return String.Join('|', sections);
    }

    private static string FormatFont(HeaderFooterRun run)
    {
        var font = run.Font;
        var parts = new[]
        {
            font.Name,
            font.Size.ToString(CultureInfo.InvariantCulture),
            font.Bold ? "Bold" : string.Empty,
            font.Italic ? "Italic" : string.Empty,
            font.Underline == UnderlineStyle.None ? string.Empty : $"{font.Underline}",
            font.Strikeout ? "Strikeout" : string.Empty,
            run.Script == TextScript.None ? string.Empty : $"{run.Script}"
        };
        return String.Join(' ', parts.Where(static x => x.Length > 0));
    }
}
