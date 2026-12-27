namespace OysterReport.Tests.Internal.OpenXml;

public sealed class ExcelFormatCodeTests
{
    private const double Serial = 45672.54524305555;

    //--------------------------------------------------------------------------------
    // IsDateTime
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("yyyy-mm-dd")]
    [InlineData("yyyy/mm/dd hh:mm")]
    [InlineData("h:mm AM/PM")]
    [InlineData("[h]:mm:ss")]
    [InlineData("[mm]:ss")]
    [InlineData("d-mmm-yy")]
    [InlineData("mmss.0")]
    [InlineData("aaa")]
    [InlineData("[$-411]ggge")]
    [InlineData("[$-411]ge.m.d;@")]
    public void IsDateTimeShouldReturnTrueForDateOrTimeFormats(string code)
    {
        Assert.True(ExcelFormatCode.Parse(code).IsDateTime);
    }

    [Theory]
    [InlineData("")]
    [InlineData("General")]
    [InlineData("@")]
    [InlineData("#,##0")]
    [InlineData("0.00")]
    [InlineData("0.0%")]
    [InlineData("0.00E+00")]
    [InlineData("\"$\"#,##0")]
    [InlineData("[Red]#,##0")]
    [InlineData("0;-0;\"zero\"")]
    [InlineData("[$¥-411]#,##0")]
    [InlineData("0\"月\"")]
    public void IsDateTimeShouldReturnFalseForNumericOrTextFormats(string code)
    {
        Assert.False(ExcelFormatCode.Parse(code).IsDateTime);
    }

    //--------------------------------------------------------------------------------
    // Format - Numeric
    //--------------------------------------------------------------------------------

    [Fact]
    public void FormatShouldRenderThousandsSeparator()
    {
        Assert.Equal("1,234,567", ExcelFormatCode.Parse("#,##0").Format(1234567).Text);
    }

    [Fact]
    public void FormatShouldRenderFixedDecimals()
    {
        Assert.Equal("3.14", ExcelFormatCode.Parse("0.00").Format(3.14159).Text);
    }

    [Fact]
    public void FormatShouldRenderPercentage()
    {
        Assert.Equal("12.3%", ExcelFormatCode.Parse("0.0%").Format(0.123).Text);
    }

    [Fact]
    public void FormatShouldRenderCurrencyLiteralPrefix()
    {
        Assert.Equal("$1,500", ExcelFormatCode.Parse("\"$\"#,##0").Format(1500).Text);
    }

    [Fact]
    public void FormatShouldRenderNegativeSection()
    {
        Assert.Equal("(1,234)", ExcelFormatCode.Parse("#,##0;(#,##0)").Format(-1234).Text);
    }

    [Fact]
    public void FormatShouldRenderZeroSection()
    {
        Assert.Equal("zero", ExcelFormatCode.Parse("0;-0;\"zero\"").Format(0).Text);
    }

    [Fact]
    public void FormatShouldRenderTrailingCommaScaling()
    {
        Assert.Equal("1,500", ExcelFormatCode.Parse("#,##0,").Format(1500000).Text);
    }

    [Fact]
    public void FormatShouldRenderScientificNotation()
    {
        Assert.Equal("1.23E+04", ExcelFormatCode.Parse("0.00E+00").Format(12345d).Text);
    }

    [Fact]
    public void FormatShouldStripColorBracketDirective()
    {
        var result = ExcelFormatCode.Parse("[Red]#,##0").Format(250).Text;
        Assert.Equal("250", result);
        Assert.DoesNotContain("Red", result, StringComparison.Ordinal);
        Assert.DoesNotContain("[", result, StringComparison.Ordinal);
    }

    [Fact]
    public void FormatShouldRenderGeneralForGeneralFormatString()
    {
        Assert.Equal("42.5", ExcelFormatCode.Parse("General").Format(42.5).Text);
    }

    [Fact]
    public void FormatShouldRenderGeneralForEmptyFormatString()
    {
        Assert.Equal("42.5", ExcelFormatCode.Parse(string.Empty).Format(42.5).Text);
    }

    [Fact]
    public void FormatShouldHandleSinglePositiveSection()
    {
        Assert.Equal("9,876,543", ExcelFormatCode.Parse("#,##0").Format(9876543).Text);
    }

    [Fact]
    public void FormatShouldHandleSimplePercent()
    {
        Assert.Equal("50%", ExcelFormatCode.Parse("0%").Format(0.5).Text);
    }

    [Theory]
    [InlineData("000-0000", 1234567d, "123-4567")]
    [InlineData("000-0000", 1d, "000-0001")]
    [InlineData("00-0000-0000", 312345678d, "03-1234-5678")]
    [InlineData("0\\:00", 1234d, "12:34")]
    [InlineData("0-00", 12345d, "123-45")]
    [InlineData("#-#", 1d, "-1")]
    [InlineData("?0-00", 1d, " 0-01")]
    [InlineData("0,000", 1d, "0,001")]
    [InlineData("?,???", 1d, "    1")]
    [InlineData("#,##0\"円\"", 1234d, "1,234円")]
    [InlineData("\"第\"000\"号\"", 5d, "第005号")]
    [InlineData("#,##0\\円", 1234d, "1,234円")]
    [InlineData("[$USD]#,##0", 1500d, "USD1,500")]
    [InlineData("[$¥-411]#,##0", 1500d, "¥1,500")]
    [InlineData("#,##0_ ", 1500d, "1,500 ")]
    public void FormatShouldPlaceDigitsAroundLiterals(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData("0.##", 1d, "1.")]
    [InlineData("0.##", 1.5d, "1.5")]
    [InlineData("0.0#0", 1d, "1.00")]
    [InlineData("0.0#0", 0.05d, "0.050")]
    [InlineData("0.0??", 1.5d, "1.5  ")]
    [InlineData(".00", 12.345d, "12.35")]
    [InlineData("#.00", 0.5d, ".50")]
    [InlineData("0.0.0", 1.25d, "1.2.5")]
    [InlineData("0.0#", 1.204d, "1.2")]
    public void FormatShouldRenderDecimalPlaces(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData("0.00", 1.005d, "1.01")]
    [InlineData("0.00", 2.675d, "2.68")]
    [InlineData("0", 2.5d, "3")]
    [InlineData("0", 0.5d, "1")]
    [InlineData("#,##0", 999.5d, "1,000")]
    [InlineData("#,##0", 12345678901234567d, "12,345,678,901,234,600")]
    [InlineData("0.0000000000000000000", 0.30000000000000004d, "0.3000000000000000000")]
    [InlineData("0.00000000000000", 1.23456789012345d, "1.23456789012345")]
    public void FormatShouldRoundInFifteenDigits(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData("#,##0.0,", 1234567d, "1,234.6")]
    [InlineData("#,##0,.0", 1234567d, "1,234.6")]
    [InlineData("0,.\"K\"", 1234d, "1.K")]
    [InlineData("0%", 0d, "0%")]
    [InlineData("0.0,,\"M\"", 1234567d, "1.2M")]
    [InlineData("0.0,%", 1234d, "123.4%")]
    [InlineData("0\"x\",", 1234d, "1234x,")]
    [InlineData("0\"%\"", 12d, "12%")]
    public void FormatShouldScaleByCommaAndPercent(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData("0.00E+00", 0.000123d, "1.23E-04")]
    [InlineData("0.00E+00", 9999000000d, "1.00E+10")]
    [InlineData("0.00E+00", 0d, "0.00E+00")]
    [InlineData("##0.0E+0", 1234.5d, "1.2E+3")]
    [InlineData("##0.0E+0", 999960d, "1.0E+6")]
    [InlineData("##0.0E+0", 0d, "000.0E+0")]
    [InlineData("0.0E-0", 1234.5d, "1.2E3")]
    [InlineData("0.0e+0", 1234.5d, "1.2e+3")]
    public void FormatShouldRenderExponent(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData("# ?/?", 1.5d, "1 1/2")]
    [InlineData("# ?/?\"個\"", 1.5d, "1 1/2個")]
    [InlineData("# ?/?", 0.5d, " 1/2")]
    [InlineData("# ?/?", 12d, "12    ")]
    [InlineData("# ?/?", 0d, "0    ")]
    [InlineData("# ?/?", 0.99d, "1    ")]
    [InlineData("# ?/?", 0.1d, "0    ")]
    [InlineData("# ?/?", -1.25d, "-1 1/4")]
    [InlineData("# ??/??", 3.14159265358979d, "3  1/7 ")]
    [InlineData("# ??/??", 0.1d, "  1/10")]
    [InlineData("# ???/???", 1.414213562d, "1 408/985")]
    [InlineData("# ???/???", 0.01d, "   1/100")]
    [InlineData("?/?", 1.5d, "3/2")]
    [InlineData("?/?", 1d, "1/1")]
    [InlineData("?/?", -0.5d, "-1/2")]
    [InlineData("?/?", -0.01d, "0/1")]
    [InlineData("# ?/4", 2.5d, "2 2/4")]
    [InlineData("# ??/100", 2.675d, "2 68/100")]
    [InlineData("0 00/00", 0.04d, "0 01/25")]
    [InlineData("0 00/00", 0.25d, "0 01/04")]
    [InlineData("# 00/00", 2d, "2 00/01")]
    public void FormatShouldRenderFraction(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData("0* ", 1234d, "1234")]
    [InlineData("_ * #,##0_ ;_ * -#,##0_ ;_ * \"-\"_ ;_ @_ ", 1234d, " 1,234 ")]
    [InlineData("_ * #,##0_ ;_ * -#,##0_ ;_ * \"-\"_ ;_ @_ ", -1234d, " -1,234 ")]
    [InlineData("_ * #,##0_ ;_ * -#,##0_ ;_ * \"-\"_ ;_ @_ ", 0d, " - ")]
    public void FormatShouldIgnoreRepeatedCharacter(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    //--------------------------------------------------------------------------------
    // Format - Section
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("#,##0;(#,##0)", 1234d, "1,234")]
    [InlineData("#,##0;(#,##0)", 0d, "0")]
    [InlineData("0;-0;;@", 0d, "")]
    [InlineData("0;-0;\"\";@", 0d, "")]
    [InlineData(";;;", 1d, "")]
    [InlineData("[<=999]000;[<=9999]000\\-00;000\\-0000", 123d, "123")]
    [InlineData("[<=999]000;[<=9999]000\\-00;000\\-0000", 1234d, "012-34")]
    [InlineData("[<=999]000;[<=9999]000\\-00;000\\-0000", 1234567d, "123-4567")]
    [InlineData("[>=1000]\"多\"0;[>=100]\"中\"0;\"少\"0", 1000d, "多1000")]
    [InlineData("[>=1000]\"多\"0;[>=100]\"中\"0;\"少\"0", 999d, "中999")]
    [InlineData("[>=1000]\"多\"0;[>=100]\"中\"0;\"少\"0", 99d, "少99")]
    [InlineData("[>100]\"over\"", 101d, "over")]
    [InlineData("[>100]\"over\"", 5d, "5")]
    [InlineData("[>0]\"正\"0", -5d, "5")]
    [InlineData("[>5][Red]\"大\"0;\"小\"0", 1d, "小1")]
    [InlineData("[<>5]\"他\";\"五\"", 5d, "五")]
    [InlineData("[=5]\"五\";\"他\"", 5d, "五")]
    [InlineData("[<5]\"小\";\"大\"", 5d, "大")]
    public void FormatShouldSelectSection(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData("\"¥\"#,##0", -1234d, "-¥1,234")]
    [InlineData("[$¥-411]#,##0", -1234d, "-¥1,234")]
    [InlineData("000-0000", -1d, "-000-0001")]
    [InlineData("0%", -0.5d, "-50%")]
    [InlineData("0.0E+0", -1234d, "-1.2E+3")]
    [InlineData("\"x\"", -1d, "-x")]
    [InlineData("[<=999]000;[<=9999]000\\-00;000\\-0000", -1d, "-001")]
    [InlineData("[<0]\"負\"0;0", -5d, "負5")]
    [InlineData("[<=-5]\"負\"0;0", -5d, "負5")]
    [InlineData("[<=0]\"非正\"0;0", -5d, "-非正5")]
    [InlineData("[=-5]\"負\"0;0", -5d, "負5")]
    [InlineData("[<1]\"小\"0;0", -5d, "-小5")]
    [InlineData("[>0]\"正\"0;\"負\"0", -5d, "負5")]
    [InlineData("[>1]\"大\"0;\"小\"0", -5d, "-小5")]
    [InlineData("[<-9]\"小\"0;\"大\"0", -5d, "大5")]
    [InlineData("[<9]\"小\"0;\"大\"0", 10d, "大10")]
    [InlineData("[<>-5]\"他\"0;\"負\"0", -5d, "負5")]
    [InlineData("[=-9]\"小\"0;\"他\"0", -5d, "-他5")]
    public void FormatShouldRenderMinusSign(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData("0", -0.4d, "0")]
    [InlineData("0.00", -0.004d, "0.00")]
    [InlineData("[=0]\"-\";0", -0.4d, "0")]
    [InlineData("0;-0", -0.4d, "-0")]
    [InlineData("# ?/?", -0.004d, "-0    ")]
    public void FormatShouldRenderNegativeValueRoundedToZero(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    //--------------------------------------------------------------------------------
    // Format - General
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(0d, "0")]
    [InlineData(-42.5d, "-42.5")]
    [InlineData(0.30000000000000004d, "0.3")]
    [InlineData(0.3333333333333333d, "0.333333333")]
    [InlineData(1234567.891d, "1234567.891")]
    [InlineData(1234567890.12d, "1234567890")]
    [InlineData(12345678901d, "12345678901")]
    [InlineData(123456789012d, "1.23457E+11")]
    [InlineData(99999999999.5d, "1E+11")]
    [InlineData(4901234567894d, "4.90123E+12")]
    [InlineData(0.00012345678901d, "0.000123457")]
    [InlineData(0.0000123d, "0.0000123")]
    [InlineData(0.0000123456789d, "1.23457E-05")]
    [InlineData(1.23456789E+98d, "1.23457E+98")]
    [InlineData(1.23456789E+99d, "1.2346E+99")]
    [InlineData(1.23456789E-98d, "1.23457E-98")]
    [InlineData(1.23456789E-99d, "1.2346E-99")]
    [InlineData(0.000012345d, "0.000012345")]
    [InlineData(123456499999.6d, "1.23456E+11")]
    public void FormatShouldRenderGeneralWithinElevenCharacters(double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse("General").Format(value).Text);
    }

    [Theory]
    [InlineData("@", 0.30000000000000004d, "0.3")]
    [InlineData("\"約\"General\"個\"", -1.5d, "-約1.5個")]
    [InlineData("\"約\"General\"個\"", -0.4d, "-約0.4個")]
    [InlineData("General;-General", -1.5d, "-1.5")]
    public void FormatShouldRenderGeneralInsideFormat(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData("[>10]0.00;[>5]0.0", 1.25d, "1.25")]
    [InlineData("\"正\"0;[<0]\"負\"0", 0d, "0")]
    [InlineData("yyyy/m/d", -1.5d, "-1.5")]
    [InlineData("yyyy/m/d", 2958466d, "2958466")]
    [InlineData("0", Double.PositiveInfinity, "Infinity")]
    public void FormatShouldFallBackToGeneralForUnsupportedValue(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    //--------------------------------------------------------------------------------
    // Format - Date / Time
    //--------------------------------------------------------------------------------

    [Fact]
    public void FormatShouldRenderCustomDateFormat()
    {
        var oa = new DateTime(2025, 1, 15).ToOADate();
        Assert.Equal("2025-01-15", ExcelFormatCode.Parse("yyyy-mm-dd").Format(oa).Text);
    }

    [Fact]
    public void FormatShouldDistinguishMonthAndMinute()
    {
        var oa = new DateTime(2025, 3, 8, 9, 5, 0).ToOADate();
        Assert.Equal("2025/03/08 09:05", ExcelFormatCode.Parse("yyyy/mm/dd hh:mm").Format(oa).Text);
    }

    [Fact]
    public void FormatShouldRenderAmPmTime()
    {
        var oa = new DateTime(2025, 1, 1, 14, 30, 0).ToOADate();
        Assert.Equal("2:30 PM", ExcelFormatCode.Parse("h:mm AM/PM").Format(oa).Text);
    }

    [Fact]
    public void FormatShouldRenderElapsedHours()
    {
        Assert.Equal("25:30:00", ExcelFormatCode.Parse("[h]:mm:ss").Format(1.0625).Text);
    }

    [Fact]
    public void FormatShouldRenderTwoDigitYear()
    {
        var oa = new DateTime(2025, 6, 1).ToOADate();
        Assert.Equal("25-06-01", ExcelFormatCode.Parse("yy-mm-dd").Format(oa).Text);
    }

    [Fact]
    public void FormatShouldRenderAbbreviatedMonthName()
    {
        var oa = new DateTime(2025, 3, 1).ToOADate();
        Assert.Equal("Mar", ExcelFormatCode.Parse("mmm").Format(oa).Text);
    }

    [Fact]
    public void FormatShouldRenderFullMonthName()
    {
        var oa = new DateTime(2025, 3, 1).ToOADate();
        Assert.Equal("March", ExcelFormatCode.Parse("mmmm").Format(oa).Text);
    }

    [Fact]
    public void FormatShouldRenderTwelveHourMidnight()
    {
        var oa = new DateTime(2025, 1, 1, 0, 0, 0).ToOADate();
        Assert.Equal("12:00 AM", ExcelFormatCode.Parse("h:mm AM/PM").Format(oa).Text);
    }

    [Theory]
    [InlineData("yy.m.d", "25.1.15")]
    [InlineData("yyy", "2025")]
    [InlineData("yyyy/m/d h:mm", "2025/1/15 13:05")]
    [InlineData("d-mmm-yy", "15-Jan-25")]
    [InlineData("dddd, mmmm d", "Wednesday, January 15")]
    [InlineData("ddd mmmmm", "Wed J")]
    [InlineData("h:mm a/p", "1:05 p")]
    [InlineData("hhh:mm:sss", "13:05:09")]
    public void FormatShouldRenderDateAndTime(string code, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(Serial).Text);
    }

    [Theory]
    [InlineData("h\"時\"mm\"分\"", "13時05分")]
    [InlineData("h\"時\"mm\"分\"ss\"秒\"", "13時05分09秒")]
    [InlineData("mm\"分\"ss\"秒\"", "05分09秒")]
    [InlineData("[h]:mm", "1096141:05")]
    [InlineData("[h]\"時間\"mm\"分\"", "1096141時間05分")]
    [InlineData("yyyy\"年\"m\"月\"d\"日\" h\"時\"m\"分\"", "2025年1月15日 13時5分")]
    [InlineData("h:mm m/d", "13:05 1/15")]
    [InlineData("h:mmm", "13:Jan")]
    [InlineData("[m] m", "65768465 1")]
    [InlineData("m AM/PM s", "5 PM 9")]
    [InlineData("[mm]:ss m/d", "65768465:09 1/15")]
    [InlineData("m yyyy s", "1 2025 9")]
    public void FormatShouldDistinguishMonthAndMinuteInsideLiterals(string code, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(Serial).Text);
    }

    [Theory]
    [InlineData("[hhh]:mm", 0.25d, "006:00")]
    [InlineData("[m]:ss", 0.0625d, "90:00")]
    [InlineData("[ss].00", 0.0001d, "08.64")]
    [InlineData("h:mm:ss", 0.0000069444d, "0:00:01")]
    [InlineData("mm:ss.0", 0.0000214d, "00:01.8")]
    [InlineData("mm:ss.000", 0.0000214d, "00:01.849")]
    [InlineData("yyyy/m/d h:mm:ss.000", 45672.54524305555d, "2025/1/15 13:05:09.000")]
    [InlineData("m.s.\"秒\"", 45672.54524305555d, "5.9.秒")]
    [InlineData("h:mm AM/PM", 0.5d, "12:00 PM")]
    [InlineData("mm:ss.000", 0.00001157d, "00:01.000")]
    [InlineData("yyyy/m/d", 45672.99999999d, "2025/1/16")]
    [InlineData("h:mm", 0.9999999d, "0:00")]
    [InlineData("[h]:mm", 0.9999999d, "24:00")]
    public void FormatShouldRenderTimeRoundedToSecond(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData("[h]\"時間\"", -0.5d, "-12時間")]
    [InlineData("[h]:mm", -0.25d, "-6:00")]
    [InlineData("h:mm", -0.25d, "-6:00")]
    public void FormatShouldRenderNegativeTime(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData(0d, "1900/1/0(土)")]
    [InlineData(1d, "1900/1/1(日)")]
    [InlineData(59d, "1900/2/28(火)")]
    [InlineData(60d, "1900/2/29(水)")]
    [InlineData(61d, "1900/3/1(木)")]
    [InlineData(2958465d, "9999/12/31(金)")]
    public void FormatShouldFollowSerialOf1900System(double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse("yyyy/m/d(aaa)").Format(value).Text);
    }

    [Theory]
    [InlineData("yyyy/m/d(aaa)", 44210d, "2025/1/15(水)")]
    [InlineData("yyyy/m/d", 0d, "1904/1/1")]
    [InlineData("yyyy/m/d", -1d, "-1904/1/2")]
    [InlineData("[h]:mm", 44210d, "1061040:00")]
    [InlineData("[h]:mm", -0.25d, "-6:00")]
    [InlineData("yyyy/m/d", 2957003d, "9999/12/31")]
    [InlineData("yyyy/m/d", 2957004d, "2957004")]
    public void FormatShouldFollowSerialOf1904System(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value, true).Text);
    }

    //--------------------------------------------------------------------------------
    // Format - Language
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData(45672d, "令和7年1月15日")]
    [InlineData(43586d, "令和1年5月1日")]
    [InlineData(43585d, "平成31年4月30日")]
    [InlineData(32516d, "平成1年1月8日")]
    [InlineData(32515d, "昭和64年1月7日")]
    [InlineData(9856d, "昭和1年12月25日")]
    [InlineData(9855d, "大正15年12月24日")]
    [InlineData(4595d, "大正1年7月30日")]
    [InlineData(4594d, "明治45年7月29日")]
    public void FormatShouldRenderJapaneseEra(double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse("ggge\"年\"m\"月\"d\"日\"").Format(value).Text);
    }

    [Theory]
    [InlineData("[$-411]ge.m.d", "R7.1.15")]
    [InlineData("gge.mm.dd", "令7.01.15")]
    [InlineData("ggggee", "令和07")]
    [InlineData("gggeee", "令和07")]
    [InlineData("r", "07")]
    [InlineData("rr", "令和07")]
    [InlineData("g\"(\"yyyy\")\"", "R(07)")]
    [InlineData("yyyy\"(\"ggge\")\"", "2025(令和7)")]
    [InlineData("aa", "aa")]
    [InlineData("yyyy/m/d(aaa)", "2025/1/15(水)")]
    [InlineData("aaaa", "水曜日")]
    [InlineData("[$-411]ddd dddd", "水 水曜日")]
    [InlineData("[$-411]mmm mmmm", "1 1月")]
    [InlineData("[$-411]AM/PM h:mm", "午後 1:05")]
    [InlineData("[$-ja-JP]AM/PM h:mm", "午後 1:05")]
    public void FormatShouldRenderJapaneseCalendar(string code, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(Serial).Text);
    }

    [Theory]
    [InlineData("[$-411]ggge\"年\"", 43586d, "令和1年")]
    [InlineData("[$-ja-JP-x-gannen]ggge\"年\"m\"月\"d\"日\";@", 43586d, "令和元年5月1日")]
    [InlineData("[$-ja-JP-x-gannen]ggge\"年\"m\"月\"d\"日\";@", 45672d, "令和7年1月15日")]
    [InlineData("[$-ja-JP-x-gannen,80]ggge\"年\"", 43586d, "令和元年")]
    [InlineData("[$-ja-JP-x-gannen]ge", 43586d, "R1")]
    [InlineData("[$-ja-JP-x-gannen]gge\"年\"", 43586d, "令元年")]
    [InlineData("[DBNum1][$-ja-JP-x-gannen]ggge\"年\"", 43586d, "令和一年")]
    public void FormatShouldRenderFirstYearOfJapaneseEra(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    [Theory]
    [InlineData("[$-409]mmmm d, yyyy dddd", "January 15, 2025 Wednesday")]
    [InlineData("[$-409]ggge aaa AM/PM", "2025 Wed PM")]
    [InlineData("[$-407]dddd, d. mmmm yyyy", "Mittwoch, 15. Januar 2025")]
    [InlineData("[$-412]yyyy\"년\" m\"월\" dddd", "2025년 1월 수요일")]
    public void FormatShouldRenderNamesOfSpecifiedLanguage(string code, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(Serial).Text);
    }

    [Fact]
    public void FormatShouldRenderEnglishNamesForUnknownLanguage()
    {
        Assert.Equal("Wednesday", ExcelFormatCode.Parse("[$-FFFE]dddd").Format(Serial).Text);
    }

    [Theory]
    [InlineData("[DBNum1][$-411]General", 1234567.89d, "百二十三万四千五百六十七.八九")]
    [InlineData("[DBNum1][$-411]General", 0d, "〇")]
    [InlineData("[DBNum1][$-411]General", 100010001000d, "千億千万千")]
    [InlineData("[DBNum1][$-411]General", 100000001000d, "千億千")]
    [InlineData("\"金\"[DBNum2][$-411]General\"円也\"", 1234567d, "金壱百弐拾参萬四阡伍百六拾七円也")]
    [InlineData("[DBNum3][$-411]General", 1234d, "千２百３十４")]
    [InlineData("[DBNum3][$-411]#,##0", 1234d, "１,２３４")]
    [InlineData("[DBNum1][$-411]yyyy\"年\"m\"月\"d\"日\"", 45672d, "二〇二五年一月十五日")]
    [InlineData("[DBNum1][$-411]ggge\"年\"mm\"月\"dd\"日\"", 45940d, "令和七年十月十日")]
    [InlineData("[DBNum1][$-411]mm\"月\"dd\"日\"hh\"時\"", 45662d, "〇一月〇五日〇〇時")]
    [InlineData("[DBNum1][$-411]h\"時\"m\"分\"", 45672d, "〇時〇分")]
    [InlineData("[DBNum3][$-411]yyyy/m/dd", 45662d, "２０２５/１/０５")]
    [InlineData("[DBNum3][$-411]yyyy/m/dd", 45935d, "２０２５/１０/０５")]
    [InlineData("[DBNum4][$-411]0", 12d, "12")]
    public void FormatShouldRenderJapaneseNumerals(string code, double value, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(value).Text);
    }

    //--------------------------------------------------------------------------------
    // Format - Text
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("General", "山田太郎")]
    [InlineData("@", "山田太郎")]
    [InlineData("0;-0;0", "山田太郎")]
    [InlineData("@\"様\"", "山田太郎様")]
    [InlineData("@\" (0)\"", "山田太郎 (0)")]
    [InlineData("0;-0;\"\";@", "山田太郎")]
    [InlineData("yyyy/m/d;@\"様\"", "山田太郎様")]
    [InlineData("0;-0;0;\"[\"@\"]\"", "[山田太郎]")]
    [InlineData(";;;", "")]
    [InlineData("\"約\"General", "山田太郎")]
    [InlineData("0;-0;0;\"約\"General", "約山田太郎")]
    public void FormatShouldRenderText(string code, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format("山田太郎").Text);
    }

    //--------------------------------------------------------------------------------
    // Format - Layout
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("0", 5d, null)]
    [InlineData("yyyy/m/d", 45672d, null)]
    [InlineData("_ 0_ ", 5d, null)]
    [InlineData("_ 0_-", 5d, "{ 5{-")]
    [InlineData("* 0", 5d, "} 5")]
    [InlineData("* 0\" \"", 5d, "} 5 ")]
    [InlineData("_ * #,##0_ ;_ * -#,##0_ ", 1234d, "{ } 1,234{ ")]
    [InlineData("_ * #,##0_ ;_ * -#,##0_ ", -1234d, "{ } -1,234{ ")]
    [InlineData("0.0?", 1.5d, "1.5{0")]
    [InlineData("?,??0", 5d, "{0{,{0{05")]
    [InlineData("General", 1.5d, "#")]
    [InlineData("General", -1.5d, "-#")]
    [InlineData("@", 1.5d, "#")]
    [InlineData("@", -1.5d, "-#")]
    [InlineData("Generalx", 1.5d, "#x")]
    [InlineData("* General", -1.5d, "-} #")]
    [InlineData("yyyy/m/d", -1d, "!")]
    public void FormatShouldKeepMarksOfLayout(string code, double value, string? expected)
    {
        Assert.Equal(expected, ShowMarks(ExcelFormatCode.Parse(code).Format(value).LayoutText));
    }

    [Theory]
    [InlineData("@", null)]
    [InlineData("General", null)]
    [InlineData("@_ ", null)]
    [InlineData("@_-", "あ{-")]
    [InlineData("0;-0;0;* @", "} あ")]
    public void FormatShouldKeepMarksOfTextLayout(string code, string? expected)
    {
        Assert.Equal(expected, ShowMarks(ExcelFormatCode.Parse(code).Format("あ").LayoutText));
    }

    [Theory]
    [InlineData("@\"様\"", "あ{い}う#え!様", null)]
    [InlineData("@_-", "あいうえ ", "あいうえ{-")]
    public void FormatShouldNotReadMarksInValue(string code, string expected, string? expectedLayout)
    {
        // Arrange
        var value = $"あ{LayoutMarks.Blank}い{LayoutMarks.Fill}う{LayoutMarks.General}え{LayoutMarks.Overflow}";

        // Act
        var result = ExcelFormatCode.Parse(code).Format(value);

        // Assert
        Assert.Equal(expected, ShowMarks(result.Text));
        Assert.Equal(expectedLayout, ShowMarks(result.LayoutText));
    }

    // "{" is a blank as wide as the next letter, "}" repeats the next letter, "#" is a number of General, and "!" is a value that fills the cell with "#"
    private static string? ShowMarks(string? text) =>
        text?.Replace(LayoutMarks.Blank, '{').Replace(LayoutMarks.Fill, '}').Replace(LayoutMarks.General, '#').Replace(LayoutMarks.Overflow, '!');

    //--------------------------------------------------------------------------------
    // Format - Color
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("#,##0;[Red]-#,##0", -5d, 0xFFFF0000)]
    [InlineData("#,##0;[Red]-#,##0", 0d, 0u)]
    [InlineData("#,##0;[Red]-#,##0", 5d, 0u)]
    [InlineData("0;[Red]-0;[Blue]0;[Green]@", 0d, 0xFF0000FF)]
    [InlineData("[Red][<0]0;[Blue]0", -5d, 0xFFFF0000)]
    [InlineData("[Red][<0]0;[Blue]0", 5d, 0xFF0000FF)]
    [InlineData("[Red]0.0", -0.04d, 0xFFFF0000)]
    [InlineData("[Blue]0.0;[Green]0.0", -0.04d, 0xFF00FF00)]
    [InlineData("[Red]General", 5d, 0xFFFF0000)]
    [InlineData("[Red]yyyy/m/d", 45672d, 0xFFFF0000)]
    [InlineData("[$-411][Red]ggge\"年\"", 45672d, 0xFFFF0000)]
    [InlineData("[Blue]@", 5d, 0u)]
    [InlineData("[Black]0", 5d, 0xFF000000)]
    [InlineData("[White]0", 5d, 0xFFFFFFFF)]
    [InlineData("[Green]0", 5d, 0xFF00FF00)]
    [InlineData("[Yellow]0", 5d, 0xFFFFFF00)]
    [InlineData("[Magenta]0", 5d, 0xFFFF00FF)]
    [InlineData("[Cyan]0", 5d, 0xFF00FFFF)]
    [InlineData("[RED]0", 5d, 0xFFFF0000)]
    [InlineData("[Color1]0", 5d, 0xFF000000)]
    [InlineData("[Color10]0", 5d, 0xFF008000)]
    [InlineData("[Color 10]0", 5d, 0xFF008000)]
    [InlineData("[Color17]0", 5d, 0xFF9999FF)]
    [InlineData("[Color56]0", 5d, 0xFF333333)]
    [InlineData("[Color0]0", 5d, 0u)]
    [InlineData("[Color57]0", 5d, 0u)]
    public void FormatShouldResolveColor(string code, double value, uint expected)
    {
        Assert.Equal(new ArgbColor(expected), ExcelFormatCode.Parse(code).Format(value).Color);
    }

    [Theory]
    [InlineData("[Blue]@", 0xFF0000FF)]
    [InlineData("0;[Red]-0;[Blue]0;[Green]@", 0xFF00FF00)]
    [InlineData("0;0;0;[Red]\"x\"", 0xFFFF0000)]
    [InlineData("[Red]General", 0xFFFF0000)]
    [InlineData("[Red]General;[Blue]General", 0xFFFF0000)]
    [InlineData("[Red]General;[Blue]@", 0xFF0000FF)]
    [InlineData("[Red]\"約\"General", 0u)]
    [InlineData("[Red]0;[Blue]General", 0u)]
    [InlineData("[Red]0", 0u)]
    public void FormatShouldResolveColorOfText(string code, uint expected)
    {
        Assert.Equal(new ArgbColor(expected), ExcelFormatCode.Parse(code).Format("山田太郎").Color);
    }

    //--------------------------------------------------------------------------------
    // Parse
    //--------------------------------------------------------------------------------

    [Theory]
    [InlineData("0\"abc", "1abc")]
    [InlineData("[h", "24")]
    [InlineData("0\\", "1\\")]
    [InlineData("0_", "1_")]
    [InlineData("0*", "1*")]
    [InlineData("0/", "1/")]
    [InlineData("/", "/")]
    [InlineData("/0", "/1")]
    [InlineData("0/日", "1/日")]
    [InlineData("0;0;0;@;0", "1")]
    [InlineData("[", "")]
    public void ParseShouldAcceptIncompleteCode(string code, string expected)
    {
        Assert.Equal(expected, ExcelFormatCode.Parse(code).Format(1).Text);
    }
}
