namespace OysterReport.Tests.Internal.OpenXml;

public sealed class ExcelNumberWriterTests
{
    [Theory]
    [InlineData(1234.5678d, 11, "1234.5678")]
    [InlineData(1234.5678d, 6, "1234.6")]
    [InlineData(1234.5678d, 5, "1235")]
    [InlineData(1234.5678d, 4, "1235")]
    [InlineData(1234.5678d, 3, null)]
    [InlineData(1234.5678d, 0, null)]
    [InlineData(123456789d, 9, "123456789")]
    [InlineData(123456789d, 8, "1.23E+08")]
    [InlineData(123456789d, 5, "1E+08")]
    [InlineData(123456789d, 4, null)]
    [InlineData(0.000456d, 7, "0.00046")]
    [InlineData(0.000456d, 5, "5E-04")]
    [InlineData(0.000656d, 5, "0.001")]
    [InlineData(0.000656d, 4, "0")]
    [InlineData(0.0000456d, 8, "4.56E-05")]
    [InlineData(1E+100d, 7, "1E+100")]
    [InlineData(1E+100d, 5, null)]
    public void TryWriteGeneralShouldFollowLength(double value, int maxLength, string? expected)
    {
        // Arrange
        var handler = new DefaultInterpolatedStringHandler(0, 0, CultureInfo.InvariantCulture);

        // Act
        var result = ExcelNumberWriter.TryWriteGeneral(ref handler, value, maxLength);

        // Assert
        var text = handler.ToStringAndClear();
        Assert.Equal(expected, result ? text : null);
    }
}
