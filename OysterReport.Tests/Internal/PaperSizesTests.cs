namespace OysterReport.Tests.Internal;

public sealed class PaperSizesTests
{
    [Fact]
    public void IsSupportedShouldExcludeReservedCodes()
    {
        // Act
        var unsupported = Enumerable.Range(0, 120).Where(static x => !PaperSizes.IsSupported((PaperSize)x));

        // Assert
        Assert.Equal([48, 49, .. Enumerable.Range(93, 27)], unsupported);
    }

    [Theory]
    [InlineData(0, 595.28d, 841.89d)]
    [InlineData(20, 297d, 684d)]
    [InlineData(28, 459.21d, 649.13d)]
    [InlineData(39, 1071d, 792d)]
    [InlineData(48, 595.28d, 841.89d)]
    [InlineData(52, 841.68d, 1296d)]
    [InlineData(70, 297.64d, 419.53d)]
    [InlineData(79, 1031.81d, 728.5d)]
    [InlineData(88, 362.83d, 515.91d)]
    public void DefaultResolverShouldReturnSizeInPoints(int code, double width, double height)
    {
        // Act
        var size = PaperSizes.DefaultResolver((PaperSize)code);

        // Assert
        Assert.Equal((width, height), size);
    }
}
