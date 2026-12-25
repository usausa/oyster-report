namespace OysterReport.Tests.Internal;

public sealed class PooledListTests
{
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(1000)]
    public void PooledListShouldKeepItemsInOrder(int count)
    {
        // Arrange
        var values = Enumerable.Range(0, count).ToArray();
        using var list = new PooledList<int>();

        // Act
        foreach (var value in values)
        {
            list.Add(value);
        }

        // Assert
        Assert.Equal(count, list.Count);
        Assert.Equal(values, list.Items);
    }

    [Fact]
    public void PooledListShouldBeReusableAfterClear()
    {
        // Arrange
        using var list = new PooledList<string>();
        list.Add("A");
        list.Add("B");

        // Act
        list.Clear();
        list.Add("C");

        // Assert
        Assert.Equal(["C"], list.Items.ToArray());
    }

    [Fact]
    public void PooledListShouldKeepRangeWhenItGrows()
    {
        // Arrange
        using var list = new PooledList<int>();
        list.Add(1);
        list.Add(2);
        list.Add(3);

        // Act
        var range = list.GetRange(1);
        for (var i = 0; i < 1000; i++)
        {
            list.Add(i);
        }

        list[2] = 4;

        // Assert
        Assert.Equal([2, 4], range.Items.ToArray());
        Assert.Equal(1003, list.Count);
    }

    [Fact]
    public void PooledListShouldBeEmptyAfterDispose()
    {
        // Arrange
        var list = new PooledList<string>();
        list.Add("A");

        // Act
        list.Dispose();
        list.Dispose();

        // Assert
        Assert.Equal(0, list.Count);
        Assert.True(list.Items.IsEmpty);
    }
}
