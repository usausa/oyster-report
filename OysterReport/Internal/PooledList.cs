namespace OysterReport.Internal;

using System.Buffers;

internal sealed class PooledList<T> : IDisposable
{
    private const int MinCapacity = 64;

    private T[] items = [];

    public int Count { get; private set; }

    public ReadOnlySpan<T> Items => items.AsSpan(0, Count);

    public void Dispose()
    {
        Count = 0;
        Replace([]);
    }

    public void Clear() => Count = 0;

    public void Add(in T item)
    {
        if (Count == items.Length)
        {
            var newItems = ArrayPool<T>.Shared.Rent(Math.Max(MinCapacity, items.Length * 2));
            Items.CopyTo(newItems);
            Replace(newItems);
        }

        items[Count++] = item;
    }

    private void Replace(T[] newItems)
    {
        var oldItems = items;
        items = newItems;
        if (oldItems.Length > 0)
        {
            ArrayPool<T>.Shared.Return(oldItems, true);
        }
    }
}
