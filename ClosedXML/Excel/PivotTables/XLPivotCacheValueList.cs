using System;
using System.Collections;
using System.Collections.Generic;

namespace ClosedXML.Excel;

/// <summary>
/// A list of <see cref="XLPivotCacheValue"/>, stored as a type array and a value array.
/// <para>
/// The struct is an enum and a double, so a <c>List&lt;XLPivotCacheValue&gt;</c> takes 16 bytes per
/// value with padding. Pivot caches keep a value per record per field (and per shared item), which
/// for a large source is millions of values; two arrays take 9 bytes per value.
/// </para>
/// </summary>
internal sealed class XLPivotCacheValueList : IEnumerable<XLPivotCacheValue>
{
    private byte[] _types = Array.Empty<byte>();
    private double[] _values = Array.Empty<double>();

    internal int Count { get; private set; }

    internal int Capacity
    {
        get => _values.Length;
        set
        {
            if (value < Count)
                throw new ArgumentOutOfRangeException(nameof(value));

            if (value != _values.Length)
            {
                Array.Resize(ref _types, value);
                Array.Resize(ref _values, value);
            }
        }
    }

    internal XLPivotCacheValue this[int index]
    {
        get
        {
            if ((uint)index >= (uint)Count)
                throw new ArgumentOutOfRangeException(nameof(index));

            return XLPivotCacheValue.FromRaw((XLPivotCacheValueType)_types[index], _values[index]);
        }
    }

    internal void Add(XLPivotCacheValue value)
    {
        if (Count == _values.Length)
            Capacity = _values.Length == 0 ? 4 : checked(_values.Length * 2);

        _types[Count] = (byte)value.Type;
        _values[Count] = value.Raw;
        Count++;
    }

    internal void Clear()
    {
        Count = 0;
    }

    internal void TrimExcess()
    {
        Capacity = Count;
    }

    public IEnumerator<XLPivotCacheValue> GetEnumerator()
    {
        for (var i = 0; i < Count; i++)
            yield return XLPivotCacheValue.FromRaw((XLPivotCacheValueType)_types[i], _values[i]);
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
