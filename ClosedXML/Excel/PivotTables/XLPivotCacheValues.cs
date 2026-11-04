using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using ClosedXML.Excel.Cells;

namespace ClosedXML.Excel
{
    /// <summary>
    /// All values of a cache field for a pivot table.
    /// </summary>
    internal class XLPivotCacheValues
    {
        private readonly XLPivotCacheSharedItems _sharedItems;

        private readonly List<XLPivotCacheValue> _values;

        private readonly List<string> _stringStorage;

        /// <summary>
        /// When false, values are counted and feed the stats, but not stored: nothing reads
        /// them unless the records part is written (<see cref="XLPivotCache.SaveSourceData"/>),
        /// and a large source holds one value per cell.
        /// </summary>
        private bool _keepRecords = true;

        private int _count;

        private bool _containsBlank;

        private bool _containsNumber;

        private double? _minValue;

        private double? _maxValue;

        /// <inheritdoc cref="XLPivotCacheValuesStats.ContainsInteger"/>
        private bool _containsInteger;

        /// <inheritdoc cref="XLPivotCacheValuesStats.ContainsString"/>
        private bool _containsString;

        /// <inheritdoc cref="XLPivotCacheValuesStats.LongText"/>
        private bool _longText;

        /// <inheritdoc cref="XLPivotCacheValuesStats.ContainsDate"/>
        private bool _containsDate;

        private long? _minDateTicks;

        private long? _maxDateTicks;

        internal XLPivotCacheValues(ValueSlice valueSlice, int column, Area area, bool keepRecords = true)
        {
            _sharedItems = new XLPivotCacheSharedItems();
            _values = new List<XLPivotCacheValue>();
            _stringStorage = new List<string>();
            _keepRecords = keepRecords;

            Initialize(valueSlice, column, area);
        }

        internal XLPivotCacheValues(XLPivotCacheSharedItems sharedItems, XLPivotCacheValuesStats stats)
        {
            _sharedItems = sharedItems;
            _values = new List<XLPivotCacheValue>();
            _stringStorage = new List<string>();

            // Have a separate fields instead of one large struct. That way,
            // the flags are more easily set when record values are being added.
            _containsBlank = stats.ContainsBlank;
            _containsNumber = stats.ContainsNumber;
            _containsInteger = stats.ContainsInteger;
            _minValue = stats.MinValue;
            _maxValue = stats.MaxValue;
            _containsString = stats.ContainsString;
            _longText = stats.LongText;
            _containsDate = stats.ContainsDate;
            _minDateTicks = stats.MinDate?.Ticks;
            _maxDateTicks = stats.MaxDate?.Ticks;
        }

        internal XLPivotCacheValuesStats Stats
        {
            get
            {
                DateTime? minDate = _containsDate && _minDateTicks is not null ? new DateTime(_minDateTicks.Value) : null;
                DateTime? maxDate = _containsDate && _maxDateTicks is not null ? new DateTime(_maxDateTicks.Value) : null;

                return new XLPivotCacheValuesStats(
                    _containsBlank,
                    _containsNumber,
                    _containsInteger,
                    _minValue,
                    _maxValue,
                    _containsString,
                    _longText,
                    _containsDate,
                    minDate,
                    maxDate);
            }
        }

        internal int Count => _count;

        /// <summary>
        /// Whether values of individual records are available through <see cref="GetValue"/>.
        /// </summary>
        internal bool HasRecords => _keepRecords;

        internal int SharedCount => _sharedItems.Count;

        internal XLPivotCacheSharedItems SharedItems => _sharedItems;

        internal void AddMissing()
        {
            AddValue(XLPivotCacheValue.ForMissing());
            _containsBlank = true;
        }

        internal void AddNumber(double number)
        {
            AddValue(XLPivotCacheValue.ForNumber(number));
            AdjustStats(number);
        }

        internal void AddBoolean(bool boolean)
        {
            AddValue(XLPivotCacheValue.ForBoolean(boolean));

            // [MS-OI29500]: In Office, boolean and error are considered strings in the context of the containsString attribute.
            _containsString = true;
        }

        internal void AddError(XLError error)
        {
            AddValue(XLPivotCacheValue.ForError(error));

            // [MS-OI29500]: In Office, boolean and error are considered strings in the context of the containsString attribute.
            _containsString = true;
        }

        internal void AddString(string text)
        {
            // A text value is stored as an index into the string storage, so only add it when keeping records.
            if (_keepRecords)
                _values.Add(XLPivotCacheValue.ForText(text, _stringStorage));

            _count++;
            AdjustStats(text);
        }

        internal void AddDateTime(DateTime dateTime)
        {
            AddValue(XLPivotCacheValue.ForDateTime(dateTime));
            AdjustStats(dateTime);
        }

        internal void AddIndex(uint index)
        {
            if (index >= _sharedItems.Count)
                throw new ArgumentException("Index is referencing non-existent shared item.");

            AddValue(XLPivotCacheValue.ForIndex(index));

            // Get value referenced by added index value, so stats can be updated.
            var cacheValue = _sharedItems.GetValue(index);
            switch (cacheValue.Type)
            {
                case XLPivotCacheValueType.Missing:
                    _containsBlank = true;
                    break;
                case XLPivotCacheValueType.Number:
                    AdjustStats(cacheValue.GetNumber());
                    break;
                case XLPivotCacheValueType.Boolean:
                    _containsString = true;
                    break;
                case XLPivotCacheValueType.Error:
                    _containsString = true;
                    break;
                case XLPivotCacheValueType.String:
                    AdjustStats(_sharedItems.GetStringValue(index));
                    break;
                case XLPivotCacheValueType.DateTime:
                    AdjustStats(cacheValue.GetDateTime());
                    break;
                default:
                    throw new NotSupportedException();
            }
        }

        internal XLPivotCacheValue GetValue(int recordIdx)
        {
            if (!_keepRecords)
                throw new InvalidOperationException("Values of records are not kept, because the pivot cache doesn't save source data.");

            return _values[recordIdx];
        }

        /// <summary>
        /// Stop keeping the values of individual records. The count, stats and shared items stay.
        /// </summary>
        internal void DropRecords()
        {
            _keepRecords = false;
            _values.Clear();
            _values.TrimExcess();
            _stringStorage.Clear();
            _stringStorage.TrimExcess();
        }

        private void AddValue(XLPivotCacheValue value)
        {
            if (_keepRecords)
                _values.Add(value);

            _count++;
        }

        internal string GetText(XLPivotCacheValue value)
        {
            Debug.Assert(value.Type == XLPivotCacheValueType.String);
            return value.GetText(_stringStorage);
        }

        internal void AllocateCapacity(int recordCount)
        {
            if (_keepRecords)
                _values.Capacity = recordCount;
        }

        internal IEnumerable<XLCellValue> GetCellValues()
        {
            if (!_keepRecords)
                throw new InvalidOperationException("Values of records are not kept, because the pivot cache doesn't save source data.");

            foreach (var value in _values)
            {
                yield return value.GetCellValue(_stringStorage, _sharedItems);
            }
        }

        /// <summary>
        /// Get or add a value to the shared items. Throw, if value is not in items.
        /// </summary>
        /// <returns>Index in shared items.</returns>
        internal int GetOrAddSharedItem(XLCellValue value)
        {
            var sharedItemsIndex = _sharedItems.IndexOf(value);
            if (sharedItemsIndex >= 0)
                return sharedItemsIndex;

            // Not in shared items, make sure it actually is present.
            if (!ContainsRecord(value))
                throw new ArgumentException($"Value '{value}' not among cache field values.");

            _sharedItems.Add(value);

            return _sharedItems.Count - 1;
        }

        /// <summary>
        /// Is among the <c>value</c> among values of the record.
        /// </summary>
        private bool ContainsRecord(XLCellValue value)
        {
            // Without records, nothing beyond the shared items is known. A cache read from the source
            // has every distinct value in its shared items already, so the answer is the same.
            if (!_keepRecords)
                return false;

            for (var index = 0; index < _values.Count; ++index)
            {
                var recordValue = GetValue(index);
                var cacheValue = recordValue.GetCellValue(_stringStorage, _sharedItems);
                if (XLCellValueComparer.OrdinalIgnoreCase.Equals(cacheValue, value))
                    return true;
            }

            return false;
        }

        private void Initialize(ValueSlice valueSlice, int column, Area area)
        {
            // One value per data row is added below, so size the list once instead of letting it
            // double its way up (each doubling past 85 KB is a large object heap allocation).
            if (_keepRecords)
                _values.Capacity = Math.Max(0, area.BottomRow - area.TopRow);

            var uniqueItems = new HashSet<XLCellValue>(XLCellValueComparer.OrdinalIgnoreCase);
            for (var row = area.TopRow + 1; row <= area.BottomRow; ++row)
            {
                var value = valueSlice.GetCellValue(new Point(row, column));

                // Add to shared items first, because value can be an index to shared items.
                if (uniqueItems.Add(value))
                    _sharedItems.Add(value);

                switch (value.Type)
                {
                    case XLDataType.Blank:
                        AddMissing();
                        break;
                    case XLDataType.Boolean:
                        AddBoolean(value.GetBoolean());
                        break;
                    case XLDataType.Number:
                        AddNumber(value.GetNumber());
                        break;
                    case XLDataType.Text:
                        AddString(value.GetText());
                        break;
                    case XLDataType.Error:
                        AddError(value.GetError());
                        break;
                    case XLDataType.DateTime:
                        AddDateTime(value.GetDateTime());
                        break;
                    case XLDataType.TimeSpan:
                        // TimeSpan is represented as datetime in pivot cache, e.g. 14:30 into 1899-12-30T14:30:00
                        var adjustedTimeSpan = DateTime.FromOADate(0).Add(value.GetTimeSpan());
                        AddDateTime(adjustedTimeSpan);
                        break;
                    default:
                        throw new UnreachableException();
                }
            }
        }

        [SuppressMessage("ReSharper", "CompareOfFloatsByEqualityOperator", Justification = "double.IsInteger() in NET7 uses same method.")]
        private void AdjustStats(double number)
        {
            // containsInt is true only if all numbers are integers.
            _containsInteger =
                // First ever number is an integer.
                (!_containsNumber && number == Math.Truncate(number))
                ||
                // Subsequent number is an integer.
                (_containsInteger && number == Math.Truncate(number));
            _containsNumber = true;
            _minValue = _minValue is null ? number : Math.Min(_minValue.Value, number);
            _maxValue = _maxValue is null ? number : Math.Max(_maxValue.Value, number);
        }

        private void AdjustStats(string text)
        {
            _containsString = true;
            _longText = _longText || text.Length > 255;
        }

        private void AdjustStats(DateTime dateTime)
        {
            _containsDate = true;
            var dateTicks = dateTime.Ticks;
            _minDateTicks = _minDateTicks is null ? dateTicks : Math.Min(_minDateTicks.Value, dateTicks);
            _maxDateTicks = _maxDateTicks is null ? dateTicks : Math.Max(_maxDateTicks.Value, dateTicks);
        }
    }
}
