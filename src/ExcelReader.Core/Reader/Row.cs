using System.Runtime.CompilerServices;
using ExcelReader.Core.Reader.Internal;

namespace ExcelReader.Core.Reader
{
    /// <summary>
    /// A single worksheet row, exposed as a zero-allocation view over the reader's underlying buffers.
    /// Only valid for the lifetime of the enumeration that produced it — do not store it past that point.
    /// </summary>
    public readonly ref struct Row
    {
        private readonly ReadOnlySpan<CellDesc> _cells;
        private readonly ReadOnlySpan<byte> _rowValues;
        private readonly ReadOnlySpan<byte> _shared;
        private readonly ReadOnlySpan<byte> _rowBuffer;
        private readonly SharedStringCache? _sharedStringCache;
        private readonly ColumnStringCaches? _contentCache;
        private readonly int _number;

        internal Row(ReadOnlySpan<CellDesc> cells, ReadOnlySpan<byte> rowValues, ReadOnlySpan<byte> shared,
            ReadOnlySpan<byte> rowBuffer = default, SharedStringCache? sharedStringCache = null, ColumnStringCaches? contentCache = null,
            int number = 0)
        {
            _cells = cells;
            _rowValues = rowValues;
            _shared = shared;
            _rowBuffer = rowBuffer;
            _sharedStringCache = sharedStringCache;
            _contentCache = contentCache;
            _number = number;
        }

        // The 1-based row number the sheet itself gives this row, or 0 when the reader does not know it.
        internal int Number => _number;

        /// <summary>One past the highest populated column index, so callers can iterate 0..ColumnCount.</summary>
        public int ColumnCount => _cells.IsEmpty ? 0 : _cells[^1].Column + 1;

        /// <summary>Enumerates only the populated cells in this row, in ascending column order.</summary>
        public RowCellEnumerator Cells => new(_cells, _rowValues, _shared, _rowBuffer, _sharedStringCache, _contentCache);

        internal ReadOnlySpan<CellDesc> Descriptors => _cells;

        // The bytes Cell.Value would return for this row's cell, without building the Cell.
        internal ReadOnlySpan<byte> ValueOf(in CellDesc cell)
        {
            if (cell.Source == CellValueSource.Shared)
            {
                return _shared.Slice(cell.Start, cell.Length);
            }
            if (cell.Source == CellValueSource.RowBuffer)
            {
                return _rowBuffer.Slice(cell.Start, cell.Length);
            }
            return _rowValues.Slice(cell.Start, cell.Length);
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        internal Cell CellAt(int index)
        {
            return _cells[index].ToCell(_rowValues, _shared, _rowBuffer, _sharedStringCache, _contentCache);
        }

        internal ReadOnlySpan<byte> RowValues => _rowValues;

        internal ReadOnlySpan<byte> Shared => _shared;

        internal ReadOnlySpan<byte> RowBuffer => _rowBuffer;

        internal bool IsEmptyRecord =>
            _cells.IsEmpty || (_cells.Length == 1 && _cells[0].Column == 0 && _cells[0].Type == CellType.Empty);

        /// <summary>Gets the cell at the given column index, or an empty cell if the column has no value.</summary>
        public Cell this[int column]
        {
            get
            {
                int i = IndexOf(column);
                if (i < 0)
                {
                    return new Cell(CellType.Empty, default);
                }
                return _cells[i].ToCell(_rowValues, _shared, _rowBuffer, _sharedStringCache, _contentCache);
            }
        }

        internal int IndexOf(int column)
        {
            if ((uint)column < (uint)_cells.Length && _cells[column].Column == column)
            {
                return column;
            }
            int lo = 0, hi = _cells.Length - 1;
            while (lo <= hi)
            {
                int mid = (lo + hi) >> 1;
                int c = _cells[mid].Column;
                if (c == column) { return mid; }
                if (c < column) { lo = mid + 1; }
                else { hi = mid - 1; }
            }
            return -1;
        }

        internal Row Slice(int firstColumn, int lastColumn)
        {
            int start = LowerBound(firstColumn);
            int end = LowerBound(lastColumn + 1);
            return new Row(_cells[start..end], _rowValues, _shared, _rowBuffer, _sharedStringCache, _contentCache, _number);
        }

        private int LowerBound(int column)
        {
            int lo = 0;
            int hi = _cells.Length;
            while (lo < hi)
            {
                int mid = (lo + hi) >> 1;
                if (_cells[mid].Column < column)
                {
                    lo = mid + 1;
                }
                else
                {
                    hi = mid;
                }
            }
            return lo;
        }
    }
}
