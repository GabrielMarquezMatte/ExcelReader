using System.Runtime.InteropServices;
using ExcelReader.Core.Writer.Internal;

namespace ExcelReader.Core.Writer
{
    /// <summary>
    /// Accumulates a property-to-column write plan for <typeparamref name="T"/>, fed either by the
    /// source generator (feature A) or by a hand-written <see cref="IExcelRecordMap{T}"/> implementation.
    /// The write-side counterpart to <see cref="Parser.ExcelRowMapBuilder{T}"/>.
    /// </summary>
    /// <typeparam name="T">The record type being mapped.</typeparam>
    /// <typeparam name="TRow">
    /// The concrete row writer the columns write through. A type parameter rather than
    /// <see cref="IRowWriter"/> so each column action compiles against that sealed class and its cell
    /// writes resolve to it directly instead of dispatching through the interface once per cell — the
    /// same trade <c>RecordColumns{T}.Plan{TRow}</c> makes on the reflection side. The cost is one
    /// plan per (<typeparamref name="T"/>, <typeparamref name="TRow"/>) pair instead of one per
    /// <typeparamref name="T"/>: a record written to three formats configures its map three times.
    /// </typeparam>
    public sealed class ExcelRecordMapBuilder<T, TRow>
        where T : allows ref struct
        where TRow : IRowWriter
    {
        private readonly List<string> _headers = [];
        private readonly List<Action<TRow, T>> _writers = [];
        private List<CellStyle?>? _styles;
        private List<double?>? _widths;

        /// <summary>Adds a column: its header text, and how to write one record's value for it.</summary>
        /// <param name="header">The column's header text.</param>
        /// <param name="write">Writes exactly one cell for <paramref name="header"/>'s column, from a record.</param>
        /// <returns>This builder, for chaining.</returns>
        public ExcelRecordMapBuilder<T, TRow> Column(string header, Action<TRow, T> write)
        {
            return Column(header, write, style: null, width: null);
        }

        /// <summary>Adds a column whose data cells are written in <paramref name="style"/>; the header cell is left alone.</summary>
        /// <param name="header">The column's header text.</param>
        /// <param name="write">Writes exactly one cell for <paramref name="header"/>'s column, from a record.</param>
        /// <param name="style">The style of the column's data cells; it replaces any column or row style on them.</param>
        /// <returns>This builder, for chaining.</returns>
        /// <exception cref="ArgumentException">A value of <paramref name="style"/> is out of range.</exception>
        public ExcelRecordMapBuilder<T, TRow> Column(string header, Action<TRow, T> write, CellStyle style)
        {
            return Column(header, write, style, width: null);
        }

        /// <summary>Adds a column with an optional style for its data cells and an optional width.</summary>
        /// <param name="header">The column's header text.</param>
        /// <param name="write">Writes exactly one cell for <paramref name="header"/>'s column, from a record.</param>
        /// <param name="style">The style of the column's data cells, which replaces any column or row style on them; <see langword="null"/> for none.</param>
        /// <param name="width">The column's width in characters (0 to 255), set as <see cref="ISheetWriter{TRow}.SetColumnWidth"/> does before the header row is written; <see langword="null"/> leaves the width alone.</param>
        /// <returns>This builder, for chaining.</returns>
        /// <exception cref="ArgumentException">A value of <paramref name="style"/>, or <paramref name="width"/>, is out of range.</exception>
        public ExcelRecordMapBuilder<T, TRow> Column(string header, Action<TRow, T> write, CellStyle? style, double? width)
        {
            ArgumentNullException.ThrowIfNull(header);
            ArgumentNullException.ThrowIfNull(write);
            if (style is { } cellStyle)
            {
                CellStyleValidation.Validate(in cellStyle, nameof(style));
                _styles ??= [.. new CellStyle?[_headers.Count]];
            }
            if (width is { } characters)
            {
                SheetColumnValidation.ValidateWidth(characters, nameof(width));
                _widths ??= [.. new double?[_headers.Count]];
            }
            _headers.Add(header);
            _writers.Add(write);
            _styles?.Add(style);
            _widths?.Add(width);
            return this;
        }

        internal CellStyle?[]? Styles()
        {
            return _styles?.ToArray();
        }

        internal double?[]? Widths()
        {
            return _widths?.ToArray();
        }

        internal string[] Headers()
        {
            return [.. _headers];
        }

        internal void WriteRow(TRow row, T record)
        {
            foreach (ref readonly Action<TRow, T> write in CollectionsMarshal.AsSpan(_writers))
            {
                write(row, record);
            }
        }
    }
}
