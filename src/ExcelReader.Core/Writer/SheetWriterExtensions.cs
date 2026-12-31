using System.Diagnostics.CodeAnalysis;
using ExcelReader.Core.Writer.Internal;
using ExcelReader.Core.Writer.Xlsx;

namespace ExcelReader.Core.Writer
{
    /// <summary>
    /// Convenience methods layered on <see cref="ISheetWriter{TRow}"/>: write a whole collection of
    /// records to a sheet in one call, driving the start-row/write/dispose lifecycle per record.
    /// </summary>
    /// <remarks>
    /// Generic over <c>TRow</c> so callers keep the concrete row writer's full <c>Write</c> overloads
    /// (<see cref="int"/>, <see cref="double"/>, <see cref="DateTime"/>, ...).
    /// </remarks>
    public static class SheetWriterExtensions
    {
        /// <summary>
        /// Writes a header row followed by one row per item in <paramref name="records"/>, the columns
        /// coming from <paramref name="layout"/>. Headers match the names <c>ExcelParser&lt;T&gt;</c> looks
        /// for, so the sheet parses straight back. The sheet stays open; dispose it to end it.
        /// </summary>
        /// <typeparam name="T">The record type being written.</typeparam>
        /// <typeparam name="TRow">The concrete row writer type.</typeparam>
        /// <param name="sheet">The sheet to write to; no row may have been started on it yet.</param>
        /// <param name="records">The records to write, one row each, in enumeration order.</param>
        /// <param name="layout">The columns to write, from <see cref="ExcelRecordLayout"/>.</param>
        /// <param name="ct">A token to cancel the operation between rows.</param>
        public static async ValueTask WriteRecordsAsync<T, TRow>(this ISheetWriter<TRow> sheet, IEnumerable<T> records,
                                                                 ExcelRecordLayout<T> layout,
                                                                 CancellationToken ct = default)
                                                                 where TRow : IRowWriter
        {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(records);
            ArgumentNullException.ThrowIfNull(layout);
            BoundLayout<TRow, T> bound = LayoutBinding.Bind(sheet, layout, firstColumn: 0);
            await WriteHeaderAsync(sheet, bound.Headers, bound.HeaderStyleId, ct).ConfigureAwait(false);
            IStyleBinder? overlay = LayoutBinding.PushOverlay(sheet, bound.ColumnStyleIds, firstColumn: 0);
            try
            {
                await WriteRowsAsync(sheet, records, bound.WriteRow, ct).ConfigureAwait(false);
            }
            finally
            {
                overlay?.PopColumnStyleOverlay();
            }
        }

        private static ValueTask WriteRowsAsync<T, TRow>(ISheetWriter<TRow> sheet, IEnumerable<T> records, Action<TRow, T> writeRow, CancellationToken ct)
            where TRow : IRowWriter
        {
            if (sheet is XlsxSheetWriter xlsx && writeRow is Action<XlsxRowWriter, T> writeXlsxRow)
            {
                return xlsx.WriteRecordsAsync(records, writeXlsxRow, ct);
            }
            return sheet.WriteRecordsAsync(records, writeRow, ct);
        }

        /// <summary>
        /// Writes a header row followed by one row per item produced by <paramref name="records"/>, the
        /// columns coming from <paramref name="layout"/>. The sheet stays open; dispose it to end it.
        /// </summary>
        /// <typeparam name="T">The record type being written.</typeparam>
        /// <typeparam name="TRow">The concrete row writer type.</typeparam>
        /// <param name="sheet">The sheet to write to; no row may have been started on it yet.</param>
        /// <param name="records">The records to write, one row each, in enumeration order.</param>
        /// <param name="layout">The columns to write, from <see cref="ExcelRecordLayout"/>.</param>
        /// <param name="ct">A token to cancel the operation between rows, and passed to the source enumerable.</param>
        public static async ValueTask WriteRecordsAsync<T, TRow>(this ISheetWriter<TRow> sheet,
                                                                 IAsyncEnumerable<T> records, ExcelRecordLayout<T> layout,
                                                                 CancellationToken ct = default)
                                                                 where TRow : IRowWriter
        {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(records);
            ArgumentNullException.ThrowIfNull(layout);
            BoundLayout<TRow, T> bound = LayoutBinding.Bind(sheet, layout, firstColumn: 0);
            await WriteHeaderAsync(sheet, bound.Headers, bound.HeaderStyleId, ct).ConfigureAwait(false);
            IStyleBinder? overlay = LayoutBinding.PushOverlay(sheet, bound.ColumnStyleIds, firstColumn: 0);
            try
            {
                await sheet.WriteRecordsAsync(records, bound.WriteRow, ct).ConfigureAwait(false);
            }
            finally
            {
                overlay?.PopColumnStyleOverlay();
            }
        }

        /// <summary>
        /// Writes <paramref name="records"/> as an Excel table named <paramref name="name"/>: a header row from
        /// <paramref name="layout"/>, then one row per record, then closes the table. The sheet stays open.
        /// </summary>
        /// <typeparam name="T">The record type being written.</typeparam>
        /// <typeparam name="TRow">The concrete row writer type.</typeparam>
        /// <param name="sheet">The XLSX or XLSB sheet to write to.</param>
        /// <param name="records">The records to write, one row each, in enumeration order.</param>
        /// <param name="name">The table name; see <see cref="ITableSheetWriter{TRow}.BeginTable"/>.</param>
        /// <param name="layout">The columns to write, from <see cref="ExcelRecordLayout"/>.</param>
        /// <param name="options">Position and style. Defaults to <see cref="ExcelTableOptions.Default"/>.</param>
        /// <param name="ct">A token to cancel the operation between rows.</param>
        public static async ValueTask WriteTableAsync<T, TRow>(this ITableSheetWriter<TRow> sheet, IEnumerable<T> records,
                                                               string name, ExcelRecordLayout<T> layout,
                                                               ExcelTableOptions? options = null, CancellationToken ct = default)
                                                               where TRow : IRowWriter
        {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(records);
            ArgumentNullException.ThrowIfNull(layout);
            int firstColumn = (options ?? ExcelTableOptions.Default).FirstColumn;
            BoundLayout<TRow, T> bound = LayoutBinding.Bind(sheet, layout, firstColumn);
            await BeginTableAsync(sheet, name, bound, options, ct).ConfigureAwait(false);
            IStyleBinder? overlay = LayoutBinding.PushOverlay(sheet, bound.ColumnStyleIds, firstColumn);
            try
            {
                await sheet.WriteRecordsAsync(records, ShiftToTable(bound.WriteRow, options), ct).ConfigureAwait(false);
            }
            finally
            {
                overlay?.PopColumnStyleOverlay();
            }
            sheet.EndTable();
        }

        /// <summary>
        /// Writes the records produced by <paramref name="records"/> as an Excel table named <paramref name="name"/>,
        /// as <see cref="WriteTableAsync{T, TRow}(ITableSheetWriter{TRow}, IEnumerable{T}, string, ExcelRecordLayout{T}, ExcelTableOptions?, CancellationToken)"/> does.
        /// </summary>
        /// <typeparam name="T">The record type being written.</typeparam>
        /// <typeparam name="TRow">The concrete row writer type.</typeparam>
        /// <param name="sheet">The XLSX or XLSB sheet to write to.</param>
        /// <param name="records">The records to write, one row each, in enumeration order.</param>
        /// <param name="name">The table name; see <see cref="ITableSheetWriter{TRow}.BeginTable"/>.</param>
        /// <param name="layout">The columns to write, from <see cref="ExcelRecordLayout"/>.</param>
        /// <param name="options">Position and style. Defaults to <see cref="ExcelTableOptions.Default"/>.</param>
        /// <param name="ct">A token to cancel the operation between rows, and passed to the source enumerable.</param>
        public static async ValueTask WriteTableAsync<T, TRow>(this ITableSheetWriter<TRow> sheet, IAsyncEnumerable<T> records,
                                                               string name, ExcelRecordLayout<T> layout,
                                                               ExcelTableOptions? options = null, CancellationToken ct = default)
                                                               where TRow : IRowWriter
        {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(records);
            ArgumentNullException.ThrowIfNull(layout);
            int firstColumn = (options ?? ExcelTableOptions.Default).FirstColumn;
            BoundLayout<TRow, T> bound = LayoutBinding.Bind(sheet, layout, firstColumn);
            await BeginTableAsync(sheet, name, bound, options, ct).ConfigureAwait(false);
            IStyleBinder? overlay = LayoutBinding.PushOverlay(sheet, bound.ColumnStyleIds, firstColumn);
            try
            {
                await sheet.WriteRecordsAsync(records, ShiftToTable(bound.WriteRow, options), ct).ConfigureAwait(false);
            }
            finally
            {
                overlay?.PopColumnStyleOverlay();
            }
            sheet.EndTable();
        }

        internal static Action<TRow, T> ShiftToTable<TRow, T>(Action<TRow, T> writeRow, ExcelTableOptions? options)
            where TRow : IRowWriter
        {
            int firstColumn = (options ?? ExcelTableOptions.Default).FirstColumn;
            if (firstColumn == 0)
            {
                return writeRow;
            }
            return (row, item) =>
            {
                row.Skip(firstColumn);
                writeRow(row, item);
            };
        }

        internal static ValueTask BeginTableAsync<TRow, T>(ITableSheetWriter<TRow> sheet, string name, BoundLayout<TRow, T> bound,
                                                           ExcelTableOptions? options, CancellationToken ct)
            where TRow : IRowWriter
        {
            if (bound.HeaderStyleId < 0)
            {
                return sheet.BeginTableAsync(name, bound.Headers, options, ct);
            }
            return ((IStyleBinder)sheet).BeginStyledTableAsync(name, bound.Headers, options, bound.HeaderStyleId, ct);
        }

        internal static async ValueTask WriteHeaderAsync<TRow>(ISheetWriter<TRow> sheet, string[] headers, int headerStyleId, CancellationToken ct)
            where TRow : IRowWriter
        {
            TRow row = await sheet.StartRowAsync(ct).ConfigureAwait(false);
            await using (row.ConfigureAwait(false))
            {
                foreach (string header in headers)
                {
                    if (headerStyleId >= 0)
                    {
                        row.Style(headerStyleId);
                    }
                    row.Write(header);
                }
            }
        }

        /// <summary>
        /// Writes one row per item in <paramref name="records"/>, calling <paramref name="writeRow"/>
        /// for each to populate that row's cells.
        /// </summary>
        /// <typeparam name="T">The record type being written.</typeparam>
        /// <typeparam name="TRow">The concrete row writer type.</typeparam>
        /// <param name="sheet">The sheet to write rows to.</param>
        /// <param name="records">The records to write, one row each, in enumeration order.</param>
        /// <param name="writeRow">Populates a row's cells from a single record.</param>
        /// <param name="ct">A token to cancel the operation between rows.</param>
        public static async ValueTask WriteRecordsAsync<T, TRow>(this ISheetWriter<TRow> sheet, IEnumerable<T> records,
                                                                 Action<TRow, T> writeRow,
                                                                 CancellationToken ct = default)
                                                                 where TRow : IRowWriter
        {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(records);
            ArgumentNullException.ThrowIfNull(writeRow);
            foreach (T record in records)
            {
                ct.ThrowIfCancellationRequested();
                TRow row = await sheet.StartRowAsync(ct).ConfigureAwait(false);
                try
                {
                    writeRow(row, record);
                }
                catch
                {
                    // A row left open makes the sheet's Dispose throw in place of this failure.
                    await FailureCleanup.DisposeAsync(row).ConfigureAwait(false);
                    throw;
                }
                await row.DisposeAsync().ConfigureAwait(false);
            }
        }

        /// <summary>
        /// Writes one row per item produced by <paramref name="records"/>, calling <paramref name="writeRow"/>
        /// for each to populate that row's cells.
        /// </summary>
        /// <typeparam name="T">The record type being written.</typeparam>
        /// <typeparam name="TRow">The concrete row writer type.</typeparam>
        /// <param name="sheet">The sheet to write rows to.</param>
        /// <param name="records">The records to write, one row each, in enumeration order.</param>
        /// <param name="writeRow">Populates a row's cells from a single record.</param>
        /// <param name="ct">A token to cancel the operation between rows, and passed to the source enumerable.</param>
        public static async ValueTask WriteRecordsAsync<T, TRow>(this ISheetWriter<TRow> sheet,
                                                                 IAsyncEnumerable<T> records, Action<TRow, T> writeRow,
                                                                 CancellationToken ct = default)
                                                                 where TRow : IRowWriter
        {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(records);
            ArgumentNullException.ThrowIfNull(writeRow);
            await foreach (T record in records.WithCancellation(ct).ConfigureAwait(false))
            {
                TRow row = await sheet.StartRowAsync(ct).ConfigureAwait(false);
                try
                {
                    writeRow(row, record);
                }
                catch
                {
                    await FailureCleanup.DisposeAsync(row).ConfigureAwait(false);
                    throw;
                }
                await row.DisposeAsync().ConfigureAwait(false);
            }
        }

        /// <summary>
        /// Writes one row per item in <paramref name="records"/> to an <see cref="XlsxSheetWriter"/> using
        /// its synchronous fast path, calling <paramref name="writeRow"/> for each to populate that row's
        /// cells. Behaviorally equivalent to the generic <see cref="ISheetWriter{TRow}"/> overload, but
        /// resolved in preference to it when the caller's static sheet type is <see cref="XlsxSheetWriter"/>
        /// — e.g. plain <see cref="IEnumerable{T}"/> sources, which are the overwhelming majority.
        /// </summary>
        /// <remarks>
        /// Safe because <see cref="XlsxSheetWriter"/>/<see cref="XlsxRowWriter"/> row buffering only ever
        /// touches the destination stream on the rare buffer-threshold flush (<c>EndBufferedRow</c>,
        /// already synchronous), so this overload skips the per-row <see cref="ValueTask"/>/async-disposable
        /// machinery entirely.
        /// </remarks>
        /// <typeparam name="T">The record type being written.</typeparam>
        /// <param name="sheet">The sheet to write rows to.</param>
        /// <param name="records">The records to write, one row each, in enumeration order.</param>
        /// <param name="writeRow">Populates a row's cells from a single record.</param>
        /// <param name="ct">A token to cancel the operation between rows.</param>
        [SuppressMessage("Reliability", "CA1849:Call async methods when in an async method",
            Justification = "Deliberately using XlsxSheetWriter/XlsxRowWriter's synchronous fast path — see the <remarks> above.")]
        public static async ValueTask WriteRecordsAsync<T>(this XlsxSheetWriter sheet, IEnumerable<T> records,
                                                            Action<XlsxRowWriter, T> writeRow, CancellationToken ct = default)
        {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(records);
            ArgumentNullException.ThrowIfNull(writeRow);
            await sheet.EnsureStartedAsync(ct).ConfigureAwait(false);
            foreach (T record in records)
            {
                ct.ThrowIfCancellationRequested();
                XlsxRowWriter row = sheet.StartRow();
                try
                {
                    writeRow(row, record);
                }
                catch
                {
                    FailureCleanup.Dispose(row);
                    throw;
                }
                row.Dispose();
            }
        }
    }
}
