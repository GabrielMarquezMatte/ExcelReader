using ExcelReader.Core.Parser.Internal;
using ExcelReader.Core.Reader;
using ExcelReader.Core.Reader.Csv;

namespace ExcelReader.Core.Parser.ParallelCsv
{
    internal static class MappedProjection<TState, TModel>
        where TModel : allows ref struct
    {
        private const int StackallocLimit = 256;

        private static bool Ignored(Row row, ColumnBinding<TModel>[] bindings, bool skipEmptyRows)
        {
            return row.IsEmptyRecord || (skipEmptyRows && !SparseRowProjection.HasBoundValue(in row, bindings));
        }

        private static int SheetOrCounted(Row row, int counted)
        {
            return row.Number > 0 ? row.Number : counted;
        }

        internal static RowAction<TState> Bind(
            ExcelParser<TModel> parser, TypeMapInfo<TModel> info, bool isDate1904, Row header, int headerRow, bool sequential, ModelSink<TState, TModel> sink)
        {
            ExcelParserOptions config = parser.Config;
            ColumnBinding<TModel>[] bindings;
            int requireValueCount;
            if (info.IsIndexBased)
            {
                bindings = info.IndexBindings;
                requireValueCount = bindings.Count(static b => b.RequireValue);
            }
            else
            {
                bindings = SparseRowProjection.BuildColumnMap(in header, info, config.ColumnNameComparer, config.HeaderNormalization, out requireValueCount);
            }
            bool track = requireValueCount > 0;
            ExcelRowContext context = new() { IsDate1904 = isDate1904, FormatProvider = config.Culture };
            bool throwOnParseFailure = config.ThrowOnParseFailure;
            int rowNumber = headerRow;
            bool skipEmptyRows = config.SkipEmptyRows;

            void Plain(ref TState state, Row row)
            {
                if (Ignored(row, bindings, skipEmptyRows))
                {
                    return;
                }
                TModel model = info.CreateInstance();
                info.SetRowNumber(ref model, row.Number);
                SparseRowProjection.ParseRow(in row, bindings, default, false, in context, throwOnParseFailure, row.Number, ref model);
                sink(ref state, model);
            }

            void PlainNumbered(ref TState state, Row row)
            {
                int current = SheetOrCounted(row, ++rowNumber);
                if (Ignored(row, bindings, skipEmptyRows))
                {
                    return;
                }
                TModel model = info.CreateInstance();
                info.SetRowNumber(ref model, current);
                SparseRowProjection.ParseRow(in row, bindings, default, false, in context, throwOnParseFailure, current, ref model);
                sink(ref state, model);
            }

            void Tracked(ref TState state, Row row)
            {
                if (Ignored(row, bindings, skipEmptyRows))
                {
                    return;
                }
                TModel model = info.CreateInstance();
                info.SetRowNumber(ref model, row.Number);
                if (bindings.Length <= StackallocLimit)
                {
                    Span<bool> seen = stackalloc bool[bindings.Length];
                    SparseRowProjection.ParseRow(in row, bindings, seen, true, in context, throwOnParseFailure, row.Number, ref model);
                }
                else
                {
                    SparseRowProjection.ParseRow(in row, bindings, new bool[bindings.Length], true, in context, throwOnParseFailure, row.Number, ref model);
                }
                sink(ref state, model);
            }

            void TrackedNumbered(ref TState state, Row row)
            {
                int current = SheetOrCounted(row, ++rowNumber);
                if (Ignored(row, bindings, skipEmptyRows))
                {
                    return;
                }
                TModel model = info.CreateInstance();
                info.SetRowNumber(ref model, current);
                if (bindings.Length <= StackallocLimit)
                {
                    Span<bool> seen = stackalloc bool[bindings.Length];
                    SparseRowProjection.ParseRow(in row, bindings, seen, true, in context, throwOnParseFailure, current, ref model);
                }
                else
                {
                    SparseRowProjection.ParseRow(in row, bindings, new bool[bindings.Length], true, in context, throwOnParseFailure, current, ref model);
                }
                sink(ref state, model);
            }

            if (track)
            {
                return sequential ? TrackedNumbered : Tracked;
            }
            return sequential ? PlainNumbered : Plain;
        }
    }
}
