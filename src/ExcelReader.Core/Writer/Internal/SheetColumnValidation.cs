namespace ExcelReader.Core.Writer.Internal
{
    internal static class SheetColumnValidation
    {
        // Excel's widest column; BIFF8 stores the width in 16 bits as 256ths of a character.
        private const double MaxColumnWidth = 255;

        // The stored width, padding included, that Excel shows as its default 8.43 characters.
        internal const double DefaultColumnWidth = 9.140625;

        // Excel's tallest row, in points; every format stores the height in twips (1/20 point).
        private const double MaxRowHeight = 409;

        internal static void SetColumnStyle(
            ref Dictionary<int, int>? columnStyles, int columnIndex, int styleId, int styleCount, int maxColumns,
            WriterState state, object writer)
        {
            ArgumentOutOfRangeException.ThrowIfNegative(columnIndex);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(columnIndex, maxColumns);
            ArgumentOutOfRangeException.ThrowIfNegative(styleId);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(styleId, styleCount);
            RequireNotStarted(state, writer);
            columnStyles ??= [];
            columnStyles[columnIndex] = styleId;
        }

        internal static void SetColumnWidth(
            ref Dictionary<int, double>? columnWidths, int columnIndex, double width, int maxColumns,
            WriterState state, object writer)
        {
            ArgumentOutOfRangeException.ThrowIfNegative(columnIndex);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(columnIndex, maxColumns);
            ValidateWidth(width, nameof(width));
            RequireNotStarted(state, writer);
            columnWidths ??= [];
            columnWidths[columnIndex] = width;
        }

        internal static void ValidateWidth(double width, string parameterName)
        {
            if (!(width >= 0 && width <= MaxColumnWidth))
            {
                throw new ArgumentOutOfRangeException(parameterName, width, $"A column width must be 0 to {MaxColumnWidth} characters.");
            }
        }

        internal static int RowHeightTwips(double height)
        {
            if (!(height > 0 && height <= MaxRowHeight))
            {
                throw new ArgumentOutOfRangeException(nameof(height), height, $"A row height must be greater than 0 and at most {MaxRowHeight} points.");
            }
            return Math.Max(1, (int)Math.Round(height * 20));
        }

        // Styles are frozen once the first row starts, so cells read this array instead of the dictionary.
        internal static int[]? StyleLookup(Dictionary<int, int>? columnStyles)
        {
            if (columnStyles is null)
            {
                return null;
            }
            int[] lookup = new int[columnStyles.Keys.Max() + 1];
            foreach ((int columnIndex, int styleId) in columnStyles)
            {
                lookup[columnIndex] = styleId;
            }
            return lookup;
        }

        // Entries below 0 keep the column's own style; merge lets a column number format survive a style without one.
        internal static int[] Overlay(int[]? lookup, ReadOnlySpan<int> styleIds, int firstColumn, Func<int, int, int> merge)
        {
            int length = Math.Max(lookup?.Length ?? 0, firstColumn + styleIds.Length);
            int[] overlaid = new int[length];
            lookup?.CopyTo(overlaid, 0);
            for (int i = 0; i < styleIds.Length; i++)
            {
                if (styleIds[i] >= 0)
                {
                    overlaid[firstColumn + i] = merge(styleIds[i], StyleAt(lookup, firstColumn + i));
                }
            }
            return overlaid;
        }

        internal static int StyleAt(int[]? lookup, int columnIndex)
        {
            return lookup is not null && (uint)columnIndex < (uint)lookup.Length ? lookup[columnIndex] : 0;
        }

        internal static SortedSet<int> Columns(Dictionary<int, int>? columnStyles, Dictionary<int, double>? columnWidths)
        {
            var columns = new SortedSet<int>();
            if (columnStyles is not null)
            {
                columns.UnionWith(columnStyles.Keys);
            }
            if (columnWidths is not null)
            {
                columns.UnionWith(columnWidths.Keys);
            }
            return columns;
        }

        private static void RequireNotStarted(WriterState state, object writer)
        {
            RequireNotStarted(state, writer, $"{nameof(SetColumnStyle)}/{nameof(SetColumnWidth)}");
        }

        internal static void RequireNotStarted(WriterState state, object writer, string member)
        {
            WriterStateGuard.ThrowIfEnded(state, writer);
            if (state != WriterState.Created)
            {
                throw new InvalidOperationException($"{member} must be called before the first row is started.");
            }
        }
    }
}
