using System.Globalization;
using ExcelReader.Core.Parser.Internal;

namespace ExcelReader.Core.Parser
{
    /// <summary>
    /// Options controlling how <see cref="ExcelParser{T}"/> locates the header row, matches header
    /// text to bound properties, and handles cells that fail to parse.
    /// </summary>
    public sealed class ExcelParserOptions
    {
        /// <summary>Gets the 1-based row number that contains column headers. Defaults to <c>1</c>.</summary>
        public int HeaderRow { get; init; } = 1;

        /// <summary>Gets the comparer used to match header text to the names bound by property attributes. Defaults to <see cref="StringComparer.OrdinalIgnoreCase"/>.</summary>
        public StringComparer ColumnNameComparer { get; init; } = StringComparer.OrdinalIgnoreCase;

        /// <summary>Gets how header text is normalized before it is compared against bound property names. Defaults to <see cref="HeaderNormalization.Trim"/>.</summary>
        public HeaderNormalization HeaderNormalization { get; init; } = HeaderNormalization.Trim;

        /// <summary>
        /// Gets the culture used when parsing text cells (CSV fields, XLSX/XLSB/XLS strings) as numbers or
        /// <see cref="Guid"/> (e.g. pt-BR "1.234,56"). Numeric and date cells stored by the workbook are
        /// always read invariantly and ignore this setting.
        /// Defaults to <see cref="CultureInfo.InvariantCulture"/>.
        /// </summary>
        public CultureInfo Culture { get; init; } = CultureInfo.InvariantCulture;

        /// <summary>
        /// Gets whether a non-empty cell that fails to parse into its bound property's type throws
        /// <c>ExcelParseException</c> instead of silently leaving the property at its default. Defaults to
        /// <see langword="false"/>. Independent of <c>[ExcelRequired]</c>, which always throws on a failed
        /// parse of a required column regardless of this flag.
        /// </summary>
        public bool ThrowOnParseFailure { get; init; }

        /// <summary>
        /// Gets a callback that receives every non-empty cell that fails to parse into its bound property, so a caller
        /// can tell it from an empty cell and refuse the row. Defaults to <see langword="null"/>.
        /// </summary>
        /// <remarks>
        /// <para>
        /// It runs while the row's model is built, so a row's failures arrive after the previous row was handed over and
        /// before this one is. Collect them in a list, and clear it once the row is handled. It is called before
        /// <see cref="ThrowOnParseFailure"/> or <c>[ExcelRequired]</c> throws; a required column needs
        /// <see cref="ExcelRequiredAttribute.AllowEmpty"/> for the read to go on past a bad value.
        /// </para>
        /// <para>
        /// The parallel reads of <c>SheetParallel</c> reject a parser that sets it, since they build rows out of order.
        /// </para>
        /// </remarks>
        public Action<ExcelParseFailure>? OnParseFailure { get; init; }

        /// <summary>
        /// Gets whether a data row in which no bound column holds a value is skipped instead of yielded, as a
        /// hand-edited sheet with formatted-only rows needs. Values in unbound columns do not keep a row. A skipped
        /// row still counts toward the row numbers in <c>ExcelParseException</c>. Defaults to <see langword="false"/>.
        /// </summary>
        public bool SkipEmptyRows { get; init; }

        internal ParseFailurePolicy FailurePolicy => new(ThrowOnParseFailure, OnParseFailure);
    }
}
