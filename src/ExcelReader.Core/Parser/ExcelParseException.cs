using System.Diagnostics.CodeAnalysis;
using System.Globalization;

namespace ExcelReader.Core.Parser
{
    /// <summary>
    /// Thrown when a bound column's cell is non-empty but fails to parse into the target property type
    /// and the parser is configured to throw on parse failures (rather than silently keep the property
    /// at its default). See <see cref="ExcelParserOptions.ThrowOnParseFailure"/>.
    /// </summary>
    /// <remarks>
    /// A parse failure on an <c>[ExcelRequired]</c> column always surfaces as a missing-required-value
    /// error instead, regardless of <see cref="ExcelParserOptions.ThrowOnParseFailure"/>, since the column
    /// has no usable value either way.
    /// </remarks>
    public sealed class ExcelParseException : Exception
    {
        /// <summary>Creates an exception with no message.</summary>
        [ExcludeFromCodeCoverage]
        public ExcelParseException()
        {
        }

        /// <summary>Creates an exception with the given message.</summary>
        [ExcludeFromCodeCoverage]
        public ExcelParseException(string message)
            : base(message)
        {
        }

        /// <summary>Creates an exception with the given message and inner exception.</summary>
        [ExcludeFromCodeCoverage]
        public ExcelParseException(string message, Exception innerException)
            : base(message, innerException)
        {
        }

        /// <summary>Creates an exception describing the row, column, and raw value that failed to parse.</summary>
        public ExcelParseException(int row, string columnName, string rawValue)
            : base(string.Create(CultureInfo.InvariantCulture,
                $"Failed to parse column '{columnName}' in row {row}: '{rawValue}'."))
        {
            Row = row;
            ColumnName = columnName;
            RawValue = rawValue;
        }

        /// <summary>Creates an exception describing a required column that has no value in a given row.</summary>
        public ExcelParseException(int row, string columnName)
            : base(string.Create(CultureInfo.InvariantCulture,
                $"Required column '{columnName}' has no value in row {row}."))
        {
            Row = row;
            ColumnName = columnName;
        }

        /// <summary>Creates an exception describing required column(s) missing from the header row.</summary>
        public ExcelParseException(IReadOnlyList<string> missingColumnNames)
            : base($"Required column(s) not found in the header row: {string.Join(", ", missingColumnNames)}.")
        {
            ColumnName = string.Join(", ", missingColumnNames);
        }

        /// <summary>The 1-based number of the row where the parse failure occurred.</summary>
        /// <remarks>
        /// For XLSX and XLSB this is the sheet's own row number, the one Excel shows: a row left completely
        /// empty above the failing one still counts, even though the file stores nothing for it. CSV and XLS
        /// readers do not know that number, and give the position of the record instead, counting from 1 at
        /// the first record (or row) of the input. 0 when the failure is not tied to a row, as for a required
        /// column missing from the header.
        /// </remarks>
        public int Row { get; }
        /// <summary>The name of the column whose value failed to parse.</summary>
        public string ColumnName { get; } = string.Empty;
        /// <summary>The raw cell text that could not be parsed.</summary>
        public string RawValue { get; } = string.Empty;
    }
}
