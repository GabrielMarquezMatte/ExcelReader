using System.Globalization;
using System.Runtime.CompilerServices;
using ExcelReader.Core.Reader;
using ExcelReader.Core.Reader.Internal;

namespace ExcelReader.Core.Parser.Internal
{
    /// <summary>Readers that take a date or number cell as the built-in ones do, and any other cell only in the listed formats.</summary>
    internal static class ExactFormats
    {
        private delegate bool TextParser<TValue>(ReadOnlySpan<char> text, string[] formats, IFormatProvider provider, out TValue value);

        internal static string[] Validated(string[] formats, string parameterName)
        {
            ArgumentNullException.ThrowIfNull(formats, parameterName);
            if (formats.Length == 0 || formats.Any(string.IsNullOrEmpty))
            {
                throw new ArgumentException("List at least one format, none of them null or empty.", parameterName);
            }
            return [.. formats];
        }

        internal static ExcelCellReader<DateTime> DateTimeReader(string[] formats)
        {
            return Reader<DateTime>(formats, ColumnParserFactory.ReadDateTimeAuto, static (text, accepted, provider, out value) =>
                DateTime.TryParseExact(text, accepted, provider, DateTimeStyles.AdjustToUniversal, out value));
        }

        internal static ExcelCellReader<DateOnly> DateOnlyReader(string[] formats)
        {
            return Reader<DateOnly>(formats, ColumnParserFactory.ReadDateOnlyAuto, static (text, accepted, provider, out value) =>
                DateOnly.TryParseExact(text, accepted, provider, DateTimeStyles.None, out value));
        }

        internal static ExcelCellReader<TimeOnly> TimeOnlyReader(string[] formats)
        {
            return Reader<TimeOnly>(formats, ColumnParserFactory.ReadTimeOnlyAuto, static (text, accepted, provider, out value) =>
                TimeOnly.TryParseExact(text, accepted, provider, DateTimeStyles.None, out value));
        }

        private static ExcelCellReader<TValue> Reader<TValue>(string[] formats, ExcelCellReader<TValue> readStored, TextParser<TValue> parseText)
        {
            return (in cell, in context, out value) =>
            {
                if (cell.Type is CellType.Number or CellType.Date)
                {
                    return readStored(in cell, in context, out value);
                }
                return TryParse(in cell, context.FormatProvider, formats, parseText, out value);
            };
        }

        [SkipLocalsInit]
        private static bool TryParse<TValue>(in Cell cell, IFormatProvider provider, string[] formats, TextParser<TValue> parseText, out TValue value)
        {
            Span<char> stack = stackalloc char[Utf8Text.StackChars];
            ReadOnlySpan<char> chars = Utf8Text.Decode(cell.Value, stack, out char[]? rented);
            try
            {
                return parseText(chars, formats, provider, out value);
            }
            finally
            {
                Utf8Text.Release(rented);
            }
        }
    }
}
