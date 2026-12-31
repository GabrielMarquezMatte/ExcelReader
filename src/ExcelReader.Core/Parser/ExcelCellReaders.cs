using System.Diagnostics.CodeAnalysis;
using ExcelReader.Core.Parser.Internal;
using ExcelReader.Core.Reader;

namespace ExcelReader.Core.Parser
{
    /// <summary>
    /// The built-in cell readers <c>ExcelParser&lt;T&gt;</c>'s reflection path already uses, exposed as
    /// <see cref="ExcelCellReader{TValue}"/> instances for a source-generated or hand-written
    /// <see cref="ExcelRowMapBuilder{T}"/> map to plug into <see cref="ExcelRowMapBuilder{T}.Property{TValue}"/>
    /// without duplicating the conversion logic.
    /// </summary>
    public static class ExcelCellReaders
    {
        /// <summary>Reads a cell as text.</summary>
        [SuppressMessage("Naming", "CA1720:Identifier contains type name",
            Justification = "Matches the property type it reads, mirroring the other members of this class (Bool, DateTimeSerial, ...).")]
        public static readonly ExcelCellReader<string> String = ReadString;

        /// <summary>Reads a cell as <c>"1"</c>/<c>"0"</c> or <c>"true"</c>/<c>"false"</c> (case-insensitive).</summary>
        public static readonly ExcelCellReader<bool> Bool = ColumnParserFactory.ReadBool;

        /// <summary>Reads a cell as an Excel date/time serial number.</summary>
        public static readonly ExcelCellReader<DateTime> DateTimeSerial = ColumnParserFactory.ReadDateTime;

        /// <summary>Reads a cell as date/time text (ISO or culture format) rather than a serial number — the only option for CSV, which has no serial date form.</summary>
        public static readonly ExcelCellReader<DateTime> DateTimeText = ColumnParserFactory.ReadTextDateTime;

        /// <summary>
        /// Reads a cell as an Excel date/time serial number, falling back to date/time text when the
        /// cell isn't numeric. Used where a single map has to work for both a serial-number source
        /// (XLSX/XLSB/XLS) and CSV (which has no serial date form and writes ISO text instead) — see
        /// <see cref="ExcelParser.Generated{T}"/>, which builds one map for every
        /// reader. The cost: a CSV cell that is only digits (e.g. an Excel serial typed as plain text)
        /// is read as a serial number, not as date text — there is no way to tell those two apart from
        /// the cell alone.
        /// </summary>
        public static readonly ExcelCellReader<DateTime> DateTimeAuto = ColumnParserFactory.ReadDateTimeAuto;

        /// <summary>Reads a cell as an Excel date serial number, truncated to its date component.</summary>
        public static readonly ExcelCellReader<DateOnly> DateOnlySerial = ColumnParserFactory.ReadDateOnly;

        /// <summary>Reads a cell as date-only text rather than a serial number — the only option for CSV.</summary>
        public static readonly ExcelCellReader<DateOnly> DateOnlyText = ColumnParserFactory.ReadTextDateOnly;

        /// <summary>Reads a cell as an Excel date serial number, falling back to date-only text when the cell isn't numeric — the <see cref="DateOnly"/> counterpart of <see cref="DateTimeAuto"/>, same trade-off.</summary>
        public static readonly ExcelCellReader<DateOnly> DateOnlyAuto = ColumnParserFactory.ReadDateOnlyAuto;

        /// <summary>Reads a cell as an Excel time-of-day serial number (the fractional part of a day).</summary>
        public static readonly ExcelCellReader<TimeOnly> TimeOnlySerial = ColumnParserFactory.ReadTimeOnly;

        /// <summary>Reads a cell as time-only text rather than a serial number — the only option for CSV.</summary>
        public static readonly ExcelCellReader<TimeOnly> TimeOnlyText = ColumnParserFactory.ReadTextTimeOnly;

        /// <summary>Reads a cell as an Excel time-of-day serial number, falling back to time-only text when the cell isn't numeric — the <see cref="TimeOnly"/> counterpart of <see cref="DateTimeAuto"/>, same trade-off.</summary>
        public static readonly ExcelCellReader<TimeOnly> TimeOnlyAuto = ReadTimeOnlyAuto;


        /// <summary>
        /// Creates a reader that takes a date or number cell as <see cref="DateTimeAuto"/> does and any other cell only
        /// when its text matches one of <paramref name="formats"/>: what <see cref="ExcelFormatAttribute"/> binds.
        /// </summary>
        /// <param name="formats">The accepted formats, at least one, read with <see cref="ExcelParserOptions.Culture"/>.</param>
        /// <returns>The reader. Create it once per column, not per row.</returns>
        /// <exception cref="ArgumentNullException"><paramref name="formats"/> is <see langword="null"/>.</exception>
        /// <exception cref="ArgumentException"><paramref name="formats"/> is empty, or one of them is null or empty.</exception>
        public static ExcelCellReader<DateTime> DateTimeExact(params string[] formats)
        {
            return ExactFormats.DateTimeReader(ExactFormats.Validated(formats, nameof(formats)));
        }

        /// <summary>The <see cref="DateOnly"/> counterpart of <see cref="DateTimeExact"/>.</summary>
        /// <param name="formats">The accepted formats, at least one, read with <see cref="ExcelParserOptions.Culture"/>.</param>
        /// <returns>The reader. Create it once per column, not per row.</returns>
        /// <exception cref="ArgumentNullException"><paramref name="formats"/> is <see langword="null"/>.</exception>
        /// <exception cref="ArgumentException"><paramref name="formats"/> is empty, or one of them is null or empty.</exception>
        public static ExcelCellReader<DateOnly> DateOnlyExact(params string[] formats)
        {
            return ExactFormats.DateOnlyReader(ExactFormats.Validated(formats, nameof(formats)));
        }

        /// <summary>The <see cref="TimeOnly"/> counterpart of <see cref="DateTimeExact"/>.</summary>
        /// <param name="formats">The accepted formats, at least one, read with <see cref="ExcelParserOptions.Culture"/>.</param>
        /// <returns>The reader. Create it once per column, not per row.</returns>
        /// <exception cref="ArgumentNullException"><paramref name="formats"/> is <see langword="null"/>.</exception>
        /// <exception cref="ArgumentException"><paramref name="formats"/> is empty, or one of them is null or empty.</exception>
        public static ExcelCellReader<TimeOnly> TimeOnlyExact(params string[] formats)
        {
            return ExactFormats.TimeOnlyReader(ExactFormats.Validated(formats, nameof(formats)));
        }

        private static bool ReadString(in Cell cell, in ExcelRowContext context, out string value)
        {
            value = cell.GetString();
            return true;
        }

        private static bool ReadTimeOnlyAuto(in Cell cell, in ExcelRowContext context, out TimeOnly value)
        {
            return ColumnParserFactory.ReadTimeOnlyAuto(in cell, in context, out value);
        }

        /// <summary>
        /// Reads a cell as any type <see cref="Cell.TryParse{T}"/> supports: every integral type,
        /// <see cref="float"/>/<see cref="double"/>/<see cref="decimal"/>, and
        /// <see cref="Guid"/>.
        /// </summary>
        /// <typeparam name="TValue">The value type to parse.</typeparam>
        public static bool Parsable<TValue>(in Cell cell, in ExcelRowContext context, [MaybeNullWhen(false)] out TValue value)
            where TValue : IUtf8SpanParsable<TValue>
        {
            return cell.TryParse(context.FormatProvider, out value);
        }

        /// <summary>
        /// Reads a cell by decoding its text and calling <see cref="ISpanParsable{TSelf}.TryParse(ReadOnlySpan{char}, IFormatProvider?, out TSelf)"/>,
        /// for types such as <see cref="TimeSpan"/> and <see cref="DateTimeOffset"/> that have no UTF-8 parser.
        /// </summary>
        /// <typeparam name="TValue">The value type to parse.</typeparam>
        public static bool SpanParsable<TValue>(in Cell cell, in ExcelRowContext context, [MaybeNullWhen(false)] out TValue value)
            where TValue : ISpanParsable<TValue>
        {
            return ColumnParserFactory.TryParseSpanParsable(in cell, context.FormatProvider, out value);
        }

        /// <summary>Reads a cell's raw UTF-8 bytes without allocating. The span aliases the reader's buffer and is valid only until the reader advances.</summary>
        public static bool Utf8(scoped in Cell cell, scoped in ExcelRowContext context, out ReadOnlySpan<byte> value)
        {
            value = cell.Value;
            return true;
        }

        /// <summary>Reads a cell as an enum, by its declared value name (case-insensitive) or its underlying numeric value.</summary>
        /// <typeparam name="TEnum">The enum type to parse.</typeparam>
        public static bool Enum<TEnum>(in Cell cell, in ExcelRowContext context, out TEnum value)
            where TEnum : struct, Enum
        {
            return ColumnParserFactory.TryParseEnum(in cell, out value);
        }
    }
}
