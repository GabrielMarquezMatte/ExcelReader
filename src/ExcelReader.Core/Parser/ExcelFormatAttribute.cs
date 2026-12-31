using ExcelReader.Core.Parser.Internal;

namespace ExcelReader.Core.Parser
{
    /// <summary>
    /// Restricts the text a <see cref="DateTime"/>, <see cref="DateOnly"/> or <see cref="TimeOnly"/> property
    /// accepts to the listed formats. Without it, date text is parsed permissively by
    /// <see cref="ExcelParserOptions.Culture"/>, which completes a partial date such as <c>02/03</c>.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A date or number cell of a workbook is read as it is without the attribute. Any other cell, which includes
    /// every CSV field, must match one of the formats exactly: surrounding spaces, or a serial number stored as
    /// text, fail to parse.
    /// </para>
    /// <para>
    /// The formats are .NET custom or standard date and time formats, read with <see cref="ExcelParserOptions.Culture"/>:
    /// <c>/</c> and <c>:</c> stand for that culture's separators, so quote them (<c>dd'/'MM'/'yyyy</c>) to require
    /// the character itself. The attribute does not apply to writing, and cannot be combined with
    /// <see cref="ExcelConverterAttribute"/>.
    /// </para>
    /// </remarks>
    [AttributeUsage(AttributeTargets.Property, AllowMultiple = false, Inherited = true)]
    public sealed class ExcelFormatAttribute : Attribute
    {
        /// <summary>The accepted formats.</summary>
        public IReadOnlyList<string> Formats { get; }

        /// <summary>Creates an attribute that accepts text in any of the given formats.</summary>
        /// <param name="formats">The accepted formats, at least one.</param>
        /// <exception cref="ArgumentNullException"><paramref name="formats"/> is <see langword="null"/>.</exception>
        /// <exception cref="ArgumentException"><paramref name="formats"/> is empty, or one of them is null or empty.</exception>
        public ExcelFormatAttribute(params string[] formats)
        {
            Formats = ExactFormats.Validated(formats, nameof(formats));
        }
    }
}
