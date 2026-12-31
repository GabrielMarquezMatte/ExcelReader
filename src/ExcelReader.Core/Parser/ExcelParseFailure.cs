namespace ExcelReader.Core.Parser
{
    /// <summary>A non-empty cell that did not parse into its property, as <see cref="ExcelParserOptions.OnParseFailure"/> receives it.</summary>
    /// <param name="Row">The 1-based row, as in <see cref="ExcelParseException.Row"/>.</param>
    /// <param name="ColumnName">The first header name bound to the property, as in <see cref="ExcelParseException.ColumnName"/>.</param>
    /// <param name="RawValue">The cell's text.</param>
    public readonly record struct ExcelParseFailure(int Row, string ColumnName, string RawValue);
}
