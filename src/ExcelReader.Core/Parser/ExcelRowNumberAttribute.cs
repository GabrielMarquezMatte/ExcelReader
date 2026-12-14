namespace ExcelReader.Core.Parser
{
    /// <summary>
    /// Marks an <see cref="int"/> property that receives the 1-based number of the row each model was
    /// read from, instead of a column value: the number <see cref="ExcelParseException.Row"/> would report
    /// for that row. No column is read into the property, and record writers do not write it.
    /// </summary>
    /// <remarks>
    /// <para>
    /// For XLSX and XLSB this is the sheet's own row number, the one Excel shows, so a row left completely
    /// empty between two data rows still counts. CSV and XLS readers do not know that number, and give the
    /// position of the record instead, counting from 1 at the first record (or row) of the input.
    /// </para>
    /// <para>
    /// The model overloads of <see cref="Reader.SheetParallel"/>'s <c>ForEachAsync</c> and <c>AggregateAsync</c>
    /// deliver partitioned rows out of order, so a partitioned row whose sheet number the reader does not
    /// know (a CSV record, or an XLSX row without an <c>r</c> attribute) leaves the property at 0 there.
    /// </para>
    /// <para>
    /// At most one property of a model may carry this attribute. With <see cref="ExcelParser.Build{T}"/> or a
    /// hand-written map, use <see cref="ExcelRowMapBuilder{T}.RowNumber"/> instead.
    /// </para>
    /// </remarks>
    [AttributeUsage(AttributeTargets.Property, AllowMultiple = false, Inherited = true)]
    public sealed class ExcelRowNumberAttribute : Attribute
    {
    }
}
