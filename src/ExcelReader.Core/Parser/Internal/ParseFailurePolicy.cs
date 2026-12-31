using ExcelReader.Core.Reader;

namespace ExcelReader.Core.Parser.Internal
{
    /// <summary>What the options ask for when a non-empty cell does not parse: report it, throw, both or neither.</summary>
    internal readonly record struct ParseFailurePolicy(bool Throw, Action<ExcelParseFailure>? Report)
    {
        internal void Handle(int rowNumber, string columnName, in Cell cell)
        {
            if (!Throw && Report is null)
            {
                return;
            }
            string rawValue = cell.GetString();
            Report?.Invoke(new ExcelParseFailure(rowNumber, columnName, rawValue));
            if (Throw)
            {
                throw new ExcelParseException(rowNumber, columnName, rawValue);
            }
        }
    }
}
