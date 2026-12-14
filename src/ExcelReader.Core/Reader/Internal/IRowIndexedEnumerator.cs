namespace ExcelReader.Core.Reader.Internal
{
    internal interface IRowIndexedEnumerator
    {
        int RowIndex { get; }

        void EnableRowIndex();

        // Must run before the first MoveNext: an index counted from a later row has nothing to count from.
        static void EnableOn(IExcelRowEnumerator rows)
        {
            if (rows is IRowIndexedEnumerator indexed)
            {
                indexed.EnableRowIndex();
            }
        }
    }
}
