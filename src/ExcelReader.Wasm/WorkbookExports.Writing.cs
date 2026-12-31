using System.Runtime.InteropServices.JavaScript;
using NetWasm.Splitting;

namespace ExcelReader.Wasm
{
    public static partial class WorkbookExports
    {
        /// <summary>Writes a workbook from the operation stream of js/src/operations.js.</summary>
        [JSExport("write")]
        public static Task<byte[]> WriteAsync(byte[] operations, string format, int delimiter, int quote)
        {
            return LazyModule.LoadAsync("writer", () => WorkbookOperations.Write(operations, format, delimiter, quote));
        }
    }
}
