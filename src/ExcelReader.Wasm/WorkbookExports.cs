using System.Buffers.Binary;
using System.Runtime.InteropServices.JavaScript;
using ExcelReader.Core.Reader;
using ExcelReader.Native.Reading;
using NetWasm.Splitting;

namespace ExcelReader.Wasm
{
    /// <summary>The API js/src/browser.js calls. Each worker holds one workbook, closed by terminating the worker.</summary>
    public static partial class WorkbookExports
    {
        private static IExcelWorkbook? _workbook;

        private static IExcelWorkbook Workbook
        {
            get
            {
                return _workbook ?? throw new InvalidOperationException("No workbook is open.");
            }
        }

        /// <summary>Opens the worker's workbook. Returns false when it is encrypted, which this build cannot read.</summary>
        [JSExport("open")]
        public static bool Open(byte[] data, string format)
        {
            try
            {
                _workbook = Excel.Open(data, ParseFormat(format));
                return true;
            }
            catch (ExcelEncryptionException exception) when (exception.Reason == ExcelEncryptionReason.PasswordRequired)
            {
                return false;
            }
        }

        /// <summary>Gets the sheet names, in workbook order.</summary>
        [JSExport("sheetNames")]
        public static string[] SheetNames()
        {
            string[] names = new string[Workbook.SheetCount];
            for (int i = 0; i < names.Length; i++)
            {
                names[i] = Workbook.SheetAt(i).Name;
            }
            return names;
        }

        /// <summary>Gets whether the workbook uses the 1904 date system.</summary>
        [JSExport("isDate1904")]
        public static bool IsDate1904()
        {
            return Workbook.IsDate1904;
        }

        /// <summary>Reads a whole sheet in the layout of the C ABI's xl_rows_read_all_blob.</summary>
        [JSExport("readRows")]
        public static byte[] ReadRows(int sheet)
        {
            using var output = new MemoryStream();
            Span<byte> header = stackalloc byte[sizeof(int)];
            output.Write(header);

            byte[] scratch = [];
            int rowCount = 0;
            foreach (Row row in Workbook.SheetAt(sheet))
            {
                int length = RowBlob.Serialize(row, ref scratch);
                BinaryPrimitives.WriteInt32LittleEndian(header, length);
                output.Write(header);
                output.Write(scratch, 0, length);
                rowCount++;
            }

            byte[] blob = output.ToArray();
            BinaryPrimitives.WriteInt32LittleEndian(blob, rowCount);
            return blob;
        }

        /// <summary>Writes a workbook from the operation stream of js/src/operations.js.</summary>
        [JSExport("write")]
        public static Task<byte[]> WriteAsync(byte[] operations, string format)
        {
            return LazyModule.LoadAsync("writer", () => WorkbookOperations.Write(operations, format));
        }

        private static ExcelFileFormat ParseFormat(string format)
        {
            return format switch
            {
                "xls" => ExcelFileFormat.Xls,
                "xlsx" => ExcelFileFormat.Xlsx,
                "xlsb" => ExcelFileFormat.Xlsb,
                "csv" => ExcelFileFormat.Csv,
                _ => ExcelFileFormat.Unknown,
            };
        }
    }
}
