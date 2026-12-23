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
        // XL_TABLE_SHEET(table) in excelreader.h: tables take the sheet indexes below -1.
        private const int FirstTableSheet = -2;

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

        /// <summary>Gets each sheet's <see cref="ExcelReader.Core.ExcelSheetVisibility"/>, in workbook order.</summary>
        [JSExport("sheetVisibilities")]
        public static int[] SheetVisibilities()
        {
            int[] visibilities = new int[Workbook.SheetCount];
            for (int i = 0; i < visibilities.Length; i++)
            {
                visibilities[i] = (int)Workbook.SheetAt(i).Visibility;
            }
            return visibilities;
        }

        /// <summary>Gets the table names, in the order <see cref="TableInfo"/> indexes them.</summary>
        [JSExport("tables")]
        public static string[] Tables()
        {
            IReadOnlyList<ExcelTable> tables = Workbook.Tables;
            string[] names = new string[tables.Count];
            for (int i = 0; i < names.Length; i++)
            {
                names[i] = tables[i].Name;
            }
            return names;
        }

        /// <summary>Describes a table with the fields of the C ABI's xl_table_info, in order.</summary>
        [JSExport("tableInfo")]
        public static int[] TableInfo(int index)
        {
            ExcelTable table = Workbook.Tables[index];
            return
            [
                table.Sheet.Index,
                table.FirstRow,
                table.LastRow,
                table.FirstColumn,
                table.LastColumn,
                table.HeaderRowCount,
                table.TotalsRowCount,
            ];
        }

        /// <summary>Gets whether the workbook uses the 1904 date system.</summary>
        [JSExport("isDate1904")]
        public static bool IsDate1904()
        {
            return Workbook.IsDate1904;
        }

        /// <summary>Reads a whole sheet, or a table, in the layout of the C ABI's xl_rows_read_all_blob.</summary>
        /// <param name="source">A sheet index, or <c>-2 - index</c> for a table.</param>
        [JSExport("readRows")]
        public static byte[] ReadRows(int source)
        {
            using var output = new MemoryStream();
            Span<byte> header = stackalloc byte[sizeof(int)];
            output.Write(header);

            byte[] scratch = [];
            int rowCount = 0;
            foreach (Row row in OpenSource(source))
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

        private static IExcelSheet OpenSource(int source)
        {
            if (source >= 0)
            {
                return Workbook.SheetAt(source);
            }
            return Workbook.Tables[FirstTableSheet - source].AsSheet();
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
