using System.Buffers.Binary;
using System.Runtime.InteropServices.JavaScript;
using ExcelReader.Core.Reader;
using ExcelReader.Core.Reader.Csv;
using ExcelReader.Native.Reading;
using NetWasm.Splitting;

namespace ExcelReader.Wasm
{
    /// <summary>The API js/src/browser.js calls. Each worker holds one workbook, closed by terminating the worker.</summary>
    public static partial class WorkbookExports
    {
        // XL_TABLE_SHEET(table) in excelreader.h: tables take the sheet indexes below -1.
        private const int FirstTableSheet = -2;

        private static readonly Dictionary<int, IExcelRowEnumerator> Cursors = [];

        private static IExcelWorkbook? _workbook;
        private static int _lastCursor;

        private static IExcelWorkbook Workbook
        {
            get
            {
                return _workbook ?? throw new InvalidOperationException("No workbook is open.");
            }
        }

        /// <summary>Opens the worker's workbook. Returns false when it is encrypted, which this build cannot read.</summary>
        /// <param name="data">The file.</param>
        /// <param name="format">The format name of js/index.d.ts.</param>
        /// <param name="options">The numbers js/src/browser.js puts in order; 0 means "not given".</param>
        [JSExport("open")]
        public static bool Open(byte[] data, string format, double[] options)
        {
            try
            {
                _workbook = Excel.Open(data, ParseFormat(format), ToReaderOptions(options));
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
            using IExcelRowEnumerator rows = OpenSource(source).GetEnumerator();
            return ReadBlob(rows, int.MaxValue, out _);
        }

        /// <summary>Starts reading a sheet, or a table, in batches.</summary>
        /// <param name="source">A sheet index, or <c>-2 - index</c> for a table.</param>
        /// <returns>The cursor to give <see cref="ReadBatch"/> and <see cref="CloseCursor"/>.</returns>
        [JSExport("openCursor")]
        public static int OpenCursor(int source)
        {
            _lastCursor++;
            Cursors.Add(_lastCursor, OpenSource(source).GetEnumerator());
            return _lastCursor;
        }

        /// <summary>Reads the next rows in the layout of <see cref="ReadRows"/>. Empty when none are left.</summary>
        [JSExport("readBatch")]
        public static byte[] ReadBatch(int cursor, int maxRows)
        {
            byte[] blob = ReadBlob(Cursors[cursor], maxRows, out int rowCount);
            return rowCount == 0 ? [] : blob;
        }

        /// <summary>Ends a reading in batches.</summary>
        [JSExport("closeCursor")]
        public static void CloseCursor(int cursor)
        {
            if (Cursors.Remove(cursor, out IExcelRowEnumerator? rows))
            {
                rows.Dispose();
            }
        }

        /// <summary>Writes a workbook from the operation stream of js/src/operations.js.</summary>
        [JSExport("write")]
        public static Task<byte[]> WriteAsync(byte[] operations, string format, int delimiter, int quote)
        {
            return LazyModule.LoadAsync("writer", () => WorkbookOperations.Write(operations, format, delimiter, quote));
        }

        private static byte[] ReadBlob(IExcelRowEnumerator rows, int maxRows, out int rowCount)
        {
            using var output = new MemoryStream();
            Span<byte> header = stackalloc byte[sizeof(int)];
            output.Write(header);

            byte[] scratch = [];
            rowCount = 0;
            while (rowCount < maxRows && rows.MoveNext())
            {
                int length = RowBlob.Serialize(rows.Current, ref scratch);
                BinaryPrimitives.WriteInt32LittleEndian(header, length);
                output.Write(header);
                output.Write(scratch, 0, length);
                rowCount++;
            }

            byte[] blob = output.ToArray();
            BinaryPrimitives.WriteInt32LittleEndian(blob, rowCount);
            return blob;
        }

        private static IExcelSheet OpenSource(int source)
        {
            if (source >= 0)
            {
                return Workbook.SheetAt(source);
            }
            return Workbook.Tables[FirstTableSheet - source].AsSheet();
        }

        private static ExcelReaderOptions ToReaderOptions(double[] options)
        {
            ExcelReaderOptions defaults = ExcelReaderOptions.Default;
            CsvReaderOptions csv = CsvReaderOptions.Default;
            return new ExcelReaderOptions
            {
                Csv = new CsvReaderOptions
                {
                    SniffDialect = options[0] != 0,
                    Delimiter = (byte)ValueOr(options[1], csv.Delimiter),
                    Quote = (byte)ValueOr(options[2], csv.Quote),
                },
                MaxTotalDecompressedBytes = ValueOr(options[3], defaults.MaxTotalDecompressedBytes),
                MaxCellBytes = (int)ValueOr(options[4], defaults.MaxCellBytes),
                MaxSharedStringBytes = ValueOr(options[5], defaults.MaxSharedStringBytes),
                MaxZipEntries = (int)ValueOr(options[6], defaults.MaxZipEntries),
                VerifyZipChecksums = options[7] != 0,
            };
        }

        private static long ValueOr(double value, long fallback)
        {
            return value == 0 ? fallback : (long)value;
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
