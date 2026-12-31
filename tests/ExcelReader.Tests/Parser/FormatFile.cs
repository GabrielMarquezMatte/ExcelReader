using ExcelReader.Core.Parser;
using ExcelReader.Core.Reader;
using ExcelReader.Core.Reader.Csv;
using ExcelReader.Core.Writer;
using ExcelReader.Core.Writer.Csv;
using ExcelReader.Core.Writer.Xls;
using ExcelReader.Core.Writer.Xlsb;
using ExcelReader.Core.Writer.Xlsx;

namespace ExcelReader.Tests.Parser
{
    /// <summary>One sheet written cell by cell in a format named by a theory, and parsed back through that format's own path.</summary>
    internal static class FormatFile
    {
        internal static byte[] Write(string format, params Action<IRowWriter>[] rows)
        {
            using var ms = new MemoryStream();
            switch (format)
            {
                case "xlsx":
                    Fill<XlsxWorkbookWriter, XlsxSheetWriter, XlsxRowWriter>(XlsxWorkbookWriter.Create(ms, leaveOpen: true), rows);
                    break;
                case "xlsb":
                    Fill<XlsbWorkbookWriter, XlsbSheetWriter, XlsbRowWriter>(XlsbWorkbookWriter.Create(ms, leaveOpen: true), rows);
                    break;
                case "xls":
                    Fill<XlsWorkbookWriter, XlsSheetWriter, XlsRowWriter>(XlsWorkbookWriter.Create(ms, leaveOpen: true), rows);
                    break;
                default:
                    Fill<CsvWorkbookWriter, CsvSheetWriter, CsvRowWriter>(CsvWorkbookWriter.Create(ms, leaveOpen: true), rows);
                    break;
            }
            return ms.ToArray();
        }

        internal static Action<IRowWriter> Text(params string?[] cells)
        {
            return row =>
            {
                foreach (string? cell in cells)
                {
                    row.Write(cell);
                }
            };
        }

        /// <summary>Parses every row, calling <paramref name="onRow"/> as each one is yielded.</summary>
        internal static List<T> Parse<T>(string format, byte[] file, ExcelParser<T> parser, Action<T>? onRow = null)
        {
            var models = new List<T>();
            if (string.Equals(format, "csv", StringComparison.Ordinal))
            {
                using CsvReader csv = Excel.FromCsv(new MemoryStream(file));
                Collect(parser.Parse(csv.FirstSheet), models, onRow);
                return models;
            }
            using IExcelWorkbook workbook = Excel.Open(file);
            Collect(parser.Parse(workbook.FirstSheet), models, onRow);
            return models;
        }

        private static void Collect<T>(IEnumerable<T> source, List<T> models, Action<T>? onRow)
        {
            foreach (T model in source)
            {
                onRow?.Invoke(model);
                models.Add(model);
            }
        }

        private static void Fill<TWorkbook, TSheet, TRow>(TWorkbook workbook, Action<IRowWriter>[] rows)
            where TWorkbook : IWorkbookWriter<TSheet>, IDisposable
            where TSheet : ISheetWriter<TRow>
            where TRow : IRowWriter, IDisposable
        {
            using (workbook)
            {
                TSheet sheet = workbook.AddSheet("S1");
                foreach (Action<IRowWriter> write in rows)
                {
                    using TRow row = sheet.StartRow();
                    write(row);
                }
                sheet.End();
                workbook.End();
            }
        }
    }
}
