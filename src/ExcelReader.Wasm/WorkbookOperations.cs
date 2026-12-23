using System.Buffers.Binary;
using System.Text;
using ExcelReader.Core.Writer;
using ExcelReader.Core.Writer.Csv;
using ExcelReader.Core.Writer.Xls;
using ExcelReader.Core.Writer.Xlsb;
using ExcelReader.Core.Writer.Xlsx;

namespace ExcelReader.Wasm
{
    /// <summary>Replays the operation stream js/src/operations.js writes, little-endian, into a workbook.</summary>
    internal static class WorkbookOperations
    {
        private const byte StartSheet = 1;
        private const byte EndSheet = 2;
        private const byte StartRow = 3;
        private const byte EndRow = 4;
        private const byte Empty = 5;
        private const byte Text = 6;
        private const byte Number = 7;
        private const byte False = 8;
        private const byte True = 9;
        private const byte Date = 10;

        internal static byte[] Write(byte[] operations, string format, int delimiter, int quote)
        {
            using var output = new MemoryStream();
            switch (format)
            {
                case "xlsx":
                    Replay<XlsxSheetWriter, XlsxRowWriter>(operations, XlsxWorkbookWriter.Create(output));
                    break;
                case "xlsb":
                    Replay<XlsbSheetWriter, XlsbRowWriter>(operations, XlsbWorkbookWriter.Create(output));
                    break;
                case "xls":
                    Replay<XlsSheetWriter, XlsRowWriter>(operations, XlsWorkbookWriter.Create(output));
                    break;
                case "csv":
                    Replay<CsvSheetWriter, CsvRowWriter>(operations, CsvWorkbookWriter.Create(output, options: ToCsvOptions(delimiter, quote)));
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(format), format, "Unsupported write format.");
            }
            return output.ToArray();
        }

        private static CsvWriterOptions ToCsvOptions(int delimiter, int quote)
        {
            CsvWriterOptions defaults = CsvWriterOptions.Default;
            return new CsvWriterOptions
            {
                Delimiter = delimiter == 0 ? defaults.Delimiter : (byte)delimiter,
                Quote = quote == 0 ? defaults.Quote : (byte)quote,
            };
        }

        // A failure leaves the writers undisposed: the worker is terminated, and closing them half-written
        // would replace the exception that says what went wrong.
        private static void Replay<TSheet, TRow>(ReadOnlySpan<byte> operations, IWorkbookWriter<TSheet> workbook)
            where TSheet : class, ISheetWriter<TRow>
            where TRow : class, IRowWriter
        {
            TSheet? sheet = null;
            while (!operations.IsEmpty)
            {
                byte operation = TakeByte(ref operations);
                switch (operation)
                {
                    case StartSheet:
                        sheet = workbook.AddSheet(Encoding.UTF8.GetString(TakeText(ref operations)));
                        break;
                    case StartRow:
                        TRow row = sheet!.StartRow();
                        ReplayCells(ref operations, row);
                        row.Dispose();
                        break;
                    case EndSheet:
                        sheet!.End();
                        sheet.Dispose();
                        break;
                    default:
                        throw UnknownOperation(operation);
                }
            }
            workbook.End();
            workbook.Dispose();
        }

        private static void ReplayCells(ref ReadOnlySpan<byte> operations, IRowWriter row)
        {
            while (true)
            {
                byte operation = TakeByte(ref operations);
                switch (operation)
                {
                    case EndRow:
                        return;
                    case Empty:
                        row.Write((string?)null);
                        break;
                    case Text:
                        row.WriteUtf8(TakeText(ref operations));
                        break;
                    case Number:
                        row.Write(TakeDouble(ref operations));
                        break;
                    case False:
                        row.Write(false);
                        break;
                    case True:
                        row.Write(true);
                        break;
                    case Date:
                        row.Write(DateTime.UnixEpoch.AddMilliseconds(TakeDouble(ref operations)));
                        break;
                    default:
                        throw UnknownOperation(operation);
                }
            }
        }

        private static byte TakeByte(ref ReadOnlySpan<byte> operations)
        {
            byte value = operations[0];
            operations = operations[1..];
            return value;
        }

        private static double TakeDouble(ref ReadOnlySpan<byte> operations)
        {
            double value = BinaryPrimitives.ReadDoubleLittleEndian(operations);
            operations = operations[sizeof(double)..];
            return value;
        }

        private static ReadOnlySpan<byte> TakeText(ref ReadOnlySpan<byte> operations)
        {
            int length = BinaryPrimitives.ReadInt32LittleEndian(operations);
            ReadOnlySpan<byte> text = operations.Slice(sizeof(int), length);
            operations = operations[(sizeof(int) + length)..];
            return text;
        }

        private static InvalidDataException UnknownOperation(byte operation)
        {
            return new InvalidDataException($"Unknown operation {operation}.");
        }
    }
}
