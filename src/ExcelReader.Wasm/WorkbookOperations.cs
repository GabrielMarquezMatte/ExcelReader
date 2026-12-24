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
        private const byte AddStyle = 11;
        private const byte ColumnStyle = 12;
        private const byte ColumnWidth = 13;
        private const byte StyleNext = 14;

        private const int BoldFlag = 1;
        private const int ItalicFlag = 2;
        private const int UnderlineFlag = 4;
        private const int StrikethroughFlag = 8;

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
            // The stream numbers styles from 1; 0 is the general style in both numberings.
            List<int> styles = [0];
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
                        ReplayCells(ref operations, row, workbook, styles);
                        row.Dispose();
                        break;
                    case AddStyle:
                        styles.Add(workbook.AddStyle(TakeStyle(ref operations)));
                        break;
                    case ColumnStyle:
                        int styledColumn = TakeInt32(ref operations);
                        sheet!.SetColumnStyle(styledColumn, styles[TakeInt32(ref operations)]);
                        break;
                    case ColumnWidth:
                        double width = TakeDouble(ref operations);
                        sheet!.SetColumnWidth(TakeInt32(ref operations), width);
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

        private static void ReplayCells<TSheet>(
            ref ReadOnlySpan<byte> operations, IRowWriter row, IWorkbookWriter<TSheet> workbook, List<int> styles)
        {
            while (true)
            {
                byte operation = TakeByte(ref operations);
                switch (operation)
                {
                    case EndRow:
                        return;
                    case AddStyle:
                        styles.Add(workbook.AddStyle(TakeStyle(ref operations)));
                        break;
                    case StyleNext:
                        row.Style(styles[TakeInt32(ref operations)]);
                        break;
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

        // The order js/src/operations.js writes a style in.
        private static CellStyle TakeStyle(ref ReadOnlySpan<byte> operations)
        {
            double fontSize = TakeDouble(ref operations);
            int fontFlags = TakeInt32(ref operations);
            CellStyle style = new()
            {
                FontSize = fontSize == 0 ? null : fontSize,
                Bold = (fontFlags & BoldFlag) != 0,
                Italic = (fontFlags & ItalicFlag) != 0,
                Underline = (fontFlags & UnderlineFlag) != 0,
                Strikethrough = (fontFlags & StrikethroughFlag) != 0,
                FontColor = TakeColor(ref operations),
                FillColor = TakeColor(ref operations),
                HorizontalAlignment = (ExcelHorizontalAlignment)TakeInt32(ref operations),
                VerticalAlignment = (ExcelVerticalAlignment)TakeInt32(ref operations),
                WrapText = TakeInt32(ref operations) != 0,
                Indent = TakeInt32(ref operations),
                Rotation = TakeInt32(ref operations),
                Left = TakeBorder(ref operations),
                Right = TakeBorder(ref operations),
                Top = TakeBorder(ref operations),
                Bottom = TakeBorder(ref operations),
            };
            string numberFormat = Encoding.UTF8.GetString(TakeText(ref operations));
            string fontName = Encoding.UTF8.GetString(TakeText(ref operations));
            return style with
            {
                NumberFormat = numberFormat.Length == 0 ? null : numberFormat,
                FontName = fontName.Length == 0 ? null : fontName,
            };
        }

        private static CellBorder? TakeBorder(ref ReadOnlySpan<byte> operations)
        {
            var style = (ExcelBorderStyle)TakeInt32(ref operations);
            ExcelColor? color = TakeColor(ref operations);
            return style == ExcelBorderStyle.None ? null : new CellBorder(style, color);
        }

        private static ExcelColor? TakeColor(ref ReadOnlySpan<byte> operations)
        {
            int rgb = TakeInt32(ref operations);
            return rgb < 0 ? null : ExcelColor.FromRgb(rgb);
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

        private static int TakeInt32(ref ReadOnlySpan<byte> operations)
        {
            int value = BinaryPrimitives.ReadInt32LittleEndian(operations);
            operations = operations[sizeof(int)..];
            return value;
        }

        private static ReadOnlySpan<byte> TakeText(ref ReadOnlySpan<byte> operations)
        {
            int length = TakeInt32(ref operations);
            ReadOnlySpan<byte> text = operations[..length];
            operations = operations[length..];
            return text;
        }

        private static InvalidDataException UnknownOperation(byte operation)
        {
            return new InvalidDataException($"Unknown operation {operation}.");
        }
    }
}
