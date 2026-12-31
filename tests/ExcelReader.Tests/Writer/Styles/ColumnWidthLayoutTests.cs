using System.Globalization;
using System.Text;
using System.Xml.Linq;
using ExcelReader.Core.Parser;
using ExcelReader.Core.Reader.Xlsb;
using ExcelReader.Core.Writer;
using ExcelReader.Core.Writer.Csv;
using ExcelReader.Core.Writer.Xls;
using ExcelReader.Core.Writer.Xlsb;
using ExcelReader.Core.Writer.Xlsx;

namespace ExcelReader.Tests.Writer.Styles
{
    public partial class ColumnWidthLayoutTests
    {
        private const int BiffColInfo = 0x007D;

        public static TheoryData<string, bool> FormatsAndMaps => new()
        {
            { "xlsx", false }, { "xlsx", true }, { "xlsb", false }, { "xlsb", true }, { "xls", false }, { "xls", true },
        };

        public static TheoryData<string> TableFormats => ["xlsx", "xlsb"];

        private static CancellationToken Ct => TestContext.Current.CancellationToken;

        [ExcelSerializable]
        public partial class Line
        {
            [ExcelColumn("Name", Width = 32)]
            public string Name { get; set; } = "";

            public double Amount { get; set; }

            [ExcelColumn("When")]
            [ExcelColumn("Day", Width = 12.5)]
            [ExcelColumn("Date", Width = 40)]
            [ExcelStyle(Bold = true)]
            public DateTime When { get; set; }
        }

        private sealed class NoWidth
        {
            public string Name { get; set; } = "";

            public double Amount { get; set; }

            public DateTime When { get; set; }
        }

        private sealed class Negative
        {
            [ExcelColumn("Name", Width = -1)]
            public string Name { get; set; } = "";
        }

        private sealed class TooWide
        {
            [ExcelColumn("Name", Width = 256)]
            public string Name { get; set; } = "";
        }

        private sealed class NotANumber
        {
            [ExcelColumn("Name", Width = double.NaN)]
            public string Name { get; set; } = "";
        }

        private static readonly Line[] Lines = [new() { Name = "a", Amount = 1.5, When = new DateTime(2026, 1, 2) }];
        private static readonly (int Column, double Width)[] Expected = [(0, 32), (2, 12.5)];

        private static ExcelRecordLayout<Line> Layout(bool generated)
        {
            return generated ? ExcelRecordLayout.Generated<Line>() : ExcelRecordLayout.FromAttributes<Line>();
        }

        [Theory]
        [MemberData(nameof(FormatsAndMaps))]
        public async Task TheAttributeSetsTheColumnWidth(string format, bool generated)
        {
            ExcelRecordLayout<Line> layout = Layout(generated);

            Assert.Equal(Expected, Widths(format, await WriteAsync(format, new RecordsScript(layout))));
            Assert.Equal(Expected, Widths(format, await WriteAsync(format, new RecordsScript(layout, FromAsyncSource: true))));
            Assert.Equal(Expected, Widths(format, await WriteAsync(format, new RecordsScript(layout.WithHeaderStyle(new CellStyle { Italic = true })))));
        }

        [Theory]
        [MemberData(nameof(FormatsAndMaps))]
        public async Task TheWidthLeavesTheStyleAlone(string format, bool generated)
        {
            byte[] file = await WriteAsync(format, new RecordsScript(Layout(generated)));

            ProbedStyle style = format switch
            {
                "xlsx" => StyleProbe.Xlsx(file, 1, 2),
                "xlsb" => StyleProbe.Xlsb(file, 1, 2),
                _ => StyleProbe.Xls(file, 1, 2),
            };
            Assert.True(style.Bold);
        }

        [Theory]
        [MemberData(nameof(FormatsAndMaps))]
        public async Task TheAttributeReplacesAnEarlierWidthAndKeepsTheOthers(string format, bool generated)
        {
            byte[] file = await WriteAsync(format, new RecordsScript(Layout(generated), EarlierWidth: 20));

            Assert.Equal([(0, 32), (1, 20), (2, 12.5)], Widths(format, file));
        }

        [Theory]
        [MemberData(nameof(TableFormats))]
        public async Task ATableShiftsTheWidthsToItsFirstColumn(string format)
        {
            var options = new ExcelTableOptions { FirstColumn = 2 };

            Assert.Equal([(2, 32), (4, 12.5)], Widths(format, await WriteAsync(format, new TableScript(options))));
        }

        [Theory]
        [MemberData(nameof(TableFormats))]
        public async Task ParallelWritesSetTheWidths(string format)
        {
            var tableOptions = new ExcelTableOptions { FirstColumn = 2 };
            var options = new ParallelWriteOptions { DegreeOfParallelism = 2 };
            ExcelRecordLayout<Line> layout = Layout(generated: false);
            byte[] records;
            byte[] table;
            if (string.Equals(format, "xlsx", StringComparison.Ordinal))
            {
                records = await WriteXlsxAsync(sheet => sheet.WriteRecordsParallelAsync(Lines, layout, options, Ct));
                table = await WriteXlsxAsync(sheet => sheet.WriteTableParallelAsync(Lines, "Lines", layout, tableOptions, options, Ct));
            }
            else
            {
                records = await WriteXlsbAsync(sheet => sheet.WriteRecordsParallelAsync(Lines, layout, options, Ct));
                table = await WriteXlsbAsync(sheet => sheet.WriteTableParallelAsync(Lines, "Lines", layout, tableOptions, options, Ct));
            }

            Assert.Equal(Expected, Widths(format, records));
            Assert.Equal([(2, 32), (4, 12.5)], Widths(format, table));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task CsvWritesTheSameTextWithAndWithoutWidths(bool generated)
        {
            string wide = await CsvAsync(Lines, Layout(generated));
            string plain = await CsvAsync(
                [new NoWidth { Name = "a", Amount = 1.5, When = new DateTime(2026, 1, 2) }], ExcelRecordLayout.FromAttributes<NoWidth>());

            Assert.Equal(plain, wide);
            Assert.StartsWith("Name,Amount,When\r\n", wide, StringComparison.Ordinal);
        }

        [Theory]
        [MemberData(nameof(FormatsAndMaps))]
        public async Task AStartedSheetRejectsALayoutWithWidths(string format, bool generated)
        {
            await Assert.ThrowsAsync<InvalidOperationException>(() => WriteAsync(format, new RecordsScript(Layout(generated), StartFirst: true)));
        }

        [Fact]
        public void AnInvalidWidthThrowsFromFromAttributes()
        {
            Assert.Throws<ArgumentOutOfRangeException>("Width", ExcelRecordLayout.FromAttributes<Negative>);
            Assert.Throws<ArgumentOutOfRangeException>("Width", ExcelRecordLayout.FromAttributes<TooWide>);
            Assert.Throws<ArgumentOutOfRangeException>("Width", ExcelRecordLayout.FromAttributes<NotANumber>);
        }

        [Fact]
        public void TheBuilderKeepsWidthsAndStylesPerColumn()
        {
            var style = new CellStyle { Bold = true };
            ExcelRecordMapBuilder<Line, CsvRowWriter> builder = new ExcelRecordMapBuilder<Line, CsvRowWriter>()
                .Column("a", static (row, line) => row.Write(line.Name))
                .Column("b", static (row, line) => row.Write(line.Name), style: null, width: 10)
                .Column("c", static (row, line) => row.Write(line.Name), style)
                .Column("d", static (row, line) => row.Write(line.Name), style, width: 0);

            Assert.Equal(["a", "b", "c", "d"], builder.Headers());
            Assert.Equal([null, 10, null, 0], builder.Widths());
            Assert.Equal([null, null, style, style], builder.Styles());
            Assert.Throws<ArgumentOutOfRangeException>("width", () => builder.Column("e", static (_, _) => { }, null, 255.5));
        }

        private static (int Column, double Width)[] Widths(string format, byte[] file)
        {
            if (string.Equals(format, "xlsx", StringComparison.Ordinal))
            {
                XElement sheet = XDocument.Parse(Encoding.UTF8.GetString(StyleProbe.XlsbPart(file, "xl/worksheets/sheet1.xml"))).Root!;
                return [.. sheet.Descendants(sheet.Name.Namespace + "col")
                    .Select(static col => (
                        int.Parse(col.Attribute("min")!.Value, CultureInfo.InvariantCulture) - 1,
                        double.Parse(col.Attribute("width")!.Value, CultureInfo.InvariantCulture)))];
            }
            // Both binary records store the width in 256ths of a character.
            if (string.Equals(format, "xlsb", StringComparison.Ordinal))
            {
                return [.. StyleProbe.XlsbRecords(file, "xl/worksheets/sheet1.bin").Where(static record => record.Id == Brt.ColInfo)
                    .Select(static record => ((int)BitConverter.ToUInt32(record.Payload, 0), BitConverter.ToUInt32(record.Payload, 8) / 256.0))];
            }
            return [.. StyleProbe.XlsPayloads(StyleProbe.XlsRecords(file), BiffColInfo)
                .Select(static payload => ((int)BitConverter.ToUInt16(payload, 0), BitConverter.ToUInt16(payload, 4) / 256.0))];
        }

        private interface IScript
        {
            Task RunAsync<TRow>(ISheetWriter<TRow> sheet)
                where TRow : IRowWriter;
        }

        private sealed record RecordsScript(
            ExcelRecordLayout<Line> Layout, bool FromAsyncSource = false, bool StartFirst = false, double? EarlierWidth = null) : IScript
        {
            public async Task RunAsync<TRow>(ISheetWriter<TRow> sheet)
                where TRow : IRowWriter
            {
                if (EarlierWidth is { } width)
                {
                    sheet.SetColumnWidth(0, width);
                    sheet.SetColumnWidth(1, width);
                }
                if (StartFirst)
                {
                    await using TRow row = await sheet.StartRowAsync(Ct);
                }
                if (FromAsyncSource)
                {
                    await sheet.WriteRecordsAsync(Lines.ToAsyncEnumerable(), Layout, Ct);
                    return;
                }
                await sheet.WriteRecordsAsync(Lines, Layout, Ct);
            }
        }

        private sealed record TableScript(ExcelTableOptions Options) : IScript
        {
            public async Task RunAsync<TRow>(ISheetWriter<TRow> sheet)
                where TRow : IRowWriter
            {
                await ((ITableSheetWriter<TRow>)sheet).WriteTableAsync(Lines, "Lines", ExcelRecordLayout.FromAttributes<Line>(), Options, Ct);
            }
        }

        private static async Task<byte[]> WriteAsync(string format, IScript script)
        {
            if (string.Equals(format, "xlsx", StringComparison.Ordinal))
            {
                return await WriteXlsxAsync(sheet => new ValueTask(script.RunAsync(sheet)));
            }
            if (string.Equals(format, "xlsb", StringComparison.Ordinal))
            {
                return await WriteXlsbAsync(sheet => new ValueTask(script.RunAsync(sheet)));
            }
            var ms = new MemoryStream();
            await using XlsWorkbookWriter workbook = XlsWorkbookWriter.Create(ms, leaveOpen: true);
            XlsSheetWriter sheet = workbook.AddSheet("S1");
            await RunAndEndAsync(sheet, script.RunAsync(sheet));
            await workbook.EndAsync(Ct);
            return ms.ToArray();
        }

        private static async Task<byte[]> WriteXlsxAsync(Func<XlsxSheetWriter, ValueTask> write)
        {
            var ms = new MemoryStream();
            await using XlsxWorkbookWriter workbook = XlsxWorkbookWriter.Create(ms, leaveOpen: true);
            XlsxSheetWriter sheet = workbook.AddSheet("S1");
            await RunAndEndAsync(sheet, write(sheet).AsTask());
            await workbook.EndAsync(Ct);
            return ms.ToArray();
        }

        private static async Task<byte[]> WriteXlsbAsync(Func<XlsbSheetWriter, ValueTask> write)
        {
            var ms = new MemoryStream();
            await using XlsbWorkbookWriter workbook = XlsbWorkbookWriter.Create(ms, leaveOpen: true);
            XlsbSheetWriter sheet = workbook.AddSheet("S1");
            await RunAndEndAsync(sheet, write(sheet).AsTask());
            await workbook.EndAsync(Ct);
            return ms.ToArray();
        }

        // Ends the sheet after a failure too, so disposing the workbook does not replace that failure.
        private static async Task RunAndEndAsync<TRow>(ISheetWriter<TRow> sheet, Task writing)
            where TRow : IRowWriter
        {
            try
            {
                await writing;
            }
            finally
            {
                await sheet.EndAsync(Ct);
            }
        }

        private static async Task<string> CsvAsync<T>(IEnumerable<T> records, ExcelRecordLayout<T> layout)
        {
            using var ms = new MemoryStream();
            await using (CsvWorkbookWriter workbook = CsvWorkbookWriter.Create(ms, leaveOpen: true))
            {
                CsvSheetWriter sheet = workbook.AddSheet("S1");
                await sheet.WriteRecordsAsync(records, layout, Ct);
                await sheet.EndAsync(Ct);
                await workbook.EndAsync(Ct);
            }
            return Encoding.UTF8.GetString(ms.ToArray());
        }
    }
}
