using ExcelReader.Core.Parser;
using ExcelReader.Core.Reader;
using ExcelReader.Core.Reader.Csv;
using ExcelReader.Core.Reader.Xlsx;

namespace ExcelReader.Tests.Parser
{
    public partial class ParseFailureCallbackTests
    {
        public static TheoryData<string, bool> FormatsAndMaps => DateFormatTests.FormatsAndMaps;

        public static TheoryData<string> Formats => ["xlsx", "xlsb", "xls", "csv"];

        [ExcelSerializable]
        public partial class Trade
        {
            [ExcelColumn("data")]
            [ExcelColumn("date")]
            [ExcelFormat("dd/MM/yyyy")]
            public DateOnly? Day { get; set; }

            [ExcelColumn("quantidade")]
            public int? Quantity { get; set; }
        }

        private sealed class RequiredTrade
        {
            [ExcelRequired]
            public int Quantity { get; set; }
        }

        private sealed class LenientTrade
        {
            [ExcelRequired(AllowEmpty = true)]
            public int Quantity { get; set; }
        }

        private sealed class Count : IRowAccumulator<Count, Trade>
        {
            public void Add(Trade model)
            {
            }

            public void Merge(Count following)
            {
            }
        }

        private static CancellationToken Ct => TestContext.Current.CancellationToken;

        private static readonly ExcelParseFailure[] Expected =
        [
            new(3, "data", "3.2026"), new(3, "quantidade", "dez"), new(5, "data", "02/03"),
        ];

        private static byte[] Trades(string format)
        {
            return FormatFile.Write(format,
                FormatFile.Text("date", "quantidade", "other"),
                FormatFile.Text("02/03/2026", "10", "x"),
                FormatFile.Text("3.2026", "dez", "x"),
                FormatFile.Text(null, null, "x"),
                FormatFile.Text("02/03", "7", "x"));
        }

        private static ExcelParser<Trade> Parser(bool generated, ExcelParserOptions options)
        {
            return generated ? ExcelParser.Generated<Trade>(options) : ExcelParser.FromAttributes<Trade>(options);
        }

        [Theory]
        [MemberData(nameof(FormatsAndMaps))]
        public void EveryFailureIsReportedBeforeItsRowIsYielded(string format, bool generated)
        {
            var failures = new List<ExcelParseFailure>();
            var perRow = new List<ExcelParseFailure[]>();
            ExcelParser<Trade> parser = Parser(generated, new ExcelParserOptions { OnParseFailure = failures.Add });

            List<Trade> rows = FormatFile.Parse(format, Trades(format), parser, _ =>
            {
                perRow.Add([.. failures]);
                failures.Clear();
            });

            Assert.Equal([[], Expected[..2], [], Expected[2..]], perRow);
            Assert.Equal([10, null, null, 7], rows.Select(static row => row.Quantity));
            Assert.Equal([new DateOnly(2026, 3, 2), null, null, null], rows.Select(static row => row.Day));
        }

        [Fact]
        public async Task AsyncReadsReportTheSameFailures()
        {
            var failures = new List<ExcelParseFailure>();
            ExcelParser<Trade> parser = Parser(generated: false, new ExcelParserOptions { OnParseFailure = failures.Add });
            await using XlsxWorkbook workbook = await Excel.FromXlsxAsync(new MemoryStream(Trades("xlsx")), ct: Ct);
            await foreach (Trade _ in parser.Parse(workbook.FirstSheet).WithCancellation(Ct))
            {
            }
            Assert.Equal(Expected, failures);

            failures.Clear();
            using CsvReader csv = Excel.FromCsv(new MemoryStream(Trades("csv")));
            await foreach (Trade _ in parser.Parse(csv.FirstSheet).WithCancellation(Ct))
            {
            }
            Assert.Equal(Expected, failures);
        }

        [Theory]
        [MemberData(nameof(Formats))]
        public void AFailureIsReportedBeforeItThrows(string format)
        {
            var failures = new List<ExcelParseFailure>();
            ExcelParser<Trade> parser = Parser(generated: false, new ExcelParserOptions { OnParseFailure = failures.Add, ThrowOnParseFailure = true });

            ExcelParseException exception = Assert.Throws<ExcelParseException>(() => FormatFile.Parse(format, Trades(format), parser));

            Assert.Equal(Expected[..1], failures);
            Assert.Equal(Expected[0], new ExcelParseFailure(exception.Row, exception.ColumnName, exception.RawValue));
        }

        [Theory]
        [MemberData(nameof(Formats))]
        public void ARequiredColumnThrowsAfterTheReportUnlessItAllowsEmpty(string format)
        {
            var failures = new List<ExcelParseFailure>();
            var options = new ExcelParserOptions { OnParseFailure = failures.Add };
            byte[] file = FormatFile.Write(format, FormatFile.Text("Quantity"), FormatFile.Text("dez"), FormatFile.Text("7"));
            ExcelParseFailure expected = new(2, "Quantity", "dez");

            Assert.Throws<ExcelParseException>(() => FormatFile.Parse(format, file, ExcelParser.FromAttributes<RequiredTrade>(options)));
            Assert.Equal([expected], failures);

            failures.Clear();
            List<LenientTrade> rows = FormatFile.Parse(format, file, ExcelParser.FromAttributes<LenientTrade>(options));
            Assert.Equal([0, 7], rows.Select(static row => row.Quantity));
            Assert.Equal([expected], failures);
        }

        [Theory]
        [MemberData(nameof(Formats))]
        public void AParallelReadRejectsTheCallback(string format)
        {
            ExcelParser<Trade> parser = Parser(generated: false, new ExcelParserOptions { OnParseFailure = static _ => { } });
            var options = new SheetParallelOptions { HeaderRow = 1 };
            bool isCsv = string.Equals(format, "csv", StringComparison.Ordinal);
            using IExcelWorkbook workbook = Excel.Open(Trades(format), isCsv ? ExcelFileFormat.Csv : ExcelFileFormat.Unknown);
            IExcelSheet sheet = workbook.FirstSheet;

            Assert.Throws<ArgumentException>("parser", () => SheetParallel.ParseAsync(sheet, parser, ct: Ct));
            Assert.Throws<ArgumentException>("parser", () => { _ = SheetParallel.ForEachAsync(sheet, parser, static _ => { }, options, Ct); });
            Assert.Throws<ArgumentException>("parser", () => { _ = SheetParallel.AggregateAsync<Count, Trade>(sheet, parser, options, Ct); });
        }
    }
}
