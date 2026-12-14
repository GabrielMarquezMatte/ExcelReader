using System.Globalization;
using System.Text;
using ExcelReader.Core.Parser;
using ExcelReader.Core.Parser.ParallelCsv;
using ExcelReader.Core.Parser.SheetPipeline;
using ExcelReader.Core.Reader;
using ExcelReader.Core.Reader.Csv;
using ExcelReader.Core.Reader.Xlsb;
using ExcelReader.Core.Reader.Xlsx;
using ExcelReader.Core.Writer;
using ExcelReader.Core.Writer.Xlsx;
using ExcelReader.Tests.Reader.Tables;
using B = ExcelReader.Tests.Reader.Xlsb.Biff12Build;

namespace ExcelReader.Tests.Parser
{
    public partial class RowNumberTests
    {
        private sealed class Item
        {
            [ExcelRowNumber]
            public int Line { get; set; }

            public int Qty { get; set; }
        }

        private sealed class RequiredItem
        {
            [ExcelRequired]
            public int Qty { get; set; }

            public string? Note { get; set; }
        }

        [ExcelSerializable]
        public partial class GeneratedItem
        {
            [ExcelRowNumber]
            public int Line { get; init; }

            public int Qty { get; set; }
        }

        private sealed class TwoRowNumbers
        {
            [ExcelRowNumber]
            public int First { get; set; }

            [ExcelRowNumber]
            public int Second { get; set; }
        }

        private sealed class TextRowNumber
        {
            [ExcelRowNumber]
            public string? Line { get; set; }
        }

        private sealed class Lines : IRowAccumulator<Lines, Item>
        {
            public List<int> Items { get; } = [];

            public void Add(Item model)
            {
                Items.Add(model.Line);
            }

            public void Merge(Lines following)
            {
                Items.AddRange(following.Items);
            }
        }

        private static CancellationToken Ct => TestContext.Current.CancellationToken;

        private const string QtyHeader = """<row r="1"><c r="A1" t="inlineStr"><is><t>Qty</t></is></c><c r="B1" t="inlineStr"><is><t>Note</t></is></c></row>""";

        // Row 3 is completely empty, so the file has no <row r="3"> at all.
        private static MemoryStream GapXlsx(string row4Qty = """<c r="A4"><v>20</v></c>""")
        {
            return WorkbookBuilder.Build(QtyHeader + """<row r="2"><c r="A2"><v>10</v></c></row>""" + $"""<row r="4">{row4Qty}<c r="B4" t="inlineStr"><is><t>x</t></is></c></row>""");
        }

        private static string Gapped(int lastRow, Func<int, string> qty, bool withR = true)
        {
            var sb = new StringBuilder(withR ? QtyHeader : QtyHeader.Replace(" r=\"1\"", "", StringComparison.Ordinal));
            for (int r = 2; r <= lastRow; r++)
            {
                if (withR && r % 7 == 0)
                {
                    continue;
                }
                string open = withR ? string.Create(CultureInfo.InvariantCulture, $"<row r=\"{r}\">") : "<row>";
                sb.Append(CultureInfo.InvariantCulture, $"{open}<c r=\"A{r}\"{qty(r)}</c></row>");
            }
            return sb.ToString();
        }

        private static string Number(int r)
        {
            return string.Create(CultureInfo.InvariantCulture, $"><v>{r}</v>");
        }

        [Fact]
        public void XlsxGivesTheSheetRowAcrossAMissingRow()
        {
            using MemoryStream ms = GapXlsx();
            using XlsxWorkbook workbook = Excel.FromXlsx(ms);

            Item[] items = [.. ExcelParser.FromAttributes<Item>().Parse(workbook.FirstSheet)];

            Assert.Equal([2, 4], items.Select(static item => item.Line));
            Assert.Equal([10, 20], items.Select(static item => item.Qty));
        }

        [Fact]
        public async Task XlsxGivesTheSheetRowAcrossAMissingRowAsync()
        {
            using MemoryStream ms = GapXlsx();
            await using XlsxWorkbook workbook = await Excel.FromXlsxAsync(ms, ct: Ct);

            List<int> lines = [];
            await foreach (Item item in ExcelParser.FromAttributes<Item>().Parse(workbook.FirstSheet).WithCancellation(Ct))
            {
                lines.Add(item.Line);
            }

            Assert.Equal([2, 4], lines);
        }

        [Fact]
        public async Task AParseFailureReportsTheSheetRowAcrossAMissingRow()
        {
            using MemoryStream ms = GapXlsx("""<c r="A4" t="inlineStr"><is><t>oops</t></is></c>""");
            using XlsxWorkbook workbook = Excel.FromXlsx(ms);
            ExcelParser<Item> parser = ExcelParser.FromAttributes<Item>(new ExcelParserOptions { ThrowOnParseFailure = true });

            ExcelParseException sync = Assert.Throws<ExcelParseException>(() => parser.Parse(workbook.FirstSheet).ToList());
            ExcelParseException async = await Assert.ThrowsAsync<ExcelParseException>(async () =>
            {
                await foreach (Item _ in parser.Parse(workbook.FirstSheet).WithCancellation(Ct))
                {
                }
            });

            Assert.Equal(4, sync.Row);
            Assert.Equal("Qty", sync.ColumnName);
            Assert.Equal(4, async.Row);
        }

        [Fact]
        public void AMissingRequiredValueReportsTheSheetRowAcrossAMissingRow()
        {
            using MemoryStream ms = GapXlsx(row4Qty: "");
            using XlsxWorkbook workbook = Excel.FromXlsx(ms);

            ExcelParseException ex = Assert.Throws<ExcelParseException>(() => ExcelParser.FromAttributes<RequiredItem>().Parse(workbook.FirstSheet).ToList());

            Assert.Equal(4, ex.Row);
            Assert.Equal("Qty", ex.ColumnName);
        }

        [Fact]
        public void AFormatAgnosticSheetGivesTheSheetRow()
        {
            using MemoryStream ms = GapXlsx();
            using IExcelWorkbook workbook = Excel.FromXlsx(ms);

            Item[] items = [.. ExcelParser.FromAttributes<Item>().Parse(workbook.FirstSheet)];

            Assert.Equal([2, 4], items.Select(static item => item.Line));
        }

        [Fact]
        public void TheGeneratedMapGivesTheSheetRowThroughAnInitAccessor()
        {
            using MemoryStream ms = GapXlsx();
            using XlsxWorkbook workbook = Excel.FromXlsx(ms);

            GeneratedItem[] items = [.. ExcelParser.Generated<GeneratedItem>().Parse(workbook.FirstSheet)];

            Assert.Equal([2, 4], items.Select(static item => item.Line));
            Assert.Equal([10, 20], items.Select(static item => item.Qty));
        }

        [Fact]
        public void ABuilderMapGivesTheSheetRow()
        {
            using MemoryStream ms = GapXlsx();
            using XlsxWorkbook workbook = Excel.FromXlsx(ms);
            ExcelParser<Item> parser = ExcelParser.Build<Item>(builder => builder
                .Factory(static () => new Item())
                .RowNumber(static (ref Item item, int line) => item.Line = line)
                .Property(["Qty"], ExcelCellReaders.Parsable, static (ref Item item, int qty) => item.Qty = qty));

            Item[] items = [.. parser.Parse(workbook.FirstSheet)];

            Assert.Equal([2, 4], items.Select(static item => item.Line));
        }

        [Fact]
        public void ABuilderTakesOneRowNumberBinding()
        {
            var builder = new ExcelRowMapBuilder<Item>().RowNumber(static (ref Item item, int line) => item.Line = line);

            Assert.Throws<InvalidOperationException>(() => builder.RowNumber(static (ref Item item, int line) => item.Qty = line));
        }

        [Fact]
        public void ReflectionRejectsAnInvalidRowNumberProperty()
        {
            using MemoryStream ms = GapXlsx();
            using XlsxWorkbook workbook = Excel.FromXlsx(ms);

            Assert.Throws<InvalidOperationException>(() => ExcelParser.FromAttributes<TwoRowNumbers>().Parse(workbook.FirstSheet).ToList());
            Assert.Throws<InvalidOperationException>(() => ExcelParser.FromAttributes<TextRowNumber>().Parse(workbook.FirstSheet).ToList());
        }

        [Fact]
        public void XlsbGivesTheSheetRowAcrossAMissingRow()
        {
            using MemoryStream ms = RowIndexTests.XlsbSheet(
            [
                .. B.Record(Brt.RowHdr, B.U32(0)), .. B.Record(Brt.CellSt, B.CellSt(0, 0, "Qty")),
                .. B.Record(Brt.RowHdr, B.U32(1)), .. B.Record(Brt.CellRk, B.CellRk(0, 0, (10u << 2) | 0x02)),
                .. B.Record(Brt.RowHdr, B.U32(3)), .. B.Record(Brt.CellSt, B.CellSt(0, 0, "oops")),
                .. B.Record(Brt.EndSheetData),
            ]);
            using XlsbWorkbook workbook = Excel.FromXlsb(ms);

            Item[] items = [.. ExcelParser.FromAttributes<Item>().Parse(workbook.FirstSheet)];
            ExcelParseException ex = Assert.Throws<ExcelParseException>(() =>
                ExcelParser.FromAttributes<Item>(new ExcelParserOptions { ThrowOnParseFailure = true }).Parse(workbook.FirstSheet).ToList());

            Assert.Equal([2, 4], items.Select(static item => item.Line));
            Assert.Equal(4, ex.Row);
        }

        [Fact]
        public async Task CsvGivesTheRecordPositionSequentiallyAndInParallel()
        {
            var csv = new StringBuilder("Qty\n");
            for (int i = 0; i < 200; i++)
            {
                csv.Append(i % 9 == 0 ? "\n" : string.Create(CultureInfo.InvariantCulture, $"{i}\n"));
            }
            byte[] bytes = Encoding.UTF8.GetBytes(csv.ToString());
            using CsvReader reader = Excel.FromCsv(new MemoryStream(bytes));
            ExcelParser<Item> parser = ExcelParser.FromAttributes<Item>();
            Item[] sequential = [.. parser.Parse(reader.FirstSheet)];

            foreach (int chunkSize in new[] { 7, 64 })
            {
                List<Item> parallel = [];
                await foreach (Item item in ParallelCsvFactory.CreateWithChunkSize(bytes, 4, chunkSize, null, parser, Ct))
                {
                    parallel.Add(item);
                }
                Assert.Equal(sequential.Select(static item => item.Line), parallel.Select(static item => item.Line));
            }
            Assert.Equal(3, sequential[0].Line);
            Assert.Equal(sequential[^1].Qty + 2, sequential[^1].Line);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public async Task TheSheetPipelineGivesTheSequentialRowNumbers(bool withR)
        {
            using MemoryStream ms = WorkbookBuilder.Build(Gapped(400, Number, withR));
            using XlsxWorkbook workbook = Excel.FromXlsx(ms);
            ExcelParser<Item> parser = ExcelParser.FromAttributes<Item>();
            Item[] parsed = [.. parser.Parse(workbook.FirstSheet)];
            int[] expected = [.. parsed.Select(static item => item.Line)];
            SheetPipelineSource source = SheetPipelineSource.Create(workbook.FirstSheet)!;

            foreach (int chunkBytes in new[] { 64, 96, 400 })
            {
                List<int> actual = [];
                await foreach (Item item in SheetRowProjection<Item>.ParseAsync(source, parser, isDate1904: false, 4, chunkBytes, Ct))
                {
                    Assert.Equal(item.Qty, item.Line);
                    actual.Add(item.Line);
                }
                Assert.Equal(expected, actual);
            }
            Assert.Equal(withR ? 400 - 1 - (400 / 7) : 399, expected.Length);
        }

        [Fact]
        public async Task TheXlsbSheetPipelineGivesTheSheetRow()
        {
            List<byte> sheet = [.. B.Record(Brt.RowHdr, B.U32(0)), .. B.Record(Brt.CellSt, B.CellSt(0, 0, "Qty"))];
            for (uint r = 2; r <= 400; r++)
            {
                if (r % 7 == 0)
                {
                    continue;
                }
                sheet.AddRange(B.Record(Brt.RowHdr, B.U32(r - 1)));
                sheet.AddRange(B.Record(Brt.CellRk, B.CellRk(0, 0, (r << 2) | 0x02)));
            }
            sheet.AddRange(B.Record(Brt.EndSheetData));
            using MemoryStream ms = RowIndexTests.XlsbSheet([.. sheet]);
            using XlsbWorkbook workbook = Excel.FromXlsb(ms);
            ExcelParser<Item> parser = ExcelParser.FromAttributes<Item>();
            SheetPipelineSource source = SheetPipelineSource.Create(workbook.FirstSheet)!;

            foreach (int chunkBytes in new[] { 32, 96, 400 })
            {
                int count = 0;
                await foreach (Item item in SheetRowProjection<Item>.ParseAsync(source, parser, isDate1904: false, 4, chunkBytes, Ct))
                {
                    Assert.Equal(item.Qty, item.Line);
                    count++;
                }
                Assert.Equal(400 - 1 - (400 / 7), count);
            }
        }

        [Fact]
        public async Task ThePartitionedAggregateGivesTheSheetRow()
        {
            using MemoryStream ms = WorkbookBuilder.Build(Gapped(400, Number));
            using XlsxWorkbook workbook = Excel.FromXlsx(ms);
            ExcelParser<Item> parser = ExcelParser.FromAttributes<Item>();
            Item[] parsed = [.. parser.Parse(workbook.FirstSheet)];
            int[] expected = [.. parsed.Select(static item => item.Line)];
            SheetPipelineSource source = SheetPipelineSource.Create(workbook.FirstSheet)!;

            Lines lines = await SheetPipelineRunner.AggregateAsync(
                source, MappedAggregation<Lines, Item>.Unbound, MappedAggregation<Lines, Item>.Binder(parser, parser.Info, false, 1), 1, 4, 96, Ct);

            Assert.Equal(expected, lines.Items);
        }

        [Fact]
        public async Task ThePipelineReportsTheSheetRowOfAFailureAcrossMissingRows()
        {
            using MemoryStream ms = WorkbookBuilder.Build(Gapped(300, static r => r == 211 ? " t=\"inlineStr\"><is><t>oops</t></is>" : Number(r)));
            using XlsxWorkbook workbook = Excel.FromXlsx(ms);
            ExcelParser<Item> parser = ExcelParser.FromAttributes<Item>(new ExcelParserOptions { ThrowOnParseFailure = true });
            SheetPipelineSource source = SheetPipelineSource.Create(workbook.FirstSheet)!;

            ExcelParseException sequential = Assert.Throws<ExcelParseException>(() => parser.Parse(workbook.FirstSheet).ToList());
            ExcelParseException parallel = await Assert.ThrowsAsync<ExcelParseException>(async () =>
            {
                await foreach (Item _ in SheetRowProjection<Item>.ParseAsync(source, parser, isDate1904: false, 4, 128, Ct))
                {
                }
            });
            ExcelParseException aggregate = await Assert.ThrowsAsync<ExcelParseException>(() => SheetPipelineRunner.AggregateAsync(
                source, MappedAggregation<Lines, Item>.Unbound, MappedAggregation<Lines, Item>.Binder(parser, parser.Info, false, 1), 1, 4, 128, Ct));

            Assert.Equal(211, sequential.Row);
            Assert.Equal(211, parallel.Row);
            Assert.Equal(211, aggregate.Row);
        }

        [Fact]
        public async Task RecordWritersSkipTheRowNumberProperty()
        {
            var stream = new MemoryStream();
            await using (var writer = XlsxWorkbookWriter.Create(stream, leaveOpen: true))
            {
                await using var sheet = writer.AddSheet("S");
                await sheet.WriteRecordsAsync([new Item { Line = 9, Qty = 1 }], ExcelRecordLayout.FromAttributes<Item>(), Ct);
            }
            stream.Position = 0;
            using XlsxWorkbook workbook = Excel.FromXlsx(stream);
            using XlsxWorkbook.Enumerator rows = workbook.FirstSheet.GetEnumerator();

            Assert.True(rows.MoveNext());
            List<string> headers = [];
            foreach (RowCell cell in rows.Current.Cells)
            {
                headers.Add(cell.Value.GetString());
            }
            Assert.Equal(["Qty"], headers);
        }
    }
}
