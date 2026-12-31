using System.Globalization;
using ExcelReader.Core.Parser;
using ExcelReader.Core.Reader;
using ExcelReader.Core.Reader.Xlsx;
using ExcelReader.Tests.Reader.Tables;

namespace ExcelReader.Tests.Parser
{
    public partial class DateFormatTests
    {
        private static readonly DateOnly March2 = new(2026, 3, 2);

        public static TheoryData<string, bool> FormatsAndMaps => new()
        {
            { "xlsx", false }, { "xlsx", true }, { "xlsb", false }, { "xlsb", true },
            { "xls", false }, { "xls", true }, { "csv", false }, { "csv", true },
        };

        public static TheoryData<string, bool> WorkbooksAndMaps => new()
        {
            { "xlsx", false }, { "xlsx", true }, { "xlsb", false }, { "xlsb", true }, { "xls", false }, { "xls", true },
        };

        [ExcelSerializable]
        public partial class Trade
        {
            [ExcelFormat("yyyy-MM-dd", "dd/MM/yyyy")]
            public DateOnly? Day { get; set; }

            [ExcelFormat("HH:mm")]
            public TimeOnly Hour { get; set; }

            [ExcelFormat("dd/MM/yyyy HH:mm")]
            public DateTime Stamp { get; set; }
        }

        private sealed class FormattedText
        {
            [ExcelFormat("yyyy")]
            public string Name { get; set; } = "";
        }

        private sealed class DayConverter : IExcelCellConverter<DateOnly>
        {
            public bool TryConvert(in Cell cell, in ExcelRowContext context, out DateOnly value)
            {
                value = default;
                return false;
            }
        }

        private sealed class FormattedAndConverted
        {
            [ExcelFormat("yyyy-MM-dd")]
            [ExcelConverter(typeof(DayConverter))]
            public DateOnly Day { get; set; }
        }

        private static ExcelParser<Trade> Parser(bool generated, string culture)
        {
            var options = new ExcelParserOptions { Culture = CultureInfo.GetCultureInfo(culture) };
            return generated ? ExcelParser.Generated<Trade>(options) : ExcelParser.FromAttributes<Trade>(options);
        }

        [Theory]
        [MemberData(nameof(FormatsAndMaps))]
        public void TextIsReadOnlyInTheListedFormats(string format, bool generated)
        {
            byte[] file = FormatFile.Write(format,
                FormatFile.Text("Day", "Hour", "Stamp"),
                FormatFile.Text("02/03/2026", "08:30", "02/03/2026 17:45"),
                FormatFile.Text("2026-03-02", "8:30", "2026-03-02 17:45"),
                FormatFile.Text("3.2026"),
                FormatFile.Text("02/03"),
                FormatFile.Text("46083", "0.5", "46083"),
                FormatFile.Text(" 02/03/2026"));

            foreach (string culture in new[] { "", "pt-BR", "en-US" })
            {
                List<Trade> rows = FormatFile.Parse(format, file, Parser(generated, culture));

                Assert.Equal([March2, March2, null, null, null, null], rows.Select(static row => row.Day));
                Assert.Equal([new TimeOnly(8, 30), default, default, default, default, default], rows.Select(static row => row.Hour));
                Assert.Equal([new DateTime(2026, 3, 2, 17, 45, 0), default, default, default, default, default], rows.Select(static row => row.Stamp));
            }
        }

        [Theory]
        [MemberData(nameof(WorkbooksAndMaps))]
        public void DateAndNumberCellsIgnoreTheFormats(string format, bool generated)
        {
            byte[] file = FormatFile.Write(format,
                FormatFile.Text("Day", "Hour", "Stamp"),
                static row =>
                {
                    row.Write(March2);
                    row.Write(new TimeOnly(8, 30));
                    row.Write(new DateTime(2026, 3, 2, 17, 45, 0));
                },
                static row =>
                {
                    row.Write(46083);
                    row.Write(0.75);
                    row.Write(46083.5);
                });

            List<Trade> rows = FormatFile.Parse(format, file, Parser(generated, "pt-BR"));

            Assert.Equal([March2, March2], rows.Select(static row => row.Day));
            Assert.Equal([new TimeOnly(8, 30), new TimeOnly(18, 0)], rows.Select(static row => row.Hour));
            Assert.Equal([new DateTime(2026, 3, 2, 17, 45, 0), new DateTime(2026, 3, 2, 12, 0, 0)], rows.Select(static row => row.Stamp));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void AnIsoDateCellIgnoresTheFormats(bool generated)
        {
            using MemoryStream ms = WorkbookBuilder.Build(
                """<row r="1"><c r="A1" t="inlineStr"><is><t>Stamp</t></is></c></row><row r="2"><c r="A2" t="d"><v>2026-03-02T17:45:00</v></c></row>""");
            using XlsxWorkbook workbook = Excel.FromXlsx(ms);

            Trade row = Assert.Single(Parser(generated, "pt-BR").Parse(workbook.FirstSheet).AsEnumerable());

            Assert.Equal(new DateTime(2026, 3, 2, 17, 45, 0), row.Stamp);
        }

        [Fact]
        public void TheReadersPlugIntoABuilderMap()
        {
            byte[] file = FormatFile.Write("csv", FormatFile.Text("Day"), FormatFile.Text("02.03.2026"), FormatFile.Text("02/03/2026"));
            ExcelParser<Trade> parser = ExcelParser.Build<Trade>(static builder => builder
                .Factory(static () => new Trade())
                .PropertyNullable(["Day"], ExcelCellReaders.DateOnlyExact("dd'.'MM'.'yyyy"), static (ref Trade row, DateOnly? day) => row.Day = day));

            Assert.Equal([March2, null], FormatFile.Parse("csv", file, parser).Select(static row => row.Day));
        }

        [Fact]
        public void AnEmptyFormatListIsRejected()
        {
            Assert.Throws<ArgumentException>("formats", static () => new ExcelFormatAttribute());
            Assert.Throws<ArgumentException>("formats", static () => new ExcelFormatAttribute("yyyy", ""));
            Assert.Throws<ArgumentNullException>("formats", static () => new ExcelFormatAttribute(null!));
            Assert.Throws<ArgumentException>("formats", static () => ExcelCellReaders.DateTimeExact());
            Assert.Throws<ArgumentException>("formats", static () => ExcelCellReaders.DateOnlyExact(""));
            Assert.Throws<ArgumentNullException>("formats", static () => ExcelCellReaders.TimeOnlyExact(null!));
        }

        [Fact]
        public void ReflectionRejectsAFormatItCannotApply()
        {
            byte[] file = FormatFile.Write("xlsx", FormatFile.Text("Name", "Day"));

            Assert.Throws<InvalidOperationException>(() => FormatFile.Parse("xlsx", file, ExcelParser.FromAttributes<FormattedText>()));
            Assert.Throws<InvalidOperationException>(() => FormatFile.Parse("xlsx", file, ExcelParser.FromAttributes<FormattedAndConverted>()));
        }
    }
}
