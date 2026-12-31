# Typed parsing

Binding worksheet or CSV rows to your own types: attributes, the compile-time
generator, the fluent API, converters, and the zero-copy `ref struct` path.

## Parse typed rows

`ExcelParser.FromAttributes<T>()` maps worksheet columns to the public settable properties of `T`. Columns match on the property name, or on `[ExcelColumn("header")]` aliases — repeat the attribute to accept several headers. The first row is the header by default.

<!-- snippet: parsing-attributes -->
```csharp
using ExcelReader.Core.Parser;
using ExcelReader.Core.Reader;

public sealed class ChangeRow
{
    [ExcelColumn("file")]
    public string File { get; set; } = "";

    [ExcelColumn("lines_added")]
    public int LinesAdded { get; set; }
}

using var workbook = Excel.FromXlsxFile("changes.xlsx");
var parser = ExcelParser.FromAttributes<ChangeRow>();

foreach (var item in parser.Parse(workbook.FirstSheet))
{
    Console.WriteLine($"{item.File}: +{item.LinesAdded}");
}
```

Built-in property types: `string`, `bool`, `DateTime`, `DateOnly`, `TimeOnly`, `TimeSpan`, `DateTimeOffset`, `Guid`, `char`, every integral and floating type plus `decimal`, and `enum`s (matched by member name or numeric value). Each also works as a `Nullable<T>`. Empty cells leave the property at its default; an unparseable cell is skipped (keeps the default) unless the column is required. `T` needs no parameterless-constructor constraint, so models with `required` members are supported, through both `FromAttributes` and the source generator. `required` alone does not make a column mandatory; that is what `[ExcelRequired]` does. A date or time stored as a number is read as an Excel serial; one stored as text (`11/25/2026`) is parsed with the parser's `Culture`, or only in the formats you list (see [Date formats](#date-formats)).

`Parse` also accepts the [`IExcelSheet`](xref:ExcelReader.Core.Reader.IExcelSheet) of the [`IExcelWorkbook`](xref:ExcelReader.Core.Reader.IExcelWorkbook) from [`Excel.Open`](xref:ExcelReader.Core.Reader.Excel.Open*), so you can parse without knowing the concrete format:

<!-- snippet: parsing-attributes-open -->
```csharp
using IExcelWorkbook workbook = Excel.Open("changes.xlsx"); // or .xlsb / .xls
foreach (var item in ExcelParser.FromAttributes<ChangeRow>().Parse(workbook.FirstSheet)) { /* ... */ }
```

## Generate typed maps at compile time (Native AOT / trimming)

[`ExcelParser.FromAttributes<T>`](xref:ExcelReader.Core.Parser.ExcelParser.FromAttributes*) and [`ExcelRecordLayout.FromAttributes<T>`](xref:ExcelReader.Core.Writer.ExcelRecordLayout.FromAttributes*) reflect over `T` (`GetProperties`, `MakeGenericMethod`), which trimming can break and Native AOT cannot run at all. The raw `Excel.From*` readers already use no reflection; mark a model `[ExcelSerializable]` to get the same guarantee for the typed layer — a source generator emits a compile-time map from the model's own `[ExcelColumn]`/`[ExcelRequired]`/`[ExcelFormat]`/`[ExcelConverter]`/`[ExcelIgnore]` attributes, and [`ExcelParser.Generated<T>`](xref:ExcelReader.Core.Parser.ExcelParser.Generated*)/[`ExcelRecordLayout.Generated<T>`](xref:ExcelReader.Core.Writer.ExcelRecordLayout.Generated*) read and write through that map instead of reflection:

<!-- snippet: parsing-generated -->
```csharp
using ExcelReader.Core.Parser;
using ExcelReader.Core.Reader;
using ExcelReader.Core.Writer;
using ExcelReader.Core.Writer.Xlsx;

[ExcelSerializable]                       // the model must be declared partial
public partial class ChangeRow
{
    [ExcelColumn("file")]
    public string File { get; set; } = "";

    [ExcelColumn("lines_added")]
    public int LinesAdded { get; set; }
}

using var workbook = Excel.FromXlsxFile("changes.xlsx");
foreach (var item in ExcelParser.Generated<ChangeRow>().Parse(workbook.FirstSheet))
{
    Console.WriteLine($"{item.File}: +{item.LinesAdded}");
}

var changes = new[] { new ChangeRow { File = "README.md", LinesAdded = 12 } };
await using var stream = File.Create("changes.xlsx");
await using var writer = XlsxWorkbookWriter.Create(stream);   // or XlsbWorkbookWriter / XlsWorkbookWriter / CsvWorkbookWriter
await using (var sheet = writer.AddSheet("Changes"))
{
    await sheet.WriteRecordsAsync(changes, ExcelRecordLayout.Generated<ChangeRow>());
}
```

Notes:

- `[ExcelSerializable]` requires the model — and every type it's nested inside, if any — to be `partial`; the generator emits into an additional part of the same declaration. A compile error (`EXR001`/`EXR002`) names exactly what to fix.
- Supported property types match `ExcelParser.FromAttributes<T>`'s: `string`, `bool`, `DateTime`, `DateOnly`, `TimeOnly`, `TimeSpan`, `DateTimeOffset`, `Guid`, `char`, every integral and floating type plus `decimal`, `enum`s, and `Nullable<T>` of each — plus `ReadOnlySpan<byte>`, which binds zero-copy through [`ExcelCellReaders.Utf8`](xref:ExcelReader.Core.Parser.ExcelCellReaders.Utf8*). The model may be a `ref struct`: mark it `ref partial struct` and the generator emits [`IExcelRowMap<T>`](xref:ExcelReader.Core.Parser.IExcelRowMap%601) on it like any other shape, so `ExcelParser.Generated<T>` and [`ExcelParser.Build<T>`](xref:ExcelReader.Core.Parser.ExcelParser.Build*) read it AOT-clean, as do the map-driven [`SheetParallel.ForEachAsync`](xref:ExcelReader.Core.Reader.SheetParallel.ForEachAsync*)/[`SheetParallel.AggregateAsync`](xref:ExcelReader.Core.Reader.SheetParallel.AggregateAsync*) overloads.
- The generator requires a build via `dotnet build`/the .NET SDK. Visual Studio's or `MSBuild.exe`'s .NET Framework host can't load it, so a project built only through those tools won't see generated code — build via the SDK, or fall back to `ExcelParser.FromAttributes<T>`/`ExcelRecordLayout.FromAttributes<T>` for that build path.
- `ExcelParser.Generated<T>` builds one map per model and reuses it for every reader, including CSV — unlike `ExcelParser.FromAttributes<T>`, which swaps in a text-only date reader specifically for CSV. A `[ExcelSerializable]` model reads `DateTime`/`DateOnly`/`TimeOnly` via [`ExcelCellReaders.DateTimeAuto`](xref:ExcelReader.Core.Parser.ExcelCellReaders.DateTimeAuto)/`DateOnlyAuto`/`TimeOnlyAuto`: an Excel serial number first, falling back to date/time text when the cell isn't numeric — so a CSV column round-trips through the library's own writer either way. The one edge case this can't distinguish: a CSV cell that's only digits (e.g. an Excel serial number typed as plain text) is always read as a serial number, never as date text. A property with `[ExcelFormat]` has no such difference: both paths accept the same CSV text.
- The attribute-based reflection path keeps working unchanged; `[ExcelSerializable]` is an additive, opt-in alternative for the same model shape, not a replacement.

## Map columns at runtime (fluent API)

`[ExcelColumn]`/`[ExcelRequired]` fix the mapping at compile time. When the mapping itself is a runtime decision — loaded from a config file, chosen by a user in a UI, or different per input file — build it with [`ExcelRowMapBuilder<T>`](xref:ExcelReader.Core.Parser.ExcelRowMapBuilder%601) through `ExcelParser.Build<T>` instead:

<!-- snippet: parsing-fluent -->
```csharp
using ExcelReader.Core.Parser;
using ExcelReader.Core.Reader;

public sealed class ChangeRow
{
    public string File { get; set; } = "";
    public int LinesAdded { get; set; }
}

var parser = ExcelParser.Build<ChangeRow>(builder => builder
    .Factory(() => new ChangeRow())
    .Property(["file"], ExcelCellReaders.String, (ref ChangeRow r, string v) => r.File = v)
    .Property(["lines_added"], ExcelCellReaders.Parsable, (ref ChangeRow r, int v) => r.LinesAdded = v));

using var workbook = Excel.FromXlsxFile("changes.xlsx");
foreach (var item in parser.Parse(workbook.FirstSheet))
{
    Console.WriteLine($"{item.File}: +{item.LinesAdded}");
}
```

The map is built once, when `Build` is called, from a fresh builder instance — never from a static per-type cache, so two parsers configured differently for the same `T` give different, correct results in the same process.

Bind a fixed column index instead of a header name with `PropertyAt` — for files with no header row at all:

<!-- snippet: parsing-fluent-index -->
```csharp
var parser = ExcelParser.Build<ChangeRow>(builder => builder
    .Factory(() => new ChangeRow())
    .PropertyAt(0, ExcelCellReaders.String, (ref ChangeRow r, string v) => r.File = v)
    .PropertyAt(1, ExcelCellReaders.Parsable, (ref ChangeRow r, int v) => r.LinesAdded = v));
```

A builder that uses `PropertyAt` skips the header-row step entirely — the first row is already data. Mixing `PropertyAt` with `Property`/`PropertyNullable`/`Converted` on the same builder throws, since one map can't both wait for a header row and skip it.

[`ExcelParser.BuildWithAttributeFallback<T>`](xref:ExcelReader.Core.Parser.ExcelParser.BuildWithAttributeFallback*) merges the builder's bindings with `[ExcelColumn]`/`[ExcelRequired]`-driven ones reflected from `T`: a builder binding replaces every attribute-driven property that shares one of its header names; a property whose header names none of the builder's bindings mention keeps its attribute-driven behavior. Useful for overriding just the one column that's a runtime decision without redeclaring the whole model — reuse one of the property's existing `[ExcelColumn]` names in the builder:

<!-- snippet: parsing-fluent-fallback -->
```csharp
var parser = ExcelParser.BuildWithAttributeFallback<ChangeRow>(builder => builder
    .Property(["file"], ExcelCellReaders.String, (ref ChangeRow r, string v) => r.File = v.ToUpperInvariant()));
```

The match is by header name, not by property identity: configuring a *different* header name for `File` would not override its attribute — both bindings would survive and `File` would be assigned twice on the same row.

`Build` is AOT-clean — `configure` is caller-written code wiring hand-picked readers and setters, no reflection. `BuildWithAttributeFallback` also reflects over `T` for the fallback half, so it carries the same `[RequiresUnreferencedCode]`/`[RequiresDynamicCode]` annotations as `FromAttributes`.

## Parser configuration

Pass an [`ExcelParserOptions`](xref:ExcelReader.Core.Parser.ExcelParserOptions) to control header handling and culture:

<!-- snippet: parsing-options -->
```csharp
using System.Globalization;
using ExcelReader.Core.Parser;

var options = new ExcelParserOptions
{
    HeaderRow = 1,                                   // 1-based row holding the headers
    ColumnNameComparer = StringComparer.OrdinalIgnoreCase,
    HeaderNormalization = HeaderNormalization.Trim | HeaderNormalization.CollapseSpaces,
    Culture = CultureInfo.GetCultureInfo("pt-BR"),   // parse "1.234,56" as 1234.56m
};

var parser = ExcelParser.FromAttributes<ChangeRow>(options);
```

`Culture` applies when parsing text-backed numeric/`Guid` cells (XLSX inline and shared strings); binary numeric cells (XLS/XLSB) carry a raw value and ignore it. [`HeaderNormalization`](xref:ExcelReader.Core.Parser.HeaderNormalization) flags (`Trim`, `CollapseSpaces`, `RemoveDiacritics`) are applied to both the sheet headers and the property names before matching.

## Date formats

Date text is parsed permissively by default. With `pt-BR`, `02/03` becomes March 2 of the current year; with the invariant culture, `02/03/2026` is February 3; and `3.2026` in a workbook's text cell, which reads as a number, becomes a day in January 1900. List the accepted formats with [`[ExcelFormat]`](xref:ExcelReader.Core.Parser.ExcelFormatAttribute) on a `DateTime`, `DateOnly` or `TimeOnly` property to refuse anything else:

<!-- snippet: parsing-date-formats -->
```csharp
public sealed class Trade
{
    [ExcelFormat("yyyy-MM-dd", "dd/MM/yyyy")]
    public DateOnly? Date { get; set; }

    [ExcelFormat("HH:mm")]
    public TimeOnly? Time { get; set; }
}
```

- A date or number cell of a workbook is read as before. The formats apply to every other cell, which includes every CSV field, and must match exactly: surrounding spaces, or a serial number stored as text, fail to parse.
- Formats use the parser's `Culture`, so `/` and `:` stand for that culture's separators. Quote them (`dd'/'MM'/'yyyy`) to require the character itself.
- In a map built with `ExcelParser.Build`, use [`ExcelCellReaders.DateOnlyExact`](xref:ExcelReader.Core.Parser.ExcelCellReaders.DateOnlyExact*), `DateTimeExact` or `TimeOnlyExact`.
- On another type, or next to `[ExcelConverter]`, the attribute throws `InvalidOperationException` when the sheet is parsed; with the generator it is compile error `EXR014`. Record writers ignore it.

## Unreadable cells

A cell that does not parse leaves its property at the default, just as an empty one does. `ExcelParserOptions.ThrowOnParseFailure` throws on the first such cell. To refuse row by row instead, set [`OnParseFailure`](xref:ExcelReader.Core.Parser.ExcelParserOptions.OnParseFailure), which receives the row, the column and the text of each one:

<!-- snippet: parsing-failures -->
```csharp
var failures = new List<ExcelParseFailure>();
var parser = ExcelParser.FromAttributes<ChangeRow>(new ExcelParserOptions { OnParseFailure = failures.Add });

using var workbook = Excel.FromXlsxFile("changes.xlsx");
foreach (var item in parser.Parse(workbook.FirstSheet))
{
    if (failures.Count == 0)
    {
        Console.WriteLine($"{item.File}: +{item.LinesAdded}");
        continue;
    }
    foreach (ExcelParseFailure failure in failures)
    {
        Console.WriteLine($"Row {failure.Row}, {failure.ColumnName}: cannot read '{failure.RawValue}'");
    }
    failures.Clear(); // the next row starts clean
}
```

- The callback runs while a row's model is built, so the failures of a row are in the list by the time the loop body sees it.
- `Row` is the number `[ExcelRowNumber]` gives, and `ColumnName` the property's first header name.
- It is called before `ThrowOnParseFailure` or `[ExcelRequired]` throws. To go on past a bad value in a required column, use `[ExcelRequired(AllowEmpty = true)]`.
- [`SheetParallel`](xref:ExcelReader.Core.Reader.SheetParallel) builds rows out of order, and may build one twice, so its methods throw `ArgumentException` for a parser that sets the callback.

## Required columns

Mark a property `[ExcelRequired]` to assert its column exists and carries a value:

<!-- snippet: parsing-required -->
```csharp
public sealed class Order
{
    [ExcelRequired]
    public int Id { get; set; }

    [ExcelRequired(AllowEmpty = true)]   // column must exist; blank cells allowed
    public string? Note { get; set; }
}
```

- A missing required header throws when the header row is read, listing every missing column.
- By default each data row must have a non-empty cell; the first blank throws, naming the column and row number. `AllowEmpty = true` relaxes this to column presence only.
- A value that does not parse throws as a blank does, unless `AllowEmpty = true`.
- A hand-edited sheet often keeps rows that hold only formatting, and each one is a blank data row. Set `ExcelParserOptions.SkipEmptyRows` to skip every row in which no bound column holds a value; row numbers in exceptions do not change. It is off by default.

## Row numbers

Mark an `int` property [`[ExcelRowNumber]`](xref:ExcelReader.Core.Parser.ExcelRowNumberAttribute) to receive the number of the row each model came from, for messages that point the user at a line of their sheet:

<!-- snippet: parsing-row-number -->
```csharp
public sealed class Order
{
    [ExcelRowNumber]
    public int Row { get; set; }   // 1-based sheet row, as Excel shows it

    public int Id { get; set; }
}
```

- For XLSX and XLSB the number is the sheet's own, the one Excel shows. A row left completely empty is not stored in the file, but it still counts: the data row after it keeps its number.
- CSV and XLS readers do not know that number, and give the position of the record instead, counting from 1 at the first record (or row) of the input.
- [`ExcelParseException.Row`](xref:ExcelReader.Core.Parser.ExcelParseException.Row) reports the same number for the row that failed.
- No column is read into the property, and record writers do not write it. A map built with `ExcelParser.Build` uses [`ExcelRowMapBuilder<T>.RowNumber`](xref:ExcelReader.Core.Parser.ExcelRowMapBuilder%601.RowNumber*) instead.

## Custom converters

For types the built-in parsers do not handle — money strings, custom formats, domain value objects — implement [`IExcelCellConverter<T>`](xref:ExcelReader.Core.Parser.IExcelCellConverter%601) and attach it with `[ExcelConverter]`. `T` must be the property's exact type. One instance is created and reused across all rows, so converters must be stateless.

<!-- snippet: parsing-converter -->
```csharp
using System.Globalization;
using ExcelReader.Core.Parser;
using ExcelReader.Core.Reader;

public sealed class BrlMoneyConverter : IExcelCellConverter<decimal>
{
    public bool TryConvert(in Cell cell, in ExcelRowContext context, out decimal value)
    {
        string text = cell.GetString().Replace("R$", "", StringComparison.Ordinal).Trim();
        return decimal.TryParse(text, NumberStyles.Currency, CultureInfo.GetCultureInfo("pt-BR"), out value);
    }
}

public sealed class Invoice
{
    [ExcelConverter(typeof(BrlMoneyConverter))]
    public decimal Total { get; set; }
}
```

Return `false` to signal a parse failure (the property keeps its default). Empty cells are skipped before the converter runs. `context` carries the workbook's date system (`IsDate1904`) and the parser culture (`FormatProvider`); to unit-test a converter, pass `new ExcelRowContext { IsDate1904 = false, FormatProvider = CultureInfo.InvariantCulture }`.

## Parse into a ref struct (zero-copy)

`ExcelParser.FromAttributes<T>` takes a `ref struct` model just as it takes a class or a struct — same attribute-driven column matching (`[ExcelColumn]`, `[ExcelRequired]`, `[ExcelConverter]`), but a `ReadOnlySpan<byte>` property binds directly to the cell's raw bytes instead of allocating a `string`:

<!-- snippet: parsing-ref-struct -->
```csharp
using System.Text;
using ExcelReader.Core.Parser;
using ExcelReader.Core.Reader;

public readonly ref struct ChangeRowRef
{
    public ReadOnlySpan<byte> File { get; init; }   // zero-copy — aliases the reader's row buffer
    public int LinesAdded { get; init; }
}

using var workbook = Excel.FromXlsxFile("changes.xlsx");

foreach (ChangeRowRef item in ExcelParser.FromAttributes<ChangeRowRef>().Parse(workbook.FirstSheet))
{
    Console.WriteLine($"{Encoding.UTF8.GetString(item.File)}: +{item.LinesAdded}");
}
```

The result of `Parse` supports `await foreach` (add `.WithCancellation(ct)` to pass a token), so a `ref struct` model can be parsed asynchronously — the rows are streamed via `MoveNextAsync` while the model stays a zero-copy `ref struct`:

<!-- snippet: parsing-ref-struct-async -->
```csharp
await using var workbook = await Excel.FromXlsxFileAsync("changes.xlsx");

await foreach (ChangeRowRef item in ExcelParser.FromAttributes<ChangeRowRef>().Parse(workbook.FirstSheet))
{
    Console.WriteLine($"{Encoding.UTF8.GetString(item.File)}: +{item.LinesAdded}");
}
```

A few differences from a class or struct model:

- **Span fields alias the reader's row buffer** — valid only until the next row. Copy them out (e.g. `Encoding.UTF8.GetString(span)`) if you need to keep the value past the loop body. Under `await foreach`, the same rule means the model can't be held across an `await` in the loop body.
- **The non-generic `IEnumerator.Current` throws.** `IEnumerable<T>` and `IAsyncEnumerable<T>` both accept a `ref struct` element type on net9.0+, so the sequence flows through them normally; only the legacy non-generic `IEnumerator.Current` cannot, because it would have to box. LINQ over a `ref struct` model is still out, since its operators do not carry the `allows ref struct` anti-constraint.
- **Not AOT/trim-safe** on this path, since it reflects over `T`'s properties and compiles setters at runtime. For an AOT-clean zero-copy model, mark the `ref partial struct` `[ExcelSerializable]` and read it with `ExcelParser.Generated<T>` — see [Generate typed maps at compile time](#generate-typed-maps-at-compile-time-native-aot--trimming).
- A regular `struct`/`class` model uses the same entry point — only a genuine `ref struct` model gets the extra zero-copy span-property binding.

