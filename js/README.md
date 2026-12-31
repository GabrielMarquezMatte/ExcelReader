# excelreader (JavaScript)

Read and write XLSX, XLSB, XLS and CSV from JavaScript. One package, two engines behind the same API:

| Runtime | Engine |
| --- | --- |
| Browser | WebAssembly, in a Web Worker |
| Node.js 20+ | ExcelReader's NativeAOT library, through [koffi](https://koffi.dev) |

```bash
npm install @excelreader/excelreader
```

For Node.js, npm also installs the native library of your platform: Windows x64, or macOS and Linux
(glibc and musl) on x64 and arm64.

## Usage

### Reading

```js
import { openWorkbook } from "@excelreader/excelreader";

const workbook = await openWorkbook(bytes); // Uint8Array or ArrayBuffer
console.log(workbook.sheets);               // [{ name: "Sheet1", visibility: "visible" }, ...]
await workbook.rows("Totals");              // [["Name", "Total"], ["Ana", 42]]
await workbook.records("Totals");           // [{ Name: "Ana", Total: 42 }]
await workbook.records(workbook.tables[0]); // the same, from an Excel table
await workbook.close();
```

In a browser the bytes come from `file.arrayBuffer()`. Node.js also takes a [path](#files-in-nodejs).

- `rows()` and `records()` take a sheet index, a sheet name, or an entry of `sheets` or `tables`, and read
  all of it into memory. A table is read without its totals row.
- `records()` uses the first row as keys. A column without a header becomes `Column1`, `Column2` and so on
  by position, and a repeated header gains `_2`, `_3`.
- JavaScript lists whole-number keys first, so a header such as `2024` moves to the front of a record, and of
  the columns when records are written back. Use `rows()` or `columns` where the order matters.
- `sheets` includes hidden sheets, with their `visibility`.
- CSV has no signature to detect: pass `{ format: "csv" }`. See [CSV](#csv) for other delimiters and encodings.
- Date cells become `Date` objects whose **UTC** fields hold the time shown in the sheet.
- Error cells become `CellError` objects, with the text in `code`.
- An encrypted workbook needs its [password](#passwords).

### Large sheets

```js
for await (const rows of workbook.batches("Totals", { rows: 5000 })) {
  await save(rows); // up to 5000 rows; 1000 by default
}
```

`batches()` never holds the whole sheet, and other work runs between one batch and the next. Leaving the
loop early is fine. For the 60,000 rows of the [comparison](#comparison-with-other-packages) below:

| | Node.js, time | Node.js, added memory | Chrome, time | Chrome, longest page freeze |
| --- | --- | --- | --- | --- |
| `rows()` | 126 ms | 84 MB | 579 ms | 258 ms |
| `batches()` | 148 ms | 26 MB | 622 ms | 63 ms |

### Writing

```js
import { writeWorkbook } from "@excelreader/excelreader";

const bytes = await writeWorkbook([
  { name: "People", rows: [["Name", "Joined"], ["Ana", new Date("2024-01-02T00:00:00Z")]] },
  { name: "Totals", rows: [[42, true, null]] },
]); // Uint8Array
```

- `format` is `"xlsx"` unless you pass `{ format: "xlsb" }`, `"xls"` or `"csv"`. A CSV takes one sheet.
- `rows` is an array or any other iterable, such as a generator. Each row is an array of the values
  `rows()` returns, so a sheet you read can be written back. Rows can also be [objects](#objects-widths-and-styles).
- `Date` objects are written from their **UTC** fields. A `CellError` is written as text.
- Excel tables, formulas and images cannot be written.

### Objects, widths and styles

```js
await writeWorkbook([{ rows: [{ Name: "Ana", Total: 42 }, { Name: "Rui", Total: 7 }] }]);

await writeWorkbook([
  {
    columns: [
      { key: "name", header: "Name", width: 20 },
      { key: "total", header: "Total", width: 12, style: { numberFormat: "#,##0.00" } },
    ],
    headerStyle: { bold: true, fontColor: "#FFFFFF", fillColor: "#1F4E78" },
    rows: [
      { name: "Ana", total: 42 },
      { name: "Rui", total: { value: -7, style: { numberFormat: "#,##0.00", fontColor: "#C00000" } } },
    ],
  },
]);
```

- Without `columns`, the keys of the first object become the columns and the header. A later object with
  another key fails, because its value would be lost: list the keys in `columns`, which ignores others.
- `columns` works with array rows too, by position.
- A cell's style replaces its column's; the two are not merged.
- A `Date` without a `numberFormat` is shown as `yyyy-mm-dd`, plus `hh:mm:ss` when it has a time. At
  midnight and with no style at all, it takes the date format of the computer that opens the file.
- `index.d.ts` lists every style property. A CSV ignores styles and widths.

### CSV

```js
await openWorkbook(bytes, { format: "csv", csv: { delimiter: ";", encoding: "windows-1252" } });
await openWorkbook(bytes, { format: "csv", csv: { delimiter: "auto" } }); // detects the delimiter and quote
await writeWorkbook(sheets, { format: "csv", csv: { delimiter: ";", bom: true } });
```

Every CSV cell is read as a string. Files are read and written with commas and UTF-8 unless told otherwise. Excel in countries that write
decimals with a comma saves and expects `;`. It also needs `bom: true` to read accented letters. Numbers are always
written with a point, which that Excel takes for text: for a file people will open in Excel, write XLSX.

### Passwords

```js
const workbook = await openWorkbook(bytes, { password: "hunter2" });
await writeWorkbook(sheets, { password: "hunter2" });
```

- The password is the one Excel asks for when opening an XLSX or XLSB file. An encrypted XLS file cannot
  be read, and XLS and CSV cannot be written with a password.
- A missing password fails with `PASSWORD_REQUIRED` and a wrong one with `PASSWORD_INCORRECT`. A file that is
  not encrypted ignores the password.
- In the browser, the first use of a password downloads a second module, about 980 KB with Brotli. Pages
  that use no password never request it.
- In Node.js on Linux, a password needs the system's OpenSSL (`libssl3` on Debian and Ubuntu). Slim images may
  not have it, and the call then fails with `NATIVE_UNAVAILABLE`.

### Files in Node.js

```js
import { openWorkbook, writeWorkbookFile } from "@excelreader/excelreader";

const workbook = await openWorkbook("report.xlsx"); // or a file: URL
await writeWorkbookFile("copy.xlsb", [{ name: "Copy", rows: await workbook.rows() }]);
await workbook.close();
```

- The file is read as needed instead of all at once, and stays open until `close()`.
- Reading recognizes the format by content, except for a path ending in `.csv`. Writing goes by the
  extension. `format` overrides both.
- In TypeScript with `"moduleResolution": "bundler"`, as in Next.js or SvelteKit, import from `@excelreader/excelreader/node`:
  under that setting `@excelreader/excelreader` has only the functions a browser has.
- `writeWorkbookFile` replaces an existing file only when the whole write succeeds. The new file takes the
  permissions of a file created in that directory, not those of the one it replaces.

### Limits

Reading has limits that stop a small file from expanding until memory runs out. Lower them for files
from strangers, or raise them for a large file you trust:

```js
await openWorkbook(bytes, { limits: { maxTotalDecompressedBytes: 64 * 1024 * 1024 } });
```

`index.d.ts` lists them with their defaults. Going over one fails with `READ_FAILED`.

`maxCells` counts empty cells too, because one value in the last column makes a row of 16,384. It
applies to each `rows()` and `records()` call and to each batch, so `batches()` reads a sheet of any
length within it.

### Errors

Failures throw `ExcelReaderError`, with a `code` to branch on. Arguments and options that
make no sense throw `TypeError` or `RangeError` before anything is read or written.

## Runtime notes

**Browser.** Needs Chrome or Edge 137, Firefox 131, Safari 18.4, or newer. Each open workbook owns a
worker, and `close()` ends it, which is what gives its memory back. Vite and webpack 5 bundle the
worker and the `.wasm` files without configuration. The writer and [password](#passwords) support are
separate files, downloaded on first use.

**Node.js.** The native library comes from an `@excelreader/native-*` optional dependency, for Windows
x64, macOS (x64, arm64) and Linux (glibc and musl, x64 and arm64). x64 needs a CPU with AVX2; the
process aborts on an older one. `rows()`, `records()` and writing block the event loop: read large sheets
with `batches()`, and write large workbooks in a `worker_threads` worker. Server bundlers must leave `@excelreader/excelreader` external, because it loads a native file.

## Comparison with other packages

Median of 5 rounds over one generated workbook of 60,000 rows by 10 columns, saved by Excel for the
reading tests. Every package read the same values, and every file written was read back and checked.
Measured on 2026-12-23 on a Ryzen 7 5700X with Windows 10 and Node.js 26; other data and machines will
give other ratios.

**Node.js**

| Package | Read XLSX | Read XLSB | Read XLS | Write XLSX | Added memory, read / write | File written |
| --- | --- | --- | --- | --- | --- | --- |
| excelreader | 121 ms | 117 ms | 115 ms | 120 ms | 84 / 38 MB | 2.5 MB |
| [hucre](https://www.npmjs.com/package/hucre) 1.4.0 | 800 ms | – | 259 ms | 664 ms | 253 / 289 MB | 3.3 MB |
| [read-excel-file](https://www.npmjs.com/package/read-excel-file) 9.3.32, [write-excel-file](https://www.npmjs.com/package/write-excel-file) 4.1.23 | 826 ms | – | – | 1057 ms | 177 / 189 MB | 4.1 MB |
| [SheetJS CE](https://docs.sheetjs.com) 0.20.3 | 1188 ms | 373 ms | 1472 ms | 1060 ms | 201 / 355 MB | 8.1 MB |
| [ExcelJS](https://www.npmjs.com/package/exceljs) 4.4.0 | 1470 ms | – | – | 2403 ms | 438 / 786 MB | 3.4 MB |

**Chrome, XLSX**

| Package | Read | Write | Longest page freeze, read / write | Download (Brotli) |
| --- | --- | --- | --- | --- |
| excelreader | 554 ms | 342 ms | 359 / 91 ms | 449 KB |
| hucre | 598 ms | 575 ms | 642 / 655 ms | 81 KB |
| read-excel-file, write-excel-file | 752 ms | 1583 ms | 646 / 935 ms | 33 KB |
| SheetJS CE | 948 ms | 845 ms | 986 / 895 ms | 127 KB |
| ExcelJS | 1119 ms | 2003 ms | 621 / 1226 ms | 196 KB |

- The Node.js rows compare native code with JavaScript, so `excelreader` needs a binary for your
  platform there, and the others do not.
- The download covers reading and writing. A page that only reads downloads about 341 KB of `excelreader`.
- The work is values only. ExcelJS and hucre also write images and tables, and read styles, which this
  package does not. For a page that reads small XLSX files, a smaller package is the better choice.

`bench` holds the benchmark; see [Development](#development) to run it.

## Development

```bash
npm install
npm run build:wasm                       # needs the .NET 11 SDK
python ../python/scripts/build_native.py # or any ExcelReader.Native build
EXCELREADER_NATIVE_LIB=/path/to/ExcelReader.Native.so npm test
npm run test:types                       # checks index.d.ts
```

The browser tests run in Chrome and in Firefox, found in their usual places or through `CHROME_PATH` and
`FIREFOX_PATH`. Safari is not tested.

`src/ExcelReader.Wasm` holds the WebAssembly project. Building it, or the whole solution, downloads the
NetWasm toolchain from NuGet.

`npm run stage -- <version> <native-dir> <output-dir>` lays out the packages to publish.
`<native-dir>` holds the `excelreader-native-*` files of a GitHub release. `npm run smoke -- <output-dir>` then
installs the result in an empty project and uses it. The release workflow does both and publishes.

To run the benchmark, set `EXCELREADER_NATIVE_LIB` as for the tests:

```bash
cd bench
npm install
pwsh fixtures.ps1     # saves the workbooks to read; needs Excel on Windows
npm run bench:node    # both take package names to measure fewer: -- hucre sheetjs
npm run bench:browser
```
