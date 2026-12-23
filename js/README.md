# excelreader (JavaScript)

Read and write XLSX, XLSB, XLS and CSV from JavaScript. One package, two engines behind the same API:

| Runtime | Engine |
| --- | --- |
| Browser | WebAssembly, in a Web Worker |
| Node.js 20+ | ExcelReader's NativeAOT library, through [koffi](https://koffi.dev) |

The package is not on npm yet.

## Usage

### Reading

```js
import { openWorkbook } from "excelreader";

const workbook = await openWorkbook(bytes); // Uint8Array or ArrayBuffer
console.log(workbook.sheets);               // ["Sheet1", "Totals"]
for (const row of await workbook.rows("Totals")) {
  console.log(row);                         // ["Ana", 42, true, Date, null]
}
await workbook.close();
```

In Node.js the bytes come from `readFile(path)`; in a browser, from `file.arrayBuffer()`.

- `rows()` takes a sheet index or name and reads the whole sheet into memory.
- CSV has no signature to detect: pass `{ format: "csv" }`.
- Date cells become `Date` objects whose **UTC** fields hold the time shown in the sheet.
- Error cells become `CellError` objects, with the text in `code`.
- Encrypted workbooks fail with `PASSWORD_REQUIRED`: this package cannot decrypt them.

### Writing

```js
import { writeWorkbook } from "excelreader";

const bytes = await writeWorkbook([
  { name: "People", rows: [["Name", "Joined"], ["Ana", new Date("2024-01-02T00:00:00Z")]] },
  { name: "Totals", rows: [[42, true, null]] },
]); // Uint8Array
```

- `format` is `"xlsx"` unless you pass `{ format: "xlsb" }`, `"xls"` or `"csv"`. A CSV takes one sheet.
- `rows` is an array or any other iterable, such as a generator. Each row is an array of the values
  `rows()` returns, so a sheet you read can be written back.
- `Date` objects are written from their **UTC** fields. A `CellError` is written as text.
- Cell styles, column widths and Excel tables are not available yet.

### Errors

Failures throw `ExcelReaderError`, with a `code` to branch on. Arguments of the wrong type throw
`TypeError`.

## Runtime notes

**Browser.** Needs Chrome or Edge 137, Firefox 131, Safari 18.4, or newer. Each open workbook owns a
worker, and `close()` ends it, which is what gives its memory back. Vite and webpack 5 bundle the
worker and the `.wasm` files without configuration. The writer is a separate file, downloaded on the
first `writeWorkbook` call.

**Node.js.** The native library comes from an `@excelreader/native-*` optional dependency, for Windows
x64, macOS (x64, arm64) and Linux (glibc and musl, x64 and arm64). x64 needs a CPU with AVX2; the
process aborts on an older one. Reading and writing block the event loop, so handle large workbooks in
a `worker_threads` worker. Server bundlers must leave `excelreader` external, because it loads a native file.

## Development

```bash
npm install
npm run build:wasm                       # needs the .NET 11 SDK
python ../python/scripts/build_native.py # or any ExcelReader.Native build
EXCELREADER_NATIVE_LIB=/path/to/ExcelReader.Native.so npm test
```

The browser tests need Chrome, found in its usual place or through `CHROME_PATH`.

`src/ExcelReader.Wasm` holds the WebAssembly project. It is not in `ExcelReader.slnx`, so building the
solution does not download its toolchain.

`npm run stage -- <version> <native-dir> <output-dir>` lays out the packages to publish.
`<native-dir>` holds the `excelreader-native-*` files of a GitHub release.
