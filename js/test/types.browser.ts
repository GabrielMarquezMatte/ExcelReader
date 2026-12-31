// Compiled, never run, with the module resolution of a browser bundler.
import * as api from "@excelreader/excelreader";
import { openWorkbook, writeWorkbookFile } from "@excelreader/excelreader/node";

// @ts-expect-error A browser has no paths.
await api.openWorkbook("a.xlsx");
// @ts-expect-error Only Node.js writes files.
await api.writeWorkbookFile("a.xlsx", []);
// What a server built with a bundler imports, because its compiler cannot tell the two apart.
await writeWorkbookFile("a.xlsx", [{ rows: await (await openWorkbook("a.csv")).rows() }]);
