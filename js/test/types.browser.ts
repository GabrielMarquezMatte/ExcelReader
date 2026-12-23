// Compiled, never run, with the module resolution of a browser bundler.
import * as api from "excelreader";

// @ts-expect-error A browser has no paths.
await api.openWorkbook("a.xlsx");
// @ts-expect-error Only Node.js writes files.
await api.writeWorkbookFile("a.xlsx", []);
