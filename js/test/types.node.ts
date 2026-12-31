// Compiled, never run, with the module resolution of Node.js.
import { type Workbook, openWorkbook, writeWorkbookFile } from "@excelreader/excelreader";

const workbook: Workbook = await openWorkbook("a.csv", { csv: { delimiter: ";" } });
await openWorkbook(new URL("file:///a.xlsx"));
await openWorkbook(new Uint8Array());
await writeWorkbookFile("a.xlsx", [{ rows: await workbook.rows() }], { format: "xlsx" });
await writeWorkbookFile(new URL("file:///a.xlsx"), []);
