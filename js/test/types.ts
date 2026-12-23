// Compiled, never run: npm run test:types checks index.d.ts from the outside.
import { type CellValue, type Row, type Sheet, type Table, openWorkbook, writeWorkbook } from "excelreader";

const workbook = await openWorkbook(new Uint8Array(), {
  format: "xlsx",
  limits: { maxCellBytes: 1024, maxZipEntries: 100 },
  verifyZipChecksums: false,
});
await openWorkbook(new ArrayBuffer(0), { format: "csv", csv: { delimiter: "auto", encoding: "windows-1252" } });
const sheet: Sheet = workbook.sheets[0];
const table: Table = workbook.tables[0];
const rows: Row[] = await workbook.rows(sheet);
const records: Record<string, CellValue>[] = await workbook.records(table);
await workbook.rows();
await workbook.rows(0);
await workbook.records("Data");
await workbook.close();

const bytes: Uint8Array = await writeWorkbook([{ name: sheet.name, rows }], {
  format: "csv",
  csv: { delimiter: ";", bom: true },
});
console.log(records, bytes);

// @ts-expect-error A sheet is an object, not its name.
workbook.sheets[0].toUpperCase();
