// Compiled, never run: npm run test:types checks index.d.ts from the outside.
import { type CellValue, type Row, type Sheet, type Table, openWorkbook, writeWorkbook } from "@excelreader/excelreader";

const workbook = await openWorkbook(new Uint8Array(), {
  format: "xlsx",
  limits: { maxCellBytes: 1024, maxZipEntries: 100, maxCells: 1000 },
  verifyZipChecksums: false,
  password: "hunter2",
});
await openWorkbook(new ArrayBuffer(0), { format: "csv", csv: { delimiter: "auto", encoding: "windows-1252" } });
const sheet: Sheet = workbook.sheets[0];
const table: Table = workbook.tables[0];
const rows: Row[] = await workbook.rows(sheet);
const records: Record<string, CellValue>[] = await workbook.records(table);
await workbook.rows();
await workbook.rows(0);
await workbook.records("Data");
for await (const batch of workbook.batches(sheet, { rows: 500 })) {
  const row: Row = batch[0];
  console.log(row);
}
await workbook.close();
await writeWorkbook([], { format: "xlsb", password: "hunter2" });

const bytes: Uint8Array = await writeWorkbook([{ name: sheet.name, rows }], {
  format: "csv",
  csv: { delimiter: ";", bom: true },
});
await writeWorkbook([
  {
    columns: [{ header: "Price", width: 12, style: { numberFormat: "0.00", border: { top: { style: "thin" } } } }],
    headerStyle: { bold: true, rotation: "stacked" },
    rows: [[1], [{ value: 2, style: { fillColor: "#FF0000" } }], [undefined]],
  },
  { rows: records },
  { rows: [{ a: 1, b: { value: null, style: {} } }, { a: 2 }] },
]);
console.log(records, bytes);

// @ts-expect-error A misspelled style would be lost.
await writeWorkbook([{ rows: [[{ value: 1, style: { colour: "#FF0000" } }]] }]);

// @ts-expect-error A sheet is an object, not its name.
workbook.sheets[0].toUpperCase();

interface Person {
  name: string;
  born: Date | null;
}
const people: Person[] = [];
await writeWorkbook([{ rows: people }]);
// @ts-expect-error A cell cannot hold a function.
await writeWorkbook([{ rows: [[() => 1]] }]);
