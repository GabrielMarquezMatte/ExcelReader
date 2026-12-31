import { openWorkbook, writeWorkbook } from "@excelreader/excelreader";

export async function read(bytes) {
  const workbook = await openWorkbook(bytes);
  const rows = await workbook.rows();
  await workbook.close();
  return rows;
}

export function write(rows) {
  return writeWorkbook([{ rows }]);
}
