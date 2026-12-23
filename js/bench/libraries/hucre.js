import { read as readWorkbook } from "hucre";
import { writeXlsx } from "hucre/xlsx";

export async function read(bytes) {
  const workbook = await readWorkbook(bytes);
  return workbook.sheets[0].rows;
}

export function write(rows) {
  return writeXlsx({ sheets: [{ name: "Sheet1", rows }] });
}
