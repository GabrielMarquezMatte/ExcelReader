import { read as readWorkbook, utils, write as writeWorkbook } from "xlsx";

export function read(bytes) {
  const workbook = readWorkbook(bytes, {
    dense: true,
    cellDates: true,
    cellFormula: false,
    cellHTML: false,
    cellText: false,
    UTC: true,
  });
  return utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { header: 1, raw: true, UTC: true });
}

export function write(rows) {
  const workbook = utils.book_new();
  utils.book_append_sheet(workbook, utils.aoa_to_sheet(rows, { dense: true, cellDates: true, UTC: true }), "Sheet1");
  return new Uint8Array(writeWorkbook(workbook, { type: "array", bookType: "xlsx", compression: true }));
}
