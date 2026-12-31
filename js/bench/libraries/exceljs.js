import ExcelJS from "exceljs";

export async function read(bytes) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  const rows = [];
  workbook.worksheets[0].eachRow((row) => rows.push(row.values));
  return rows;
}

export function write(rows) {
  const workbook = new ExcelJS.Workbook();
  workbook.addWorksheet("Sheet1").addRows(rows);
  return workbook.xlsx.writeBuffer();
}
