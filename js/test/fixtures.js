import { readFileSync } from "node:fs";

const root = new URL("../../", import.meta.url);
const data = "tests/ExcelReader.Tests/data";

export const WORKBOOKS = [
  { path: "RealExcel.xlsx" },
  { path: "RealExcel.xlsb" },
  { path: `${data}/sample.xlsx` },
  { path: `${data}/sheetjs-sample.xlsx` },
  { path: `${data}/excel-formula-strings.xls` },
  { path: `${data}/tables/tables.xlsb` },
  { path: "js/test/sample.csv", format: "csv" },
];

export const ENCRYPTED = `${data}/encrypted/agile-aes256-sha512.xlsx`;

export function read(path) {
  return readFileSync(new URL(path, root));
}
