import { CellError } from "../src/rows.js";

export const WRITE_FORMATS = ["xlsx", "xlsb", "xls", "csv"];

const TABLE = [
  ["Name", "Amount", "Paid", "When"],
  ["Ana", 1234.5, true, new Date("2024-01-02T03:04:05Z")],
  ['<&"> 😀 Zoë', -3, false, new Date("1999-12-31T00:00:00Z")],
  ["gap", null, undefined, new Date("2024-06-30T12:00:00Z")],
  [" padded ", 0.1, true],
];

export function sheetsFor(format) {
  if (format === "csv") {
    return [{ rows: TABLE }];
  }
  return [{ name: "Data", rows: TABLE }, { rows: [[new CellError("#N/A")]] }];
}
