import assert from "node:assert/strict";
import { test } from "node:test";
import * as api from "@excelreader/excelreader";
import { read } from "./fixtures.js";
import { password, scenarios } from "./scenarios.js";

const STYLED_ROWS = [
  ["Product", "Price", "When"],
  ["Pen", 2.5, "2024-01-02T03:04:05.000Z"],
  ["Notebook", 1234.5, "2024-01-02T00:00:00.000Z"],
];

const EXPECTED = {
  sheetsAndTables: {
    sheets: [
      { name: "Shown", visibility: "visible" },
      { name: "Hidden", visibility: "hidden" },
      { name: "Deep", visibility: "veryHidden" },
    ],
    deep: [["Deep"]],
    sales: {
      name: "Sales",
      sheet: "Data",
      firstRow: 3,
      lastRow: 7,
      firstColumn: 2,
      lastColumn: 4,
      headerRowCount: 1,
      totalsRowCount: 1,
    },
    rows: [
      ["Product", "Qty", "Price"],
      ["Pen", 10, 2.5],
      ["Notebook", 4, 18.9],
      ["Pencil", 25, 1.2],
    ],
    records: [
      { Product: "Pen", Qty: 10, Price: 2.5 },
      { Product: "Notebook", Qty: 4, Price: 18.9 },
      { Product: "Pencil", Qty: 25, Price: 1.2 },
    ],
    noHeader: [
      { Column1: "a", Column2: 1 },
      { Column1: "b", Column2: 2 },
      { Column1: "c", Column2: 3 },
    ],
  },
  csvDialect: {
    windows1252: [["José", "São Paulo"], ["Ana", "a;b"]],
    detected: [["José", "São Paulo"], ["Ana", "a;b"]],
    quote: [["a,b", "c"]],
  },
  csvWritten: {
    dialect: [0xef, 0xbb, 0xbf, ...Buffer.from('é;"a;b";c\'d\r\n')],
    quote: [...Buffer.from("é,a;b,'c''d'\r\n")],
  },
  styledWorkbook: Object.fromEntries(["xlsx", "xlsb", "xls"].map((format) => [format, STYLED_ROWS])),
  writtenObjects: {
    derived: [["a", "b"], [1, "x"], [null, "y"]],
    chosen: [["x"], ["y"]],
  },
  password: {
    agileXlsx: true,
    agileXlsb: true,
    standardXlsx: true,
    wrong: "PASSWORD_INCORRECT",
    missing: "PASSWORD_REQUIRED",
    unneeded: 101,
    broken: "READ_FAILED",
    limited: "READ_FAILED",
    written: Object.fromEntries(
      ["xlsx", "xlsb"].map((format) => [format, { rows: STYLED_ROWS, missing: "PASSWORD_REQUIRED" }]),
    ),
  },
  batches: {
    lengths: [40, 40, 21],
    sameRows: true,
    sameSheets: true,
    table: [["Product", "Qty", "Price"], ["Pen", 10, 2.5], ["Notebook", 4, 18.9], ["Pencil", 25, 1.2]],
    emptyCsv: [],
    closedWhileReading: true,
  },
  limits: {
    maxCellBytes: "READ_FAILED",
    maxZipEntries: "READ_FAILED",
    maxTotalDecompressedBytes: "READ_FAILED",
    maxSharedStringBytes: "READ_FAILED",
    maxCells: {
      rows: 5,
      records: "READ_FAILED",
      tooManyRows: "READ_FAILED",
      batches: [2, 2, 1],
      tooLongBatch: "READ_FAILED",
    },
    checksums: "READ_FAILED",
    unchecked: 101,
  },
};

for (const [name, run] of Object.entries({ ...scenarios, password })) {
  test(`scenario ${name}`, async () => {
    const result = await run(api, async (path) => new Uint8Array(read(path)));
    assert.deepEqual(JSON.parse(JSON.stringify(result)), EXPECTED[name]);
  });
}
