import assert from "node:assert/strict";
import { test } from "node:test";
import * as api from "excelreader";
import { read } from "./fixtures.js";
import { scenarios } from "./scenarios.js";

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
};

for (const [name, run] of Object.entries(scenarios)) {
  test(`scenario ${name}`, async () => {
    const result = await run(api, async (path) => new Uint8Array(read(path)));
    assert.deepEqual(JSON.parse(JSON.stringify(result)), EXPECTED[name]);
  });
}
