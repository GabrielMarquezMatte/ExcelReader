import assert from "node:assert/strict";
import { test } from "node:test";
import { CellError } from "../src/rows.js";
import { writeSheets } from "../src/sheets.js";

const MIDNIGHT = new Date("2024-01-02T00:00:00Z");
const WITH_TIME = new Date("2024-01-02T03:04:05Z");

/** Writes one sheet and returns the styles registered, and each cell with the style it was given. */
function record(sheet) {
  const styles = [];
  const calls = { columns: [], widths: [], cells: [], order: [] };
  let next = null;
  const cell = (value) => {
    calls.cells.push([value, next]);
    next = null;
  };
  writeSheets([sheet], {
    addStyle: (style) => styles.push(style),
    columnStyle(column, id) {
      calls.columns.push([column, styles[id - 1]]);
      calls.order.push("column");
    },
    columnWidth(column, width) {
      calls.widths.push([column, width]);
      calls.order.push("column");
    },
    styleNext(id) {
      next = id === 0 ? "general" : styles[id - 1];
    },
    startSheet: () => calls.order.push("sheet"),
    endSheet() {},
    startRow: () => calls.order.push("row"),
    endRow() {},
    empty: () => cell(null),
    string: cell,
    number: cell,
    boolean: cell,
    date: cell,
  });
  return { styles, ...calls };
}

const styleOf = (sheet) => record(sheet).cells[0][1];

test("a styled date without a number format still shows as a date", () => {
  const { cells } = record({ columns: [{ style: { bold: true } }], rows: [[WITH_TIME], [MIDNIGHT], [1]] });
  assert.equal(cells[0][1].fontFlags, 1);
  assert.equal(cells[0][1].numberFormat, "yyyy-mm-dd hh:mm:ss");
  assert.equal(cells[1][1].fontFlags, 1);
  assert.equal(cells[1][1].numberFormat, "yyyy-mm-dd");
  assert.equal(cells[2][1], null);
  assert.equal(styleOf({ rows: [[{ value: WITH_TIME, style: { italic: true } }]] }).numberFormat, "yyyy-mm-dd hh:mm:ss");
});

test("a time is never lost", () => {
  const { cells } = record({ rows: [[WITH_TIME], [MIDNIGHT], [new Date("1969-12-31T00:00:00Z")]] });
  assert.equal(cells[0][1].numberFormat, "yyyy-mm-dd hh:mm:ss");
  assert.equal(cells[1][1], null);
  assert.equal(cells[2][1], null);
});

test("a number format of its own is kept on a date", () => {
  const { cells } = record({ columns: [{ style: { numberFormat: "dd/mm" } }], rows: [[WITH_TIME]] });
  assert.equal(cells[0][1], null);
  assert.equal(styleOf({ rows: [[{ value: WITH_TIME, style: { numberFormat: "hh" } }]] }).numberFormat, "hh");
});

test("a cell style replaces its column's", () => {
  const { cells, columns } = record({
    columns: [{ style: { bold: true } }],
    rows: [[{ value: 1, style: { italic: true } }], [{ value: 2 }], [{ value: null, style: { fillColor: "#FF0000" } }]],
  });
  assert.equal(columns[0][1].fontFlags, 1);
  assert.equal(cells[0][1].fontFlags, 2);
  assert.deepEqual(cells[1], [2, null]);
  assert.equal(cells[2][0], null);
  assert.equal(cells[2][1].fillColor, 0xff0000);
});

test("the same style is registered once", () => {
  const style = { bold: true };
  const same = Array.from({ length: 1000 }, (_, i) => [{ value: i, style }]);
  const equal = Array.from({ length: 1000 }, (_, i) => [{ value: i, style: { bold: true } }]);
  assert.equal(record({ rows: same }).styles.length, 1);
  assert.equal(record({ rows: equal }).styles.length, 1);
});

test("the header has its own style, never its column's", () => {
  const columns = [{ header: "A", width: 20, style: { bold: true } }, {}];
  const plain = record({ columns, rows: [[1, 2]] });
  assert.deepEqual(plain.cells[0], ["A", "general"]);
  assert.deepEqual(plain.cells[1], [null, "general"]);
  assert.deepEqual(plain.widths, [[0, 20]]);
  assert.deepEqual(plain.order, ["sheet", "column", "column", "row", "row"]);
  assert.equal(record({ columns, headerStyle: { italic: true }, rows: [] }).cells[0][1].fontFlags, 2);
});

test("translates every property", () => {
  const style = styleOf({
    rows: [
      [
        {
          value: 1,
          style: {
            numberFormat: "0.00",
            fontName: "Arial",
            fontSize: 12.5,
            fontColor: "#0000ff",
            fillColor: "#FFEEDD",
            bold: true,
            italic: true,
            underline: true,
            strikethrough: true,
            horizontalAlignment: "centerContinuous",
            verticalAlignment: "top",
            wrapText: true,
            indent: 2,
            rotation: "stacked",
            border: { left: { style: "mediumDashDot", color: "#000000" }, bottom: { style: "thin" } },
          },
        },
      ],
    ],
  });
  assert.deepEqual(style, {
    numberFormat: "0.00",
    fontName: "Arial",
    fontFlags: 15,
    fontSize: 12.5,
    fontColor: 0x0000ff,
    fillColor: 0xffeedd,
    horizontalAlignment: 6,
    verticalAlignment: 1,
    wrapText: 1,
    indent: 2,
    rotation: 255,
    left: { style: 10, color: 0 },
    right: { style: 0, color: -1 },
    top: { style: 0, color: -1 },
    bottom: { style: 1, color: -1 },
  });
});

test("rejects a style that means nothing", () => {
  const cases = {
    colour: "#FFFFFF",
    fontColor: "red",
    fillColor: "#FFF",
    fontSize: 0,
    fontName: "",
    numberFormat: 0,
    bold: 1,
    horizontalAlignment: "middle",
    verticalAlignment: "toString",
    indent: 16,
    rotation: 91,
    border: { top: { style: "wavy" } },
  };
  for (const [name, value] of Object.entries(cases)) {
    const style = { [name]: value };
    const expected = { name: "TypeError", message: new RegExp(name) };
    assert.throws(() => record({ rows: [[{ value: 1, style }]] }), expected);
    assert.throws(() => record({ columns: [{ style }], rows: [] }), expected);
    assert.throws(() => record({ headerStyle: style, rows: [] }), expected);
  }
  assert.throws(() => record({ rows: [[{ value: 1, style: { border: { middle: {} } } }]] }), /middle/);
  assert.throws(() => record({ rows: [[{ value: 1, style: "bold" }]] }), TypeError);
});

test("rejects a sheet that means nothing", () => {
  assert.throws(() => record({ rows: [], visibility: "hidden" }), { name: "TypeError", message: /visibility/ });
  assert.throws(() => record({ rows: [], columns: { a: 1 } }), { name: "TypeError", message: /columns/ });
  assert.throws(() => record({ rows: [], columns: [{ title: "A" }] }), { name: "TypeError", message: /title/ });
  assert.throws(() => record({ rows: [], columns: [{ header: 1 }] }), { name: "TypeError", message: /header/ });
  for (const width of [-1, 256, NaN, "20"]) {
    assert.throws(() => record({ rows: [], columns: [{ width }] }), { name: "TypeError", message: /width/ });
  }
  assert.throws(() => record({ rows: [[{ value: 1, formula: "A1" }]] }), { name: "TypeError", message: /formula/ });
  assert.throws(() => record({}), { name: "TypeError", message: /rows/ });
});

test("an object row is read by key, whatever the key is", () => {
  const values = (sheet) => record(sheet).cells.map(([value]) => value);
  const proto = JSON.parse('{ "__proto__": 1 }');
  assert.deepEqual(values({ rows: [proto, {}] }), ["__proto__", 1, null]);
  assert.deepEqual(values({ columns: [{ key: "toString" }], rows: [{}] }), [null]);
  assert.deepEqual(values({ columns: [{ header: "A" }], rows: [{ A: new CellError("#N/A") }] }), ["A", "#N/A"]);
  class Point {
    get x() {
      return 7;
    }
  }
  assert.deepEqual(values({ columns: [{ key: "x" }], rows: [new Point()] }), [7]);
  assert.throws(() => values({ columns: [{ key: "a" }, { width: 9 }], rows: [{ a: 1 }] }), { name: "TypeError", message: /key/ });
});
