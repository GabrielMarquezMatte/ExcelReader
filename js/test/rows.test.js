import assert from "node:assert/strict";
import { test } from "node:test";
import { CellError, decodeRows } from "../src/rows.js";

const STRING = 1;
const NUMBER = 2;
const DATE = 3;
const BOOL = 4;
const ERROR = 6;

function int32(value) {
  const buffer = Buffer.alloc(4);
  buffer.writeInt32LE(value);
  return buffer;
}

function encode(...rows) {
  const parts = [int32(rows.length)];
  for (const cells of rows) {
    const row = [int32(cells.length)];
    for (const [column, type, text] of cells) {
      const value = Buffer.from(text);
      row.push(int32(column), int32(type), int32(value.length), value);
    }
    const body = Buffer.concat(row);
    parts.push(int32(body.length), body);
  }
  return Buffer.concat(parts);
}

function decodeCell(type, text, date1904 = false) {
  return decodeRows(encode([[0, type, text]]), date1904)[0][0];
}

test("fills the columns a row skips with null", () => {
  const rows = decodeRows(encode([[1, STRING, "b"], [3, NUMBER, "4"]], [], [[0, STRING, "é"]]), false);
  assert.deepEqual(rows, [[null, "b", null, 4], [], ["é"]]);
});

test("counts the empty cells a row skips, and an empty row, against the limit", () => {
  const blob = encode([[3, STRING, "x"]], [], [[1, STRING, "y"]]);
  assert.equal(decodeRows(blob, false, 0, 7).length, 3);
  assert.throws(() => decodeRows(blob, false, 0, 6), { code: "READ_FAILED", message: /limits\.maxCells/ });
});

test("converts booleans and errors", () => {
  assert.equal(decodeCell(BOOL, "1"), true);
  assert.equal(decodeCell(BOOL, "TRUE"), true);
  assert.equal(decodeCell(BOOL, "0"), false);
  assert.deepEqual(decodeCell(ERROR, "#DIV/0!"), new CellError("#DIV/0!"));
});

test("converts date serials", () => {
  const cases = [
    ["1", false, "1900-01-01T00:00:00.000Z"],
    ["59", false, "1900-02-28T00:00:00.000Z"],
    ["61", false, "1900-03-01T00:00:00.000Z"],
    ["45292.75", false, "2024-01-01T18:00:00.000Z"],
    ["0", true, "1904-01-01T00:00:00.000Z"],
  ];
  for (const [serial, date1904, expected] of cases) {
    assert.equal(decodeCell(DATE, serial, date1904).toISOString(), expected);
  }
});

test("reads ISO dates as the clock time written", () => {
  assert.equal(decodeCell(DATE, "2024-01-02T03:04:05").toISOString(), "2024-01-02T03:04:05.000Z");
  assert.equal(decodeCell(DATE, "2024-01-02").toISOString(), "2024-01-02T00:00:00.000Z");
  assert.equal(decodeCell(DATE, "2024-01-02T03:04:05+02:00").toISOString(), "2024-01-02T01:04:05.000Z");
});

test("keeps a date Excel cannot show as it was stored", () => {
  assert.equal(decodeCell(DATE, "-1"), -1);
  assert.equal(decodeCell(DATE, "2958466"), 2958466);
  assert.equal(decodeCell(DATE, "soon"), "soon");
});
