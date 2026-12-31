import assert from "node:assert/strict";
import { test } from "node:test";
import { toRecords } from "../src/records.js";

const HEADER = 1;

test("records keeps every column whatever the header says", () => {
  const [record] = toRecords([["__proto__", "a", "a", null, 7], [1, 2, 3, 4, 5]], HEADER);
  assert.deepEqual(Object.keys(record).sort(), ["7", "Column4", "__proto__", "a", "a_2"]);
  assert.equal(Object.getPrototypeOf(record), Object.prototype);
  assert.equal(Object.getOwnPropertyDescriptor(record, "__proto__").value, 1);
});

test("a suffix never overwrites a real header", () => {
  const [record] = toRecords([["a", "a_2", "a"], [1, 2, 3]], HEADER);
  assert.equal(record.a, 1);
  assert.equal(record.a_2, 2);
  assert.equal(Object.keys(record).length, 3);
});

test("short rows are filled and blank rows are dropped", () => {
  assert.deepEqual(toRecords([["a", "b"], [1], [null, null], []], HEADER), [{ a: 1, b: null }]);
});

test("cells beyond the header are kept", () => {
  assert.deepEqual(toRecords([["a"], [1, 2]], HEADER), [{ a: 1, Column2: 2 }]);
});

test("a column with neither header nor value gives no key", () => {
  const stray = new Array(16_384).fill(null);
  stray[16_383] = "x";
  const records = toRecords([["a", null, "b"], [1, null, 2], stray], HEADER);
  assert.deepEqual(records, [{ a: 1, b: 2, Column16384: null }, { a: null, b: null, Column16384: "x" }]);
});

test("a date in the header reads the same in every time zone", () => {
  const [record] = toRecords([[new Date(0)], [1]], HEADER);
  assert.deepEqual(record, { "1970-01-01T00:00:00.000Z": 1 });
});

test("many equal headers stay fast", () => {
  const [record] = toRecords([new Array(200_000).fill("a"), new Array(200_000).fill(1)], HEADER);
  assert.equal(Object.keys(record).length, 200_000);
});

test("counts every key of every record against the limit", () => {
  const rows = [["a", "b", "c"], [1], [2]];
  assert.equal(toRecords(rows, HEADER, 6).length, 2);
  assert.throws(() => toRecords(rows, HEADER, 5), { code: "READ_FAILED", message: /limits\.maxCells/ });
});

test("no rows gives no records", () => {
  assert.deepEqual(toRecords([], HEADER), []);
});
