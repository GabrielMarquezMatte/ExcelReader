import assert from "node:assert/strict";
import { test } from "node:test";
import * as api from "@excelreader/excelreader";
import * as nodeApi from "@excelreader/excelreader/node";
import { ENCRYPTED, read } from "./fixtures.js";

const { openWorkbook } = api;

test("@excelreader/excelreader/node is the same module", () => {
  assert.equal(nodeApi.writeWorkbookFile, api.writeWorkbookFile);
});

test("reads typed cells", async () => {
  const workbook = await openWorkbook(read("RealExcel.xlsx"));
  const rows = await workbook.rows();
  assert.equal(rows.length, 101);
  assert.deepEqual(rows[0].slice(0, 2), ["Coluna1", "Coluna2"]);
  assert.deepEqual(rows[1].slice(0, 5), ["Valor1", new Date("2026-01-01T00:00:00Z"), 1, 0.1, 100]);
  await workbook.close();
});

test("refuses more bytes than the library can take, instead of reading some of them", async () => {
  await assert.rejects(openWorkbook(new Uint8Array(2 ** 31), { format: "csv" }), RangeError);
});

test("finds sheets by index and by name", async () => {
  const workbook = await openWorkbook(read("RealExcel.xlsx"));
  const first = await workbook.rows(0);
  assert.deepEqual(await workbook.rows(workbook.sheets[0].name.toUpperCase()), first);
  await assert.rejects(workbook.rows("missing"), RangeError);
  await assert.rejects(workbook.rows(workbook.sheets.length), RangeError);
  await assert.rejects(workbook.rows({ ...workbook.sheets[0] }), RangeError);
  await assert.rejects(workbook.rows(null), RangeError);
  await workbook.close();
});

test("reads CSV when asked to", async () => {
  const workbook = await openWorkbook(read("js/test/sample.csv"), { format: "csv" });
  assert.deepEqual(workbook.sheets, [{ name: "", visibility: "visible" }]);
  assert.deepEqual(workbook.tables, []);
  assert.deepEqual((await workbook.rows()).slice(0, 2), [["Name", "Note"], ["Ana", 'a, "b"']]);
  await workbook.close();
});

test("accepts an ArrayBuffer and rejects anything else", async () => {
  const workbook = await openWorkbook(new Uint8Array(read("RealExcel.xlsb")).buffer);
  assert.equal((await workbook.rows()).length, 101);
  await workbook.close();
  await assert.rejects(openWorkbook([1, 2]), TypeError);
  await assert.rejects(openWorkbook(new Uint8Array(), { format: "ods" }), TypeError);
});

test("reports failures by code", async () => {
  await assert.rejects(openWorkbook(read(ENCRYPTED)), { code: "PASSWORD_REQUIRED" });
  await assert.rejects(openWorkbook(Buffer.from("not a workbook")), { code: "READ_FAILED" });
  await assert.rejects(openWorkbook(new Uint8Array()), { code: "READ_FAILED" });
});

test("rejects reads after close", async () => {
  const workbook = await openWorkbook(read("RealExcel.xlsx"));
  await workbook.close();
  await workbook.close();
  await assert.rejects(workbook.rows(), { code: "CLOSED" });
});
