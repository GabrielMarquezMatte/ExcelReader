import assert from "node:assert/strict";
import { test } from "node:test";
import { toReadOptions, toUtf8, toWriteOptions } from "../src/options.js";

const LIMITS = ["maxTotalDecompressedBytes", "maxCellBytes", "maxSharedStringBytes", "maxZipEntries", "maxCells"];

const readCsv = (csv) => toReadOptions({ format: "csv", csv });

test("rejects what would switch a limit off", () => {
  for (const name of LIMITS) {
    for (const value of [0, -1, 1.5, NaN, Infinity, "10", null]) {
      assert.throws(() => toReadOptions({ limits: { [name]: value } }), { name: "RangeError", message: new RegExp(name) });
    }
    assert.equal(toReadOptions({ limits: { [name]: 10 } })[name], 10);
    assert.equal(toReadOptions({ limits: { [name]: undefined } })[name], 0);
  }
  for (const name of ["maxCellBytes", "maxZipEntries"]) {
    assert.throws(() => toReadOptions({ limits: { [name]: 2 ** 31 } }), { name: "RangeError", message: new RegExp(name) });
  }
  assert.equal(toReadOptions({ limits: { maxSharedStringBytes: 2 ** 31 } }).maxSharedStringBytes, 2 ** 31);
});

test("rejects a delimiter that is not one ASCII character", () => {
  for (const delimiter of ["", ";;", "é", "\n", "\r", "\0", 59, null]) {
    assert.throws(() => readCsv({ delimiter }), { name: "TypeError", message: /delimiter/ });
    assert.throws(() => toWriteOptions({ format: "csv", csv: { delimiter } }), { name: "TypeError", message: /delimiter/ });
  }
  assert.throws(() => readCsv({ quote: "''" }), { name: "TypeError", message: /quote/ });
  assert.equal(readCsv({ delimiter: "\t" }).delimiter, 9);
  assert.equal(readCsv({ quote: "'" }).quote, 39);
});

test("rejects a dialect that contradicts itself", () => {
  assert.throws(() => readCsv({ delimiter: "auto", quote: "'" }), TypeError);
  assert.throws(() => readCsv({ delimiter: "'", quote: "'" }), TypeError);
  assert.throws(() => readCsv({ delimiter: '"' }), TypeError);
  assert.throws(() => toWriteOptions({ format: "csv", csv: { quote: "," } }), TypeError);
  assert.throws(() => toWriteOptions({ format: "csv", csv: { delimiter: "auto" } }), TypeError);
});

test("rejects CSV options for another format", () => {
  assert.throws(() => toReadOptions({ csv: { delimiter: ";" } }), { name: "TypeError", message: /csv/ });
  assert.throws(() => toWriteOptions({ csv: { bom: true } }), { name: "TypeError", message: /csv/ });
});

test("rejects an unknown option", () => {
  assert.throws(() => toReadOptions({ delimiter: ";" }), { name: "TypeError", message: /delimiter/ });
  assert.throws(() => readCsv({ separator: ";" }), { name: "TypeError", message: /separator/ });
  assert.throws(() => toReadOptions({ limits: { maxRows: 1 } }), { name: "TypeError", message: /maxRows/ });
  assert.throws(() => toWriteOptions({ format: "csv", csv: { encoding: "utf-8" } }), { name: "TypeError", message: /encoding/ });
  assert.throws(() => toReadOptions("csv"), TypeError);
  assert.throws(() => toReadOptions({ verifyZipChecksums: 0 }), { name: "TypeError", message: /verifyZipChecksums/ });
  assert.throws(() => toWriteOptions({ format: "csv", csv: { bom: "yes" } }), { name: "TypeError", message: /bom/ });
});

test("rejects a password that cannot be used, without repeating it", () => {
  const secret = "s3cret".repeat(50);
  for (const password of ["", secret, "s3cret\ud800", 12345, null, {}]) {
    for (const check of [toReadOptions, toWriteOptions]) {
      assert.throws(() => check({ password }), (error) => error instanceof TypeError && !/s3cret|12345/.test(error.message));
    }
  }
  for (const format of ["xls", "csv"]) {
    assert.throws(() => toWriteOptions({ format, password: "s3cret" }), (error) => {
      return error instanceof TypeError && !error.message.includes("s3cret");
    });
  }
  assert.equal(toReadOptions({}).password, null);
  assert.equal(toWriteOptions({ format: "xlsb", password: "s3cret" }).password, "s3cret");
});

test("rejects options in a collection, whose entries would be ignored", () => {
  for (const options of [new Map([["password", "x"]]), [], ["password"]]) {
    assert.throws(() => toReadOptions(options), TypeError);
    assert.throws(() => toWriteOptions(options), TypeError);
  }
});

test("rejects an unknown encoding", () => {
  assert.throws(() => readCsv({ encoding: "klingon" }), RangeError);
});

test("decodes only what is not UTF-8 already", () => {
  const bytes = Uint8Array.of(0x80, 0x92, 0xe9);
  assert.equal(toUtf8(bytes, readCsv({}).encoding), bytes);
  assert.equal(toUtf8(bytes, readCsv({ encoding: "UTF8" }).encoding), bytes);
  assert.equal(Buffer.from(toUtf8(bytes, "windows-1252")).toString("utf8"), "€’é");
  assert.deepEqual(toUtf8(Uint8Array.of(0xff, 0xfe, 0x41, 0), "utf-16le"), Uint8Array.of(0x41));
});
