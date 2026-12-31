// Runs by itself, in an image without OpenSSL: node test/missing-openssl.js
import assert from "node:assert/strict";
import { openWorkbook, writeWorkbook } from "@excelreader/excelreader";

const sheets = [{ rows: [["a", 1]] }];
const bytes = await writeWorkbook(sheets);
await assert.rejects(writeWorkbook(sheets, { password: "hunter2" }), { code: "NATIVE_UNAVAILABLE" });
await assert.rejects(openWorkbook(bytes, { password: "hunter2" }), { code: "NATIVE_UNAVAILABLE" });

const workbook = await openWorkbook(bytes);
assert.deepEqual(await workbook.rows(), sheets[0].rows);
await workbook.close();
console.log("A missing OpenSSL is an error, and files without a password still work.");
