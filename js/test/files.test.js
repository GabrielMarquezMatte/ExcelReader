import assert from "node:assert/strict";
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { fileURLToPath, pathToFileURL } from "node:url";
import { openWorkbook, writeWorkbook, writeWorkbookFile } from "@excelreader/excelreader";
import { read } from "./fixtures.js";
import { WRITE_FORMATS } from "./samples.js";

const REAL = fileURLToPath(new URL("../../RealExcel.xlsx", import.meta.url));
const SHEETS = [{ rows: [["é", 1.5]] }];

/** Runs `use` with a new directory, which it deletes afterwards. */
async function inDirectory(use) {
  const directory = mkdtempSync(join(tmpdir(), "excelreader-files-"));
  try {
    await use(directory);
  } finally {
    rmSync(directory, { recursive: true });
  }
}

async function rowsOf(source, options) {
  const workbook = await openWorkbook(source, options);
  try {
    return await workbook.rows();
  } finally {
    await workbook.close();
  }
}

test("opens a path and a file URL", async () => {
  const expected = await rowsOf(read("RealExcel.xlsx"));
  assert.deepEqual(await rowsOf(REAL), expected);
  assert.deepEqual(await rowsOf(pathToFileURL(REAL)), expected);
  await assert.rejects(openWorkbook(new URL("https://example.com/a.xlsx")), TypeError);
});

test("a .csv path is read as CSV", async () => {
  await inDirectory(async (directory) => {
    for (const name of ["a.csv", "B.CSV"]) {
      writeFileSync(join(directory, name), Buffer.from("Jos\xe9;1", "latin1"));
      const csv = { delimiter: ";", encoding: "windows-1252" };
      assert.deepEqual(await rowsOf(join(directory, name), { csv }), [["José", "1"]]);
    }
    writeFileSync(join(directory, "utf8.csv"), "a,b");
    assert.deepEqual(await rowsOf(join(directory, "utf8.csv")), [["a", "b"]]);
    writeFileSync(join(directory, "workbook.csv"), read("RealExcel.xlsx"));
    assert.equal((await rowsOf(join(directory, "workbook.csv"), { format: "xlsx" })).length, 101);
  });
});

test("a missing file is a read failure", async () => {
  const path = join(tmpdir(), "no-such-workbook");
  const expected = { code: "READ_FAILED", message: /no-such-workbook/ };
  await assert.rejects(openWorkbook(`${path}.xlsx`), expected);
  await assert.rejects(openWorkbook(`${path}.csv`, { csv: { encoding: "windows-1252" } }), expected);
});

test("writes a file that reads back", async () => {
  await inDirectory(async (directory) => {
    for (const format of WRITE_FORMATS) {
      const path = join(directory, `relatório ção.${format}`);
      await writeWorkbookFile(path, SHEETS);
      const bytes = readFileSync(path);
      assert.deepEqual(await rowsOf(bytes, { format }), await rowsOf(await writeWorkbook(SHEETS, { format }), { format }));
      assert.deepEqual(await rowsOf(path), await rowsOf(bytes, { format }));
    }
    const url = pathToFileURL(join(directory, "no extension"));
    await writeWorkbookFile(url, SHEETS);
    assert.deepEqual(await rowsOf(readFileSync(url), { format: "xlsx" }), [["é", 1.5]]);
  });
});

test("a file takes a byte order mark", async () => {
  await inDirectory(async (directory) => {
    const path = join(directory, "a.csv");
    await writeWorkbookFile(path, SHEETS, { csv: { bom: true, delimiter: ";" } });
    assert.equal(readFileSync(path, "utf8"), "\ufeffé;1.5\r\n");
    assert.deepEqual(readdirSync(directory), ["a.csv"]);
  });
});

test("a file takes a password", async () => {
  await inDirectory(async (directory) => {
    const path = join(directory, "a.xlsx");
    await writeWorkbookFile(path, SHEETS, { password: "hunter2" });
    assert.deepEqual(await rowsOf(path, { password: "hunter2" }), [["é", 1.5]]);
    await assert.rejects(openWorkbook(path), { code: "PASSWORD_REQUIRED" });
    await assert.rejects(openWorkbook(path, { password: "s3cret" }), (error) => {
      return error.code === "PASSWORD_INCORRECT" && !error.message.includes("s3cret");
    });
    assert.deepEqual(readdirSync(directory), ["a.xlsx"]);
  });
});

test("options that are not own properties count too", async () => {
  class Options {
    get password() {
      return "hunter2";
    }
  }
  const limited = Object.create({ limits: { maxCellBytes: 100 } });
  await inDirectory(async (directory) => {
    for (const [i, options] of [new Options(), Object.create({ password: "hunter2" })].entries()) {
      const path = join(directory, `${i}.xlsx`);
      await writeWorkbookFile(path, SHEETS, options);
      await assert.rejects(openWorkbook(path), { code: "PASSWORD_REQUIRED" });
    }
    const csv = join(directory, "a.csv");
    writeFileSync(csv, `"${"x".repeat(400_000)}"`);
    await assert.rejects(rowsOf(csv, limited), { code: "READ_FAILED" });
  });
});

test("a failed write keeps the existing file", async () => {
  await inDirectory(async (directory) => {
    // Infinity fits no XLSX cell, and a CSV has no second sheet.
    const failures = [
      ["a.xlsx", [{ rows: [[1], [Infinity]] }]],
      ["protected.xlsx", [{ rows: [[1], [Infinity]] }], { password: "hunter2" }],
      ["a.csv", [...SHEETS, ...SHEETS]],
      ["b.csv", [...SHEETS, ...SHEETS], { csv: { bom: true } }],
    ];
    for (const [name, unwritable, options] of failures) {
      const path = join(directory, name);
      await writeWorkbookFile(path, SHEETS, options);
      const before = readFileSync(path);
      const files = readdirSync(directory);
      await assert.rejects(writeWorkbookFile(path, unwritable, options), { code: "WRITE_FAILED" });
      await assert.rejects(writeWorkbookFile(path, [{ rows: [[1], [{}, 2n]] }], options), TypeError);
      assert.deepEqual(readFileSync(path), before);
      assert.deepEqual(readdirSync(directory), files);
    }
  });
});

test("an unwritable path is a write failure", async () => {
  const path = join(tmpdir(), "no-such-directory", "a.csv");
  await assert.rejects(writeWorkbookFile(path, SHEETS), { code: "WRITE_FAILED" });
  await assert.rejects(writeWorkbookFile(path, SHEETS, { csv: { bom: true } }), { code: "WRITE_FAILED" });
  await assert.rejects(writeWorkbookFile(1, SHEETS), TypeError);
});

test("the file is free after close", async () => {
  await inDirectory(async (directory) => {
    for (const format of WRITE_FORMATS) {
      const path = join(directory, `a.${format}`);
      await writeWorkbookFile(path, SHEETS);
      const workbook = await openWorkbook(path);
      const batches = workbook.batches(0, { rows: 1 });
      await batches.next();
      await workbook.close();
      rmSync(path);
    }
  });
});
