import assert from "node:assert/strict";
import { test } from "node:test";
import { openWorkbook, writeWorkbook } from "@excelreader/excelreader";
import { WRITE_FORMATS, sheetsFor } from "./samples.js";

async function readBack(bytes, options) {
  const workbook = await openWorkbook(bytes, options);
  const rows = [];
  for (const sheet of workbook.sheets.keys()) {
    rows.push(await workbook.rows(sheet));
  }
  await workbook.close();
  return { sheets: workbook.sheets, rows };
}

for (const format of WRITE_FORMATS.filter((format) => format !== "csv")) {
  test(`${format} keeps every value`, async () => {
    const { sheets, rows } = await readBack(await writeWorkbook(sheetsFor(format), { format }), { format });
    assert.deepEqual(sheets.map(({ name }) => name), ["Data", "Sheet2"]);
    assert.deepEqual(rows[1], [["#N/A"]]);
    assert.deepEqual(rows[0], [
      ["Name", "Amount", "Paid", "When"],
      ["Ana", 1234.5, true, new Date("2024-01-02T03:04:05Z")],
      ['<&"> 😀 Zoë', -3, false, new Date("1999-12-31T00:00:00Z")],
      ["gap", null, null, new Date("2024-06-30T12:00:00Z")],
      [" padded ", 0.1, true],
    ]);
  });
}

test("csv is written as text", async () => {
  const bytes = await writeWorkbook([{ rows: [["a,b", 1.5, true, null], ['say "hi"']] }], { format: "csv" });
  assert.equal(new TextDecoder().decode(bytes), '"a,b",1.5,true,\r\n"say ""hi"""\r\n');
});

test("defaults to xlsx and takes rows from a generator", async () => {
  function* rows() {
    for (let i = 0; i < 1000; i++) {
      yield [i, `row ${i}`];
    }
  }
  const { rows: [read] } = await readBack(await writeWorkbook([{ rows: rows() }]), { format: "xlsx" });
  assert.equal(read.length, 1000);
  assert.deepEqual(read[999], [999, "row 999"]);
});

test("rejects values a cell cannot hold", async () => {
  for (const value of [{}, 1n, Symbol("s"), new Date(NaN)]) {
    await assert.rejects(writeWorkbook([{ rows: [[value]] }]), TypeError);
  }
  await assert.rejects(writeWorkbook([{ rows: ["text"] }]), TypeError);
  await assert.rejects(writeWorkbook([]), TypeError);
  await assert.rejects(writeWorkbook([{ rows: [] }], { format: "auto" }), TypeError);
});

test("reports what a workbook cannot store", async () => {
  await assert.rejects(writeWorkbook([{ rows: [[Infinity]] }]), { code: "WRITE_FAILED" });
  await assert.rejects(writeWorkbook([{ name: "a/b", rows: [] }]), { code: "WRITE_FAILED" });
  await assert.rejects(writeWorkbook([{ rows: [] }, { rows: [] }], { format: "csv" }), { code: "WRITE_FAILED" });
});

test("a key the first object lacks is refused", async () => {
  const rows = [{ a: 1 }, { a: 2, b: 3 }];
  await assert.rejects(writeWorkbook([{ rows }]), { name: "TypeError", message: /"b"/ });
  const { rows: [read] } = await readBack(await writeWorkbook([{ columns: [{ key: "a" }], rows }]));
  assert.deepEqual(read, [[1], [2]]);
});

test("an object row takes no mix with arrays", async () => {
  await assert.rejects(writeWorkbook([{ rows: [{ a: 1 }, [2]] }]), TypeError);
  await assert.rejects(writeWorkbook([{ rows: [[2], { a: 1 }] }]), TypeError);
  await assert.rejects(writeWorkbook([{ rows: [new Map([["a", 1]])] }]), TypeError);
  await assert.rejects(writeWorkbook([{ rows: [{}] }]), TypeError);
});

test("what records gives can be written back", async () => {
  const workbook = await openWorkbook(await writeWorkbook([{ rows: [{ Name: "Ana", Age: 3 }, { Name: null, Age: 4 }] }]));
  const records = await workbook.records();
  await workbook.close();
  assert.deepEqual(records, [{ Name: "Ana", Age: 3 }, { Name: null, Age: 4 }]);
  const { rows: [read] } = await readBack(await writeWorkbook([{ columns: [{ header: "Age", width: 9 }], rows: records }]));
  assert.deepEqual(read, [["Age"], [3], [4]]);
});

test("csv ignores styles and widths, but not the header", async () => {
  const bytes = await writeWorkbook(
    [{ columns: [{ header: "A", width: 9, style: { bold: true } }], headerStyle: { italic: true }, rows: [[1]] }],
    { format: "csv" },
  );
  assert.equal(new TextDecoder().decode(bytes), "A\r\n1\r\n");
});
