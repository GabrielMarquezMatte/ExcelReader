import assert from "node:assert/strict";
import { test } from "node:test";
import { openWorkbook, writeWorkbook } from "@excelreader/excelreader";
import { read } from "./fixtures.js";

async function firstOf(batches) {
  for await (const batch of batches) {
    return batch;
  }
}

test("batches let other work run in between", async () => {
  const rows = Array.from({ length: 60_000 }, (_, i) => [i, `row ${i}`, i / 7]);
  const workbook = await openWorkbook(await writeWorkbook([{ rows }]));
  let ticks = 0;
  const timer = setInterval(() => ticks++, 0);
  let count = 0;
  try {
    for await (const batch of workbook.batches()) {
      count += batch.length;
    }
  } finally {
    clearInterval(timer);
    await workbook.close();
  }
  assert.equal(count, 60_000);
  assert.ok(ticks > 10, `${ticks} ticks`);
});

test("a row larger than the buffer is read whole", async () => {
  const rows = [["small"], Array.from({ length: 100 }, () => "x".repeat(30_000)), ["last"]];
  const workbook = await openWorkbook(await writeWorkbook([{ rows }]));
  const read = [];
  for await (const batch of workbook.batches(0, { rows: 2 })) {
    read.push(...batch);
  }
  await workbook.close();
  assert.deepEqual(read, rows);
});

test("leaving the loop closes the cursor", async () => {
  const workbook = await openWorkbook(read("RealExcel.xlsx"));
  const first = await firstOf(workbook.batches(0, { rows: 5 }));
  assert.equal(first.length, 5);
  assert.deepEqual(await firstOf(workbook.batches(0, { rows: 5 })), first);
  await workbook.close();
});

test("closing the workbook ends a running loop", async () => {
  const workbook = await openWorkbook(read("RealExcel.xlsx"));
  const batches = workbook.batches(0, { rows: 5 });
  await batches.next();
  const pending = batches.next();
  await workbook.close();
  await assert.rejects(pending, { code: "CLOSED" });
  assert.throws(() => workbook.batches(), { code: "CLOSED" });

  const other = await openWorkbook(read("RealExcel.xlsx"));
  const idle = other.batches(0, { rows: 5 });
  await idle.next();
  await other.close();
  await assert.rejects(idle.next(), { code: "CLOSED" });
});

test("rejects a batch size that is not a positive integer", async () => {
  const workbook = await openWorkbook(read("RealExcel.xlsx"));
  for (const rows of [0, -1, 1.5, "10", 2 ** 31]) {
    assert.throws(() => workbook.batches(0, { rows }), RangeError);
  }
  assert.throws(() => workbook.batches(0, { size: 10 }), TypeError);
  assert.throws(() => workbook.batches("missing"), RangeError);
  await workbook.close();
});
