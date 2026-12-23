import { createWorker } from "../wasm/ExcelReader.Wasm.worker-client.mjs";
import { ExcelReaderError, passwordRequired } from "./errors.js";
import { OperationStream } from "./operations.js";
import { writeSheets } from "./sheets.js";
import { createWorkbook, toBytes, toReadFormat, toSheet, toTable, toWriteFormat } from "./workbook.js";

export { ExcelReaderError } from "./errors.js";
export { CellError } from "./rows.js";

export async function openWorkbook(data, options) {
  const bytes = toBytes(data);
  const format = toReadFormat(options);
  const worker = await startWorker();
  try {
    if (!(await read(worker.open(bytes, format)))) {
      throw passwordRequired();
    }
  } catch (error) {
    worker.terminate();
    throw error;
  }
  return createWorkbook({
    sheets: () => readSheets(worker),
    tables: () => readTables(worker),
    isDate1904: () => read(worker.isDate1904()),
    readRows: (source) => read(worker.readRows(source)),
    close: () => worker.terminate(),
  });
}

export async function writeWorkbook(sheets, options) {
  const format = toWriteFormat(options);
  const operations = new OperationStream();
  writeSheets(sheets, operations);
  const worker = await startWorker();
  try {
    return await run(worker.write(operations.toBytes(), format), "WRITE_FAILED");
  } finally {
    worker.terminate();
  }
}

async function readSheets(worker) {
  const visibilities = await read(worker.sheetVisibilities());
  const names = await read(worker.sheetNames());
  return names.map((name, i) => toSheet(name, visibilities[i]));
}

async function readTables(worker) {
  const sheetNames = await read(worker.sheetNames());
  const names = await read(worker.tables());
  return Promise.all(names.map(async (name, i) => toTable(name, await read(worker.tableInfo(i)), sheetNames)));
}

function startWorker() {
  // Failures reach the caller as exceptions; the runtime would also print each one to the console.
  return createWorker({ stderr() {} });
}

function read(call) {
  return run(call, "READ_FAILED");
}

async function run(call, code) {
  try {
    return await call;
  } catch (error) {
    throw new ExcelReaderError(code, error.message, { cause: error });
  }
}
