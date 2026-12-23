import { createWorker } from "../wasm/ExcelReader.Wasm.worker-client.mjs";
import { ExcelReaderError, passwordRequired } from "./errors.js";
import { OperationStream } from "./operations.js";
import { writeSheets } from "./sheets.js";
import { Workbook, toBytes, toReadFormat, toWriteFormat } from "./workbook.js";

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
    const engine = {
      readRows: (sheet) => read(worker.readRows(sheet)),
      close: () => worker.terminate(),
    };
    return new Workbook(engine, await read(worker.sheetNames()), await read(worker.isDate1904()));
  } catch (error) {
    worker.terminate();
    throw error;
  }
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
