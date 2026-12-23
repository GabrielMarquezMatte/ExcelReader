import { createWorker } from "../wasm/ExcelReader.Wasm.worker-client.mjs";
import { ExcelReaderError, passwordRequired } from "./errors.js";
import { OperationStream } from "./operations.js";
import { toReadOptions, toUtf8, toWriteOptions, withByteOrderMark } from "./options.js";
import { writeSheets } from "./sheets.js";
import { createWorkbook, toBytes, toSheet, toTable } from "./workbook.js";

export { ExcelReaderError } from "./errors.js";
export { CellError } from "./rows.js";

export async function openWorkbook(data, options) {
  const readOptions = toReadOptions(options);
  const bytes = toUtf8(toBytes(data), readOptions.encoding);
  const worker = await startWorker();
  try {
    if (!(await read(worker.open(bytes, readOptions.format, openArguments(readOptions))))) {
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
    openCursor: (source) => openCursor(worker, source),
    close: () => worker.terminate(),
  });
}

export async function writeWorkbook(sheets, options) {
  const writeOptions = toWriteOptions(options);
  const { format, delimiter, quote } = writeOptions;
  const operations = new OperationStream();
  writeSheets(sheets, operations);
  const worker = await startWorker();
  try {
    const bytes = await run(worker.write(operations.toBytes(), format, delimiter, quote), "WRITE_FAILED");
    return withByteOrderMark(bytes, writeOptions);
  } finally {
    worker.terminate();
  }
}

// In the order WorkbookExports.ToReaderOptions reads them.
function openArguments(options) {
  return [
    Number(options.sniff),
    options.delimiter,
    options.quote,
    options.maxTotalDecompressedBytes,
    options.maxCellBytes,
    options.maxSharedStringBytes,
    options.maxZipEntries,
    Number(options.verifyZipChecksums),
  ];
}

async function openCursor(worker, source) {
  const cursor = await read(worker.openCursor(source));
  return {
    async next(maxRows) {
      const blob = await read(worker.readBatch(cursor, maxRows));
      return blob.length === 0 ? null : blob;
    },
    // Fails when the worker has ended, which closed the cursor.
    close: () => worker.closeCursor(cursor).catch(() => {}),
  };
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
