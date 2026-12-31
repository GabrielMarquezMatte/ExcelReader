import { createWorker } from "../wasm/ExcelReader.Wasm.worker-client.mjs";
import { ExcelReaderError, passwordIncorrect, passwordRequired } from "./errors.js";
import { OperationStream } from "./operations.js";
import { toReadOptions, toUtf8, toWriteOptions, withByteOrderMark } from "./options.js";
import { writeSheets } from "./sheets.js";
import { createWorkbook, toBytes, toSheet, toTable } from "./workbook.js";

// What WorkbookExports.OpenEncrypted returns.
const PASSWORD_REQUIRED = 1;
const PASSWORD_INCORRECT = 2;

export { ExcelReaderError } from "./errors.js";
export { CellError } from "./rows.js";

export async function openWorkbook(data, options) {
  const readOptions = toReadOptions(options);
  const bytes = toUtf8(toBytes(data), readOptions.encoding);
  const worker = await (readOptions.password === null ? startWorker() : startPasswordWorker());
  try {
    await open(worker, bytes, readOptions);
  } catch (error) {
    worker.terminate();
    throw error;
  }
  return createWorkbook(
    {
      sheets: () => readSheets(worker),
      tables: (sheets) => readTables(worker, sheets),
      isDate1904: () => read(worker.isDate1904()),
      readRows: (source) => read(worker.readRows(source)),
      openCursor: (source) => openCursor(worker, source),
      close: () => worker.terminate(),
    },
    readOptions.maxCells,
  );
}

export async function writeWorkbook(sheets, options) {
  const writeOptions = toWriteOptions(options);
  const { format, delimiter, quote } = writeOptions;
  const operations = new OperationStream();
  writeSheets(sheets, operations);
  const worker = await startWorker();
  try {
    const bytes = await run(worker.write(operations.toBytes(), format, delimiter, quote), "WRITE_FAILED");
    return await encrypted(withByteOrderMark(bytes, writeOptions), writeOptions.password);
  } finally {
    worker.terminate();
  }
}

async function open(worker, bytes, options) {
  const { format, password } = options;
  if (password === null) {
    if (!(await read(worker.open(bytes, format, openArguments(options))))) {
      throw passwordRequired();
    }
    return;
  }
  const outcome = await read(worker.openEncrypted(bytes, format, openArguments(options), password));
  if (outcome === PASSWORD_REQUIRED) {
    throw passwordRequired();
  }
  if (outcome === PASSWORD_INCORRECT) {
    throw passwordIncorrect();
  }
}

async function encrypted(bytes, password) {
  if (password === null) {
    return bytes;
  }
  const worker = await startPasswordWorker();
  try {
    return await run(worker.encrypt(bytes, password), "WRITE_FAILED");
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

async function readTables(worker, sheets) {
  const names = await read(worker.tables());
  return Promise.all(names.map(async (name, i) => toTable(name, await read(worker.tableInfo(i)), sheets)));
}

function startWorker() {
  // Failures reach the caller as exceptions; the runtime would also print each one to the console.
  return createWorker({ stderr() {} });
}

// A second build of the module. Encryption would triple the download of the one every reader needs.
async function startPasswordWorker() {
  const module = await import("../wasm-password/ExcelReader.Wasm.worker-client.mjs");
  return module.createWorker({ stderr() {} });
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
