import { randomUUID } from "node:crypto";
import { readFile, rename, rm, writeFile } from "node:fs/promises";
import { dirname, extname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { ExcelReaderError } from "./errors.js";
import { encryptNative, openNative, openNativeFile, writeNative, writeNativeFile } from "./native.js";
import { toReadOptions, toUtf8, toWriteOptions, withByteOrderMark } from "./options.js";
import { createWorkbook, toBytes } from "./workbook.js";

const FORMATS_BY_EXTENSION = { ".xlsx": "xlsx", ".xlsb": "xlsb", ".xls": "xls", ".csv": "csv" };

export { ExcelReaderError } from "./errors.js";
export { CellError } from "./rows.js";

export async function openWorkbook(source, options) {
  if (typeof source === "string" || source instanceof URL) {
    return openFile(toPath(source), options);
  }
  const readOptions = toReadOptions(options);
  return createWorkbook(openNative(toUtf8(toBytes(source), readOptions.encoding), readOptions));
}

export async function writeWorkbook(sheets, options) {
  return toFileBytes(sheets, toWriteOptions(options));
}

export async function writeWorkbookFile(file, sheets, options) {
  const path = toPath(file);
  const writeOptions = toWriteOptions(withFormat(options, FORMATS_BY_EXTENSION[extensionOf(path)]));
  if (!writeOptions.bom && writeOptions.password === null) {
    writeNativeFile(sheets, path, writeOptions);
    return;
  }
  await replaceFile(path, toFileBytes(sheets, writeOptions));
}

function toFileBytes(sheets, options) {
  const bytes = withByteOrderMark(writeNative(sheets, options), options);
  return options.password === null ? bytes : encryptNative(bytes, options.password);
}

// The library recognizes the other formats by their content, whatever the extension says.
async function openFile(path, options) {
  const readOptions = toReadOptions(withFormat(options, extensionOf(path) === ".csv" ? "csv" : undefined));
  if (readOptions.encoding === null) {
    return createWorkbook(openNativeFile(path, readOptions));
  }
  const bytes = await fileCall("READ_FAILED", () => readFile(path));
  return createWorkbook(openNative(toUtf8(bytes, readOptions.encoding), readOptions));
}

/** Writes beside the file and then takes its place, so a failure leaves the file as it was. */
async function replaceFile(path, bytes) {
  const temporary = join(dirname(path), `.excelreader-${randomUUID()}.tmp`);
  try {
    await fileCall("WRITE_FAILED", async () => {
      await writeFile(temporary, bytes, { flag: "wx" });
      await rename(temporary, path);
    });
  } catch (error) {
    await rm(temporary, { force: true });
    throw error;
  }
}

async function fileCall(code, call) {
  try {
    return await call();
  } catch (error) {
    throw new ExcelReaderError(code, error.message, { cause: error });
  }
}

function withFormat(options, format) {
  return format === undefined || options?.format !== undefined ? options : { ...options, format };
}

function extensionOf(path) {
  return extname(path).toLowerCase();
}

function toPath(file) {
  if (typeof file === "string") {
    return file;
  }
  if (file instanceof URL) {
    return fileURLToPath(file);
  }
  throw new TypeError("A file must be a path or a file URL.");
}
