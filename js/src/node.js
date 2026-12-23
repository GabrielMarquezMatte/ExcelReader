import { openNative, writeNative } from "./native.js";
import { toReadOptions, toUtf8, toWriteOptions, withByteOrderMark } from "./options.js";
import { createWorkbook, toBytes } from "./workbook.js";

export { ExcelReaderError } from "./errors.js";
export { CellError } from "./rows.js";

export async function openWorkbook(data, options) {
  const readOptions = toReadOptions(options);
  return createWorkbook(openNative(toUtf8(toBytes(data), readOptions.encoding), readOptions));
}

export async function writeWorkbook(sheets, options) {
  const writeOptions = toWriteOptions(options);
  return withByteOrderMark(writeNative(sheets, writeOptions), writeOptions);
}
