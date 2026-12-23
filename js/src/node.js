import { openNative, writeNative } from "./native.js";
import { createWorkbook, toBytes, toReadFormat, toWriteFormat } from "./workbook.js";

export { ExcelReaderError } from "./errors.js";
export { CellError } from "./rows.js";

export async function openWorkbook(data, options) {
  return createWorkbook(openNative(toBytes(data), toReadFormat(options)));
}

export async function writeWorkbook(sheets, options) {
  return writeNative(sheets, toWriteFormat(options));
}
