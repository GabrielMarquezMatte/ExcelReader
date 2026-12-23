import { openNative, writeNative } from "./native.js";
import { Workbook, toBytes, toReadFormat, toWriteFormat } from "./workbook.js";

export { ExcelReaderError } from "./errors.js";
export { CellError } from "./rows.js";

export async function openWorkbook(data, options) {
  const engine = openNative(toBytes(data), toReadFormat(options));
  try {
    return new Workbook(engine, engine.sheetNames(), engine.isDate1904());
  } catch (error) {
    engine.close();
    throw error;
  }
}

export async function writeWorkbook(sheets, options) {
  return writeNative(sheets, toWriteFormat(options));
}
