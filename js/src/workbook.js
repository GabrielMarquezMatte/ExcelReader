import { ExcelReaderError } from "./errors.js";
import { toRecords } from "./records.js";
import { decodeRows } from "./rows.js";

const WRITE_FORMATS = ["xlsx", "xlsb", "xls", "csv"];
const READ_FORMATS = ["auto", ...WRITE_FORMATS];
const VISIBILITIES = ["visible", "hidden", "veryHidden"];
// XL_TABLE_SHEET(table) in excelreader.h.
const FIRST_TABLE_SOURCE = -2;

export function toBytes(data) {
  if (data instanceof Uint8Array) {
    return data;
  }
  if (data instanceof ArrayBuffer) {
    return new Uint8Array(data);
  }
  throw new TypeError("data must be a Uint8Array or an ArrayBuffer.");
}

export function toReadFormat(options) {
  return toFormat(options, READ_FORMATS);
}

export function toWriteFormat(options) {
  return toFormat(options, WRITE_FORMATS);
}

function toFormat(options, formats) {
  const format = options?.format ?? formats[0];
  if (!formats.includes(format)) {
    throw new TypeError(`format must be one of ${formats.join(", ")}; got ${format}.`);
  }
  return format;
}

/** Wraps an engine, closing it when the workbook cannot be read. */
export async function createWorkbook(engine) {
  try {
    return new Workbook(engine, await engine.sheets(), await engine.tables(), await engine.isDate1904());
  } catch (error) {
    engine.close();
    throw error;
  }
}

export function toSheet(name, visibility) {
  return Object.freeze({ name, visibility: VISIBILITIES[visibility] });
}

/** Names the fields of the ABI's xl_table_info. */
export function toTable(name, info, sheetNames) {
  const [sheet, firstRow, lastRow, firstColumn, lastColumn, headerRowCount, totalsRowCount] = info;
  return Object.freeze({
    name,
    sheet: sheetNames[sheet],
    firstRow,
    lastRow,
    firstColumn,
    lastColumn,
    headerRowCount,
    totalsRowCount,
  });
}

class Workbook {
  #engine;
  #date1904;

  constructor(engine, sheets, tables, date1904) {
    this.#engine = engine;
    this.#date1904 = date1904;
    this.sheets = Object.freeze(sheets);
    this.tables = Object.freeze(tables);
  }

  async rows(source = 0) {
    if (this.#engine === null) {
      throw new ExcelReaderError("CLOSED", "The workbook is closed.");
    }
    const { index, firstColumn } = this.#resolve(source);
    return decodeRows(await this.#engine.readRows(index), this.#date1904, firstColumn);
  }

  async records(source = 0) {
    const rows = await this.rows(source);
    return toRecords(rows, this.tables.includes(source) ? source.headerRowCount : 1);
  }

  async close() {
    const engine = this.#engine;
    this.#engine = null;
    engine?.close();
  }

  #resolve(source) {
    const table = this.tables.indexOf(source);
    if (table >= 0) {
      return { index: FIRST_TABLE_SOURCE - table, firstColumn: source.firstColumn };
    }
    const index = this.#sheetIndex(source);
    if (!Number.isInteger(index) || index < 0 || index >= this.sheets.length) {
      throw new RangeError("The workbook has no such sheet or table.");
    }
    return { index, firstColumn: 0 };
  }

  #sheetIndex(source) {
    if (typeof source === "number") {
      return source;
    }
    if (typeof source === "string") {
      const name = source.toLowerCase();
      return this.sheets.findIndex((sheet) => sheet.name.toLowerCase() === name);
    }
    return this.sheets.indexOf(source);
  }
}
