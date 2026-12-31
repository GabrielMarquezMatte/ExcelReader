import { closed } from "./errors.js";
import { toBatchRows } from "./options.js";
import { toRecords } from "./records.js";
import { decodeRows } from "./rows.js";

const VISIBILITIES = ["visible", "hidden", "veryHidden"];
// XL_TABLE_SHEET(table) in excelreader.h.
const FIRST_TABLE_SOURCE = -2;
const MAX_BYTES = 2 ** 31 - 1;
const DEFAULT_MAX_CELLS = 20_000_000;

export function toBytes(data) {
  if (!(data instanceof Uint8Array || data instanceof ArrayBuffer)) {
    throw new TypeError("data must be a Uint8Array or an ArrayBuffer.");
  }
  // Both engines take the length as an int32, and a longer one would wrap around.
  if (data.byteLength > MAX_BYTES) {
    throw new RangeError("data must be smaller than 2 GB.");
  }
  return data instanceof ArrayBuffer ? new Uint8Array(data) : data;
}

/** Wraps an engine, closing it when the workbook cannot be read. A `maxCells` of 0 means the default. */
export async function createWorkbook(engine, maxCells) {
  try {
    const sheets = await engine.sheets();
    return new Workbook(engine, sheets, await engine.tables(sheets), await engine.isDate1904(), maxCells);
  } catch (error) {
    engine.close();
    throw error;
  }
}

export function toSheet(name, visibility) {
  return Object.freeze({ name, visibility: VISIBILITIES[visibility] });
}

/** Names the fields of the ABI's xl_table_info. */
export function toTable(name, info, sheets) {
  const [sheet, firstRow, lastRow, firstColumn, lastColumn, headerRowCount, totalsRowCount] = info;
  return Object.freeze({
    name,
    sheet: sheets[sheet].name,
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
  #maxCells;
  #cursors = new Set();

  constructor(engine, sheets, tables, date1904, maxCells) {
    this.#engine = engine;
    this.#date1904 = date1904;
    this.#maxCells = maxCells || DEFAULT_MAX_CELLS;
    this.sheets = Object.freeze(sheets);
    this.tables = Object.freeze(tables);
  }

  async rows(source = 0) {
    const { index, firstColumn } = this.#resolve(source);
    const blob = await this.#untilClosed(() => this.#engine.readRows(index));
    return decodeRows(blob, this.#date1904, firstColumn, this.#maxCells);
  }

  async records(source = 0) {
    const rows = await this.rows(source);
    return toRecords(rows, this.tables.includes(source) ? source.headerRowCount : 1, this.#maxCells);
  }

  async close() {
    const engine = this.#engine;
    this.#engine = null;
    this.#cursors.forEach((cursor) => cursor.close());
    engine?.close();
  }

  // Not a generator itself, so that a wrong argument fails here instead of at the first batch.
  batches(source = 0, options) {
    const rows = toBatchRows(options);
    return this.#readBatches(this.#resolve(source), rows);
  }

  async *#readBatches({ index, firstColumn }, rows) {
    const cursor = await this.#untilClosed(() => this.#engine.openCursor(index));
    this.#cursors.add(cursor);
    try {
      let blob = await this.#untilClosed(() => cursor.next(rows));
      while (blob !== null) {
        yield decodeRows(blob, this.#date1904, firstColumn, this.#maxCells);
        blob = await this.#untilClosed(() => cursor.next(rows));
      }
    } finally {
      this.#cursors.delete(cursor);
      cursor.close();
    }
  }

  /** Runs a call to the engine. Closing the workbook meanwhile makes it fail with CLOSED. */
  async #untilClosed(call) {
    this.#requireOpen();
    try {
      return await call();
    } catch (error) {
      this.#requireOpen();
      throw error;
    }
  }

  #requireOpen() {
    if (this.#engine === null) {
      throw closed();
    }
  }

  #resolve(source) {
    this.#requireOpen();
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
