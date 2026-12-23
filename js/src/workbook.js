import { ExcelReaderError } from "./errors.js";
import { decodeRows } from "./rows.js";

const WRITE_FORMATS = ["xlsx", "xlsb", "xls", "csv"];
const READ_FORMATS = ["auto", ...WRITE_FORMATS];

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

export class Workbook {
  #engine;
  #date1904;

  constructor(engine, sheets, date1904) {
    this.#engine = engine;
    this.#date1904 = date1904;
    this.sheets = Object.freeze(sheets);
  }

  async rows(sheet = 0) {
    if (this.#engine === null) {
      throw new ExcelReaderError("CLOSED", "The workbook is closed.");
    }
    const blob = await this.#engine.readRows(this.#indexOf(sheet));
    return decodeRows(blob, this.#date1904);
  }

  async close() {
    const engine = this.#engine;
    this.#engine = null;
    engine?.close();
  }

  #indexOf(sheet) {
    if (typeof sheet === "string") {
      const name = sheet.toLowerCase();
      sheet = this.sheets.findIndex((candidate) => candidate.toLowerCase() === name);
    }
    if (!Number.isInteger(sheet) || sheet < 0 || sheet >= this.sheets.length) {
      throw new RangeError("The workbook has no such sheet.");
    }
    return sheet;
  }
}
