import { tooManyCells } from "./errors.js";

const CELL_EMPTY = 0;
const CELL_NUMBER = 2;
const CELL_DATE = 3;
const CELL_BOOL = 4;
const CELL_ERROR = 6;

const INT32 = 4;
const CELL_HEADER = 3 * INT32;

const MS_PER_DAY = 86_400_000;
const OLE_EPOCH = Date.UTC(1899, 11, 30);
const DAYS_FROM_1900_TO_1904 = 1462;
const LAST_SERIAL = 2_958_466;
const HAS_ZONE = /(Z|[+-]\d\d:\d\d)$/;

const decoder = new TextDecoder("utf-8", { ignoreBOM: true });

export class CellError {
  constructor(code) {
    this.code = code;
  }

  toString() {
    return this.code;
  }
}

/**
 * Decodes the xl_rows_read_all_blob layout: src/ExcelReader.Native/Reading/RowBlob.cs. The rows start at
 * `firstColumn`, which no cell precedes. A few bytes can put a cell in the last column, so `maxCells`
 * also counts the empty cells before it.
 */
export function decodeRows(blob, date1904, firstColumn = 0, maxCells = Infinity) {
  const view = new DataView(blob.buffer, blob.byteOffset, blob.byteLength);
  const rows = new Array(view.getInt32(0, true));
  let offset = INT32;
  let cells = 0;
  for (let i = 0; i < rows.length; i++) {
    const length = view.getInt32(offset, true);
    offset += INT32;
    rows[i] = decodeRow(blob, view, offset, date1904, firstColumn);
    offset += length;
    cells += Math.max(rows[i].length, 1);
    if (cells > maxCells) {
      throw tooManyCells(maxCells);
    }
  }
  return rows;
}

function decodeRow(blob, view, start, date1904, firstColumn) {
  const row = [];
  const cellCount = view.getInt32(start, true);
  let offset = start + INT32;
  for (let i = 0; i < cellCount; i++) {
    const column = view.getInt32(offset, true) - firstColumn;
    const type = view.getInt32(offset + INT32, true);
    const textStart = offset + CELL_HEADER;
    offset = textStart + view.getInt32(offset + 2 * INT32, true);
    while (row.length < column) {
      row.push(null);
    }
    row.push(toValue(type, decoder.decode(blob.subarray(textStart, offset)), date1904));
  }
  return row;
}

function toValue(type, text, date1904) {
  switch (type) {
    case CELL_EMPTY:
      return null;
    case CELL_NUMBER:
      return toNumber(text);
    case CELL_DATE:
      return toDate(text, date1904);
    case CELL_BOOL:
      return text === "1" || text.toLowerCase() === "true";
    case CELL_ERROR:
      return new CellError(text);
    default:
      return text;
  }
}

function toNumber(text) {
  const number = Number(text);
  if (text === "" || Number.isNaN(number)) {
    return text;
  }
  return number;
}

function toDate(text, date1904) {
  const serial = toNumber(text);
  if (typeof serial === "string") {
    return isoToDate(text);
  }
  const days = oleDays(serial, date1904);
  if (serial < 0 || days >= LAST_SERIAL) {
    return serial;
  }
  return new Date(OLE_EPOCH + Math.round(days * MS_PER_DAY));
}

// Excel counts a 29 February 1900 that never existed, so serials before it sit one day later.
function oleDays(serial, date1904) {
  if (date1904) {
    return serial + DAYS_FROM_1900_TO_1904;
  }
  return serial < 60 ? serial + 1 : serial;
}

function isoToDate(text) {
  const local = text.includes("T") && !HAS_ZONE.test(text);
  const date = new Date(local ? `${text}Z` : text);
  return Number.isNaN(date.getTime()) ? text : date;
}
