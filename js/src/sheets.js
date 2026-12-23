import { CellError } from "./rows.js";

/** Walks the sheets in order, giving each value to `sink` by its type. */
export function writeSheets(sheets, sink) {
  if (!Array.isArray(sheets) || sheets.length === 0) {
    throw new TypeError("sheets must be an array with at least one sheet.");
  }
  sheets.forEach(({ name, rows }, index) => {
    sink.startSheet(name || `Sheet${index + 1}`);
    for (const row of rows) {
      writeRow(row, sink);
    }
    sink.endSheet();
  });
}

function writeRow(row, sink) {
  if (!Array.isArray(row)) {
    throw new TypeError("Each row must be an array of cell values.");
  }
  sink.startRow();
  for (const value of row) {
    writeCell(value, sink);
  }
  sink.endRow();
}

function writeCell(value, sink) {
  if (value === null || value === undefined) {
    sink.empty();
    return;
  }
  switch (typeof value) {
    case "string":
      sink.string(value);
      return;
    case "number":
      sink.number(value);
      return;
    case "boolean":
      sink.boolean(value);
      return;
  }
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    sink.date(value.getTime());
    return;
  }
  if (value instanceof CellError) {
    sink.string(value.code);
    return;
  }
  throw new TypeError(`A cell cannot hold ${String(value)}.`);
}
