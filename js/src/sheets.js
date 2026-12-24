import { toColumns } from "./columns.js";
import { fields } from "./options.js";
import { CellError } from "./rows.js";
import { GENERAL_STYLE, StyleTable } from "./styles.js";

/** Walks the sheets in order, giving each value to `sink` by its type. */
export function writeSheets(sheets, sink) {
  if (!Array.isArray(sheets) || sheets.length === 0) {
    throw new TypeError("sheets must be an array with at least one sheet.");
  }
  const styles = new StyleTable(sink);
  sheets.forEach((sheet, index) => writeSheet(sheet, `Sheet${index + 1}`, styles, sink));
}

function writeSheet(sheet, defaultName, styles, sink) {
  const given = fields(sheet, "sheet", ["name", "columns", "headerStyle", "rows"]);
  if (given.name !== undefined && typeof given.name !== "string") {
    throw new TypeError("A sheet's name must be a string.");
  }
  const { columns, hasHeader, rows } = toColumns(given);
  const headerStyle = given.headerStyle === undefined ? GENERAL_STYLE : styles.id(given.headerStyle);
  sink.startSheet(given.name || defaultName);
  columns.forEach((column, i) => writeColumn(column, i, styles, sink));
  if (hasHeader) {
    writeHeader(columns, headerStyle, sink);
  }
  const columnStyles = columns.map(({ style }) => style);
  for (const row of rows) {
    writeRow(row, columnStyles, styles, sink);
  }
  sink.endSheet();
}

function writeColumn({ width, style }, index, styles, sink) {
  if (width !== undefined) {
    sink.columnWidth(index, width);
  }
  if (style !== undefined) {
    sink.columnStyle(index, styles.id(style));
  }
}

// Without its own style, a header would take the style of its column.
function writeHeader(columns, style, sink) {
  sink.startRow();
  for (const { header } of columns) {
    sink.styleNext(style);
    writeValue(header, sink);
  }
  sink.endRow();
}

function writeRow(row, columnStyles, styles, sink) {
  if (!Array.isArray(row)) {
    throw new TypeError("Each row must be an array of cell values, or every row an object.");
  }
  sink.startRow();
  for (let i = 0; i < row.length; i++) {
    writeCell(row[i], columnStyles[i], styles, sink);
  }
  sink.endRow();
}

function writeCell(cell, columnStyle, styles, sink) {
  if (typeof cell !== "object" || cell === null) {
    writeValue(cell, sink);
    return;
  }
  const { value, style } = isStyledCell(cell) ? fields(cell, "cell", ["value", "style"]) : { value: cell };
  const id = styles.cellId(value, style, columnStyle);
  if (id !== null) {
    sink.styleNext(id);
  }
  writeValue(value, sink);
}

function isStyledCell(cell) {
  return "value" in cell && !(cell instanceof Date) && !(cell instanceof CellError);
}

function writeValue(value, sink) {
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
