import { fields } from "./options.js";

const MAX_WIDTH = 255;

/**
 * Resolves a sheet's columns, and its rows to arrays. Without `columns`, object rows take them from the
 * keys of the first one.
 */
export function toColumns({ columns, rows }) {
  if (typeof rows?.[Symbol.iterator] !== "function" || typeof rows === "string") {
    throw new TypeError("A sheet's rows must be an array or another iterable.");
  }
  const chosen = columns === undefined ? undefined : toColumnList(columns);
  const { first, all } = peek(rows);
  if (!isObjectRow(first)) {
    return resolved(chosen ?? [], all);
  }
  if (chosen === undefined) {
    const derived = columnsOf(first);
    return resolved(derived, toArrays(all, derived, new Set(derived.map(({ key }) => key))));
  }
  return resolved(chosen, toArrays(all, chosen.map(withKey), null));
}

function resolved(columns, rows) {
  return { columns, hasHeader: columns.some(({ header }) => header !== undefined), rows };
}

function toColumnList(columns) {
  if (!Array.isArray(columns)) {
    throw new TypeError("A sheet's columns must be an array.");
  }
  return Array.from(columns, (column, i) => toColumn(column, `columns[${i}]`));
}

function toColumn(column, name) {
  const { header, key, width, style } = fields(column, name, ["header", "key", "width", "style"]);
  for (const [property, value] of Object.entries({ header, key })) {
    if (value !== undefined && typeof value !== "string") {
      throw new TypeError(`${name}.${property} must be a string.`);
    }
  }
  if (width !== undefined && !(typeof width === "number" && width >= 0 && width <= MAX_WIDTH)) {
    throw new TypeError(`${name}.width must be a number of characters from 0 to ${MAX_WIDTH}.`);
  }
  return { header, key, width, style };
}

function columnsOf(row) {
  const keys = Object.keys(row);
  if (keys.length === 0) {
    throw new TypeError("The first row object has no keys to take the columns from.");
  }
  return keys.map((key) => ({ header: key, key }));
}

function withKey(column, i) {
  const key = column.key ?? column.header;
  if (key === undefined) {
    throw new TypeError(`columns[${i}] needs a key or a header, because the rows are objects.`);
  }
  return { ...column, key };
}

/** Looks at the first row of an iterable that may be read only once. */
function peek(rows) {
  if (Array.isArray(rows)) {
    return { first: rows[0], all: rows };
  }
  const iterator = rows[Symbol.iterator]();
  const { done, value } = iterator.next();
  return { first: value, all: done ? [] : resume(value, iterator) };
}

function* resume(first, iterator) {
  yield first;
  yield* { [Symbol.iterator]: () => iterator };
}

function* toArrays(rows, columns, allowedKeys) {
  for (const row of rows) {
    if (!isObjectRow(row)) {
      throw new TypeError("The first row is an object, so every row must be one.");
    }
    const extra = allowedKeys && Object.keys(row).find((key) => !allowedKeys.has(key));
    if (typeof extra === "string") {
      throw new TypeError(`A row has the key "${extra}", which the first row lacks. List the keys in columns.`);
    }
    yield columns.map(({ key }) => valueOf(row, key));
  }
}

// Every object inherits names such as "toString", which are not values of the row.
function valueOf(row, key) {
  return key in Object.prototype && !Object.hasOwn(row, key) ? undefined : row[key];
}

function isObjectRow(row) {
  return typeof row === "object" && row !== null && !(Symbol.iterator in row);
}
