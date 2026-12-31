import { tooManyCells } from "./errors.js";

/**
 * Turns rows into objects keyed by the header row, or by position when there is none. Every object has
 * every key, so short rows under a wide header can take far more than the `maxCells` the rows kept to.
 */
export function toRecords(rows, headerRowCount, maxCells = Infinity) {
  const header = headerRowCount === 0 ? [] : rows[0] ?? [];
  const body = rows.slice(headerRowCount).filter((row) => row.some(hasValue));
  const columns = usedColumns(header, body);
  if (columns.length * body.length > maxCells) {
    throw tooManyCells(maxCells);
  }
  const keys = toKeys(columns, header);
  // Object.fromEntries makes "__proto__" an ordinary key; an assignment would change the prototype.
  return body.map((row) => Object.fromEntries(columns.map((column, i) => [keys[i], row[column] ?? null])));
}

function usedColumns(header, body) {
  const used = new Set();
  for (const row of [header, ...body]) {
    row.forEach((value, column) => hasValue(value) && used.add(column));
  }
  return [...used].sort((a, b) => a - b);
}

function toKeys(columns, header) {
  const names = columns.map((column) => toName(header[column]));
  const taken = new Set(names);
  const seen = new Set();
  const nextSuffix = new Map();
  return names.map((name, i) => {
    if (name !== "" && !seen.has(name)) {
      seen.add(name);
      return name;
    }
    const base = name || `Column${columns[i] + 1}`;
    return unusedKey(base, name === "" ? 1 : 2, taken, nextSuffix);
  });
}

function unusedKey(base, firstSuffix, taken, nextSuffix) {
  let suffix = nextSuffix.get(base) ?? firstSuffix;
  let key;
  do {
    key = suffix === 1 ? base : `${base}_${suffix}`;
    suffix++;
  } while (taken.has(key));
  nextSuffix.set(base, suffix);
  taken.add(key);
  return key;
}

function toName(value) {
  if (!hasValue(value)) {
    return "";
  }
  return value instanceof Date ? value.toISOString() : String(value);
}

function hasValue(value) {
  return value !== null && value !== undefined && value !== "";
}
