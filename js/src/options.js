const WRITE_FORMATS = ["xlsx", "xlsb", "xls", "csv"];
const READ_FORMATS = ["auto", ...WRITE_FORMATS];
const PROTECTED_FORMATS = ["xlsx", "xlsb"];
const MAX_PASSWORD_LENGTH = 255;
const DEFAULT_BATCH_ROWS = 1000;
const MAX_INT32 = 2 ** 31 - 1;
const LIMITS = {
  maxTotalDecompressedBytes: Number.MAX_SAFE_INTEGER,
  maxCellBytes: MAX_INT32,
  maxSharedStringBytes: Number.MAX_SAFE_INTEGER,
  maxZipEntries: MAX_INT32,
  maxCells: Number.MAX_SAFE_INTEGER,
};
const COMMA = 44;
const DOUBLE_QUOTE = 34;
const BYTE_ORDER_MARK = [0xef, 0xbb, 0xbf];

/** Validates OpenOptions, whose format defaults to `defaultFormat`. In the numbers of the result, as in the ABI, 0 means "not given". */
export function toReadOptions(options, defaultFormat = "auto") {
  const { format, csv, limits, verifyZipChecksums, password } = fields(options, "options", [
    "format",
    "csv",
    "limits",
    "verifyZipChecksums",
    "password",
  ]);
  const readFormat = toFormat(format ?? defaultFormat, READ_FORMATS);
  const { delimiter, quote, encoding } = csvFields(csv, readFormat, ["delimiter", "quote", "encoding"]);
  const sniff = delimiter === "auto";
  if (sniff && quote !== undefined) {
    throw new TypeError('csv.quote cannot be given with delimiter: "auto", which detects it.');
  }
  return {
    format: readFormat,
    sniff,
    ...toDialect(sniff ? undefined : delimiter, quote),
    encoding: toEncoding(encoding),
    ...toLimits(limits),
    verifyZipChecksums: toBoolean(verifyZipChecksums, "verifyZipChecksums", true),
    password: toPassword(password),
  };
}

/** Validates WriteOptions, whose format defaults to `defaultFormat`. */
export function toWriteOptions(options, defaultFormat = "xlsx") {
  const { format, csv, password } = fields(options, "options", ["format", "csv", "password"]);
  const writeFormat = toFormat(format ?? defaultFormat, WRITE_FORMATS);
  const { delimiter, quote, bom } = csvFields(csv, writeFormat, ["delimiter", "quote", "bom"]);
  if (password !== undefined && !PROTECTED_FORMATS.includes(writeFormat)) {
    throw new TypeError(`Only ${PROTECTED_FORMATS.join(" and ")} can be written with a password; got ${writeFormat}.`);
  }
  return {
    format: writeFormat,
    ...toDialect(delimiter, quote),
    bom: toBoolean(bom, "csv.bom", false),
    password: toPassword(password),
  };
}

/** Validates BatchOptions and returns the rows per batch. */
export function toBatchRows(options) {
  const { rows = DEFAULT_BATCH_ROWS } = fields(options, "options", ["rows"]);
  return toPositiveInteger(rows, "rows", MAX_INT32);
}

/** Converts a text file to the UTF-8 the engines read. */
export function toUtf8(bytes, encoding) {
  if (encoding === null) {
    return bytes;
  }
  // Without `stream`, Node.js 20 decodes windows-1252 as Latin-1, which loses "€" and curly quotes.
  const decoder = new TextDecoder(encoding);
  return new TextEncoder().encode(decoder.decode(bytes, { stream: true }) + decoder.decode());
}

/** Puts the byte order mark, which no engine writes, in front of a written CSV. */
export function withByteOrderMark(bytes, { bom }) {
  if (!bom) {
    return bytes;
  }
  const marked = new Uint8Array(BYTE_ORDER_MARK.length + bytes.length);
  marked.set(BYTE_ORDER_MARK);
  marked.set(bytes, BYTE_ORDER_MARK.length);
  return marked;
}

/** Reads an object of optional properties, refusing one it does not know. */
export function fields(value, name, known) {
  if (value === undefined || value === null) {
    return {};
  }
  if (typeof value !== "object" || Symbol.iterator in value) {
    throw new TypeError(`${name} must be an object with named properties.`);
  }
  const unknown = Object.keys(value).find((key) => !known.includes(key));
  if (unknown !== undefined) {
    throw new TypeError(`${name} has no ${unknown}; it takes ${known.join(", ")}.`);
  }
  return value;
}

function csvFields(csv, format, known) {
  const values = fields(csv, "csv", known);
  if (format !== "csv" && Object.values(values).some((value) => value !== undefined)) {
    throw new TypeError(`csv applies only to the csv format; got ${format}.`);
  }
  return values;
}

function toFormat(format, formats) {
  if (!formats.includes(format)) {
    throw new TypeError(`format must be one of ${formats.join(", ")}; got ${format}.`);
  }
  return format;
}

function toDialect(delimiter, quote) {
  const dialect = { delimiter: toByte(delimiter, "csv.delimiter"), quote: toByte(quote, "csv.quote") };
  if ((dialect.delimiter || COMMA) === (dialect.quote || DOUBLE_QUOTE)) {
    throw new TypeError("csv.delimiter and csv.quote must differ.");
  }
  return dialect;
}

function toByte(character, name) {
  if (character === undefined) {
    return 0;
  }
  if (typeof character !== "string" || !/^[\x01-\x09\x0b\x0c\x0e-\x7f]$/.test(character)) {
    throw new TypeError(`${name} must be one ASCII character other than a line break.`);
  }
  return character.charCodeAt(0);
}

// The message leaves the value out, because it may end up in a log.
function toPassword(password) {
  if (password === undefined) {
    return null;
  }
  if (typeof password !== "string" || password === "" || password.length > MAX_PASSWORD_LENGTH) {
    throw new TypeError(`password must be a string of 1 to ${MAX_PASSWORD_LENGTH} characters.`);
  }
  // Encoding would replace half of a surrogate pair, and the file would take another password than this one.
  if (!password.isWellFormed()) {
    throw new TypeError("password must be well-formed Unicode text.");
  }
  return password;
}

function toEncoding(label) {
  if (label === undefined) {
    return null;
  }
  const { encoding } = new TextDecoder(label);
  return encoding === "utf-8" ? null : encoding;
}

function toLimits(limits) {
  const given = fields(limits, "limits", Object.keys(LIMITS));
  return Object.fromEntries(Object.entries(LIMITS).map(([name, max]) => [name, toLimit(given[name], name, max)]));
}

function toLimit(value, name, max) {
  return value === undefined ? 0 : toPositiveInteger(value, `limits.${name}`, max);
}

function toPositiveInteger(value, name, max) {
  if (!Number.isInteger(value) || value < 1 || value > max) {
    throw new RangeError(`${name} must be an integer from 1 to ${max}.`);
  }
  return value;
}

function toBoolean(value, name, fallback) {
  if (value === undefined) {
    return fallback;
  }
  if (typeof value !== "boolean") {
    throw new TypeError(`${name} must be true or false.`);
  }
  return value;
}
