// Binds src/ExcelReader.Native/include/excelreader.h.
import { createRequire } from "node:module";
import { setImmediate } from "node:timers/promises";
import koffi from "koffi";
import { ExcelReaderError, closed, passwordIncorrect, passwordRequired } from "./errors.js";
import { writeSheets } from "./sheets.js";
import { toSheet, toTable } from "./workbook.js";

const ABI_VERSION = 7;
const XL_OK = 0;
const XL_EOF = -1;
const XL_BUFFER_TOO_SMALL = -2;
const XL_STATUS_PASSWORD_REQUIRED = -6;
const XL_STATUS_PASSWORD_INCORRECT = -7;
const XL_T_STRING = 0;
const XL_OPT_FALSE = 1;
const XL_OPT_TRUE = 2;
const TABLE_INFO_FIELDS = 7;
const BATCH_BYTES = 256 * 1024;
const INT32 = 4;
const FORMATS = { auto: 0, xls: 1, xlsx: 2, xlsb: 3, csv: 4 };
const LIBRARY_FILES = {
  win32: "ExcelReader.Native.dll",
  darwin: "ExcelReader.Native.dylib",
  linux: "ExcelReader.Native.so",
};
// The names .NET tries, in its order.
const OPENSSL_LIBRARIES = ["libssl.so.3", "libssl.so.1.1", "libssl.so.4"];

let api;
let openSsl;

export function openNative(bytes, options) {
  api ??= load();
  return open((...rest) => api.openMemory(bytes, bytes.length, ...rest), options);
}

export function openNativeFile(path, options) {
  api ??= load();
  return open((...rest) => api.openFile(path, Buffer.byteLength(path), ...rest), options);
}

function open(call, options) {
  if (options.password !== null) {
    loadOpenSsl();
  }
  const workbook = [null];
  check(call(FORMATS[options.format], openOptions(options), workbook));
  const handle = workbook[0];
  return {
    sheets: () => sheets(handle),
    tables: (sheetList) => tables(handle, sheetList),
    isDate1904: () => readInt((output) => api.isDate1904(handle, output)) !== 0,
    readRows: (source) => readRows(handle, source),
    openCursor: (source) => openCursor(handle, source),
    close: () => api.close(handle),
  };
}

export function writeNative(sheets, options) {
  api ??= load();
  return write(sheets, options, api.openWriter, writtenBytes);
}

export function encryptNative(bytes, password) {
  loadOpenSsl();
  api ??= load();
  return takeBuffer((buffer) =>
    api.encryptPackage(bytes, bytes.length, password, Buffer.byteLength(password), buffer),
  );
}

export function writeNativeFile(sheets, path, options) {
  api ??= load();
  const openWriter = (...rest) => api.openFileWriter(path, Buffer.byteLength(path), ...rest);
  write(sheets, options, openWriter, (handle) => checkWrite(api.closeWriter(handle)));
}

function write(sheets, options, openWriter, finish) {
  const writer = [null];
  checkWrite(openWriter(FORMATS[options.format], writeOptions(options), writer));
  const handle = writer[0];
  try {
    writeSheets(sheets, writerSink(handle));
    return finish(handle);
  } finally {
    // Refused, with no effect, once closeWriter has released the handle.
    api.abortWriter(handle);
  }
}

function openOptions(options) {
  return {
    struct_size: api.openOptionsSize,
    csv_sniff_dialect: options.sniff ? XL_OPT_TRUE : XL_OPT_FALSE,
    csv_delimiter: options.delimiter,
    csv_quote: options.quote,
    csv_detect_bom: 0,
    csv_max_cell_bytes: 0,
    csv_intern_strings: 0,
    max_total_decompressed_bytes: options.maxTotalDecompressedBytes,
    max_cell_bytes: options.maxCellBytes,
    max_shared_string_bytes: options.maxSharedStringBytes,
    max_zip_entries: options.maxZipEntries,
    prefetch_decompression: 0,
    intern_strings: 0,
    password: options.password,
    password_len: Buffer.byteLength(options.password ?? ""),
    source_cache_bytes: 0,
    max_buffered_bytes: 0,
    source_block_size: 0,
    verify_zip_checksums: options.verifyZipChecksums ? XL_OPT_TRUE : XL_OPT_FALSE,
  };
}

function writeOptions(options) {
  return {
    struct_size: api.writeOptionsSize,
    sheet_name_len: 0,
    sheet_name: null,
    csv_delimiter: options.delimiter,
    csv_quote: options.quote,
    date1904: 0,
    use_shared_strings: 0,
    degree_of_parallelism: 1,
    batch_rows: 0,
  };
}

function writerSink(handle) {
  return {
    startSheet: (name) => checkWrite(api.startSheet(handle, name, Buffer.byteLength(name))),
    endSheet: () => checkWrite(api.endSheet(handle)),
    startRow: () => checkWrite(api.startRow(handle)),
    endRow: () => checkWrite(api.endRow(handle)),
    empty: () => checkWrite(api.writeNull(handle, XL_T_STRING)),
    string: (value) => checkWrite(api.writeString(handle, value, Buffer.byteLength(value))),
    number: (value) => checkWrite(api.writeFloat64(handle, value)),
    boolean: (value) => checkWrite(api.writeBool(handle, value ? 1 : 0)),
    addStyle: (style) => readInt((id) => api.addStyle(handle, cellStyle(style), id), "WRITE_FAILED"),
    columnStyle: (column, style) => checkWrite(api.setColumnStyle(handle, column, style)),
    columnWidth: (column, width) => checkWrite(api.setColumnWidth(handle, column, width)),
    styleNext: (style) => checkWrite(api.styleNextCell(handle, style)),
    date: (milliseconds) => checkWrite(api.writeTimestamp(handle, BigInt(milliseconds) * 1000n)),
  };
}

function cellStyle(style) {
  return {
    struct_size: api.cellStyleSize,
    number_format_len: Buffer.byteLength(style.numberFormat),
    number_format: style.numberFormat,
    font_name: style.fontName,
    font_name_len: Buffer.byteLength(style.fontName),
    font_flags: style.fontFlags,
    font_size: style.fontSize,
    font_color: style.fontColor,
    fill_color: style.fillColor,
    horizontal_alignment: style.horizontalAlignment,
    vertical_alignment: style.verticalAlignment,
    wrap_text: style.wrapText,
    indent: style.indent,
    rotation: style.rotation,
    left: style.left,
    right: style.right,
    top: style.top,
    bottom: style.bottom,
  };
}

function writtenBytes(handle) {
  return takeBuffer((buffer) => api.writerBytes(handle, buffer));
}

/** Copies the bytes a call returns and frees its buffer. */
function takeBuffer(call) {
  const buffer = {};
  checkWrite(call(buffer));
  try {
    return new Uint8Array(koffi.view(buffer.data, Number(buffer.len))).slice();
  } finally {
    api.freeBuffer(buffer);
  }
}

function load() {
  const path = libraryPath();
  const library = koffi.load(path);
  const abiVersion = library.func("xl_abi_version", "int32", [])();
  if (abiVersion !== ABI_VERSION) {
    throw new ExcelReaderError("NATIVE_UNAVAILABLE", `${path} has ABI version ${abiVersion}; expected ${ABI_VERSION}.`);
  }
  return bindFunctions(library, defineStructs());
}

/**
 * Loads the system's OpenSSL before the native library does, isolated from the copy inside Node.js. Mixed, two
 * different versions crash the process. A missing OpenSSL would abort it too, so that is an error here.
 */
function loadOpenSsl() {
  if (process.platform !== "linux" || openSsl !== undefined) {
    return;
  }
  for (const name of OPENSSL_LIBRARIES) {
    try {
      openSsl = koffi.load(name, { deep: true });
      return;
    } catch {
      // Not installed; the next version may be.
    }
  }
  throw new ExcelReaderError("NATIVE_UNAVAILABLE", "Passwords need OpenSSL (libssl), which is not installed on this system.");
}

function defineStructs() {
  const openOptions = koffi.struct({
    struct_size: "int32",
    csv_sniff_dialect: "int32",
    csv_delimiter: "int32",
    csv_quote: "int32",
    csv_detect_bom: "int32",
    csv_max_cell_bytes: "int32",
    csv_intern_strings: "int32",
    max_total_decompressed_bytes: "int64",
    max_cell_bytes: "int32",
    max_shared_string_bytes: "int64",
    max_zip_entries: "int32",
    prefetch_decompression: "int32",
    intern_strings: "int32",
    password: "str",
    password_len: "int32",
    source_cache_bytes: "int64",
    max_buffered_bytes: "int64",
    source_block_size: "int32",
    verify_zip_checksums: "int32",
  });
  const writeOptions = koffi.struct({
    struct_size: "int32",
    sheet_name_len: "int32",
    sheet_name: "const uint8 *",
    csv_delimiter: "int32",
    csv_quote: "int32",
    date1904: "int32",
    use_shared_strings: "int32",
    degree_of_parallelism: "int32",
    batch_rows: "int32",
  });
  const border = koffi.struct({ style: "int32", color: "int32" });
  const cellStyle = koffi.struct({
    struct_size: "int32",
    number_format_len: "int32",
    number_format: "str",
    font_name: "str",
    font_name_len: "int32",
    font_flags: "int32",
    font_size: "double",
    font_color: "int32",
    fill_color: "int32",
    horizontal_alignment: "int32",
    vertical_alignment: "int32",
    wrap_text: "int32",
    indent: "int32",
    rotation: "int32",
    left: border,
    right: border,
    top: border,
    bottom: border,
  });
  const buffer = koffi.struct({ data: "void *", len: "int64" });
  return { openOptions, writeOptions, cellStyle, buffer };
}

function bindFunctions(library, { openOptions, writeOptions, cellStyle, buffer }) {
  const outPointer = koffi.out(koffi.pointer("void *"));
  const outInt = koffi.out(koffi.pointer("int32"));
  const bind = (name, ...parameters) => library.func(name, "int32", parameters);
  return {
    openOptionsSize: koffi.sizeof(openOptions),
    writeOptionsSize: koffi.sizeof(writeOptions),
    cellStyleSize: koffi.sizeof(cellStyle),
    openMemory: bind("xl_open_memory", "const uint8 *", "int32", "int32", koffi.pointer(openOptions), outPointer),
    openFile: bind("xl_open_file", "str", "int32", "int32", koffi.pointer(openOptions), outPointer),
    close: bind("xl_close", "void *"),
    sheetCount: bind("xl_sheet_count", "void *", outInt),
    sheetNameAt: bind("xl_sheet_name_at", "void *", "int32", "uint8 *", "int32", outInt),
    sheetVisibilityAt: bind("xl_sheet_visibility_at", "void *", "int32", outInt),
    tableCount: bind("xl_table_count", "void *", outInt),
    tableNameAt: bind("xl_table_name_at", "void *", "int32", "uint8 *", "int32", outInt),
    tableInfoAt: bind("xl_table_info_at", "void *", "int32", "int32 *"),
    isDate1904: bind("xl_is_date1904", "void *", outInt),
    rowsOpen: bind("xl_rows_open", "void *", "int32", outPointer),
    rowsNext: bind("xl_rows_next", "void *", "uint8 *", "int32", outInt),
    rowsReadAllBlob: bind("xl_rows_read_all_blob", "void *", "uint8 *", "int32", outInt),
    rowsClose: bind("xl_rows_close", "void *"),
    openWriter: bind("xl_open_write_handle_to_memory", "int32", koffi.pointer(writeOptions), outPointer),
    openFileWriter: bind(
      "xl_open_write_handle",
      "str",
      "int32",
      "int32",
      koffi.pointer(writeOptions),
      outPointer,
    ),
    closeWriter: bind("xl_close_write_handle", "void *"),
    startSheet: bind("xl_start_sheet", "void *", "str", "int32"),
    endSheet: bind("xl_end_sheet", "void *"),
    startRow: bind("xl_start_row", "void *"),
    endRow: bind("xl_end_row", "void *"),
    addStyle: bind("xl_add_style", "void *", koffi.pointer(cellStyle), outInt),
    setColumnStyle: bind("xl_set_column_style", "void *", "int32", "int32"),
    setColumnWidth: bind("xl_set_column_width", "void *", "int32", "double"),
    styleNextCell: bind("xl_style_next_cell", "void *", "int32"),
    writeNull: bind("xl_write_null", "void *", "int32"),
    writeString: bind("xl_write_string", "void *", "str", "int32"),
    writeFloat64: bind("xl_write_float64", "void *", "double"),
    writeBool: bind("xl_write_bool", "void *", "int32"),
    writeTimestamp: bind("xl_write_timestamp", "void *", "int64"),
    writerBytes: bind("xl_write_handle_bytes", "void *", koffi.out(koffi.pointer(buffer))),
    abortWriter: bind("xl_abort_write_handle", "void *"),
    encryptPackage: bind(
      "xl_encrypt_package_to_memory",
      "const uint8 *",
      "int32",
      "str",
      "int32",
      koffi.out(koffi.pointer(buffer)),
    ),
    freeBuffer: library.func("xl_free_buffer", "void", [koffi.pointer(buffer)]),
    lastError: bind("xl_last_error", "uint8 *", "int32", outInt),
  };
}

function libraryPath() {
  if (process.env.EXCELREADER_NATIVE_LIB) {
    return process.env.EXCELREADER_NATIVE_LIB;
  }
  const name = `@excelreader/native-${platformName()}`;
  try {
    return createRequire(import.meta.url).resolve(`${name}/${LIBRARY_FILES[process.platform]}`);
  } catch (error) {
    throw new ExcelReaderError(
      "NATIVE_UNAVAILABLE",
      `${name} is not installed. Either this platform is not supported or optional dependencies were skipped.`,
      { cause: error },
    );
  }
}

function platformName() {
  const name = `${process.platform}-${process.arch}`;
  if (process.platform !== "linux") {
    return name;
  }
  const glibc = process.report.getReport().header.glibcVersionRuntime;
  return `${name}-${glibc ? "gnu" : "musl"}`;
}

function sheets(handle) {
  const visibilityAt = (index) => readInt((output) => api.sheetVisibilityAt(handle, index, output));
  return names(handle, api.sheetCount, api.sheetNameAt).map((name, i) => toSheet(name, visibilityAt(i)));
}

function tables(handle, sheetList) {
  return names(handle, api.tableCount, api.tableNameAt).map((name, i) => {
    const info = new Int32Array(TABLE_INFO_FIELDS);
    check(api.tableInfoAt(handle, i, info));
    return toTable(name, info, sheetList);
  });
}

function names(handle, countOf, nameAt) {
  const count = readInt((output) => countOf(handle, output));
  return Array.from({ length: count }, (_, i) =>
    readBuffer(256, (...buffer) => nameAt(handle, i, ...buffer)).toString("utf8"),
  );
}

function openCursor(workbook, source) {
  const output = [null];
  check(api.rowsOpen(workbook, source, output));
  let cursor = output[0];
  let buffer = Buffer.allocUnsafe(BATCH_BYTES);
  return {
    async next(maxRows) {
      // Without this, a loop over the batches would keep every other request waiting until its end.
      await setImmediate();
      if (cursor === null) {
        throw closed();
      }
      const batch = readBatch(cursor, maxRows, buffer);
      buffer = batch.buffer;
      return batch.rowCount === 0 ? null : buffer.subarray(0, batch.length);
    },
    close() {
      if (cursor !== null) {
        api.rowsClose(cursor);
        cursor = null;
      }
    },
  };
}

/** Fills `buffer`, or a larger copy, in the layout of xl_rows_read_all_blob. */
function readBatch(cursor, maxRows, buffer) {
  const written = [0];
  let length = INT32;
  let rowCount = 0;
  while (rowCount < maxRows) {
    const start = length + INT32;
    const status = api.rowsNext(cursor, buffer.subarray(start), Math.max(buffer.length - start, 0), written);
    if (status === XL_EOF) {
      break;
    }
    if (status === XL_BUFFER_TOO_SMALL) {
      buffer = grow(buffer, start + written[0]);
      continue;
    }
    check(status);
    buffer.writeInt32LE(written[0], length);
    length = start + written[0];
    rowCount++;
  }
  buffer.writeInt32LE(rowCount, 0);
  return { buffer, length, rowCount };
}

function grow(buffer, required) {
  const grown = Buffer.allocUnsafe(Math.max(required, buffer.length * 2));
  buffer.copy(grown);
  return grown;
}

function readRows(handle, source) {
  const cursor = [null];
  check(api.rowsOpen(handle, source, cursor));
  try {
    return readBuffer(4, (...buffer) => api.rowsReadAllBlob(cursor[0], ...buffer));
  } finally {
    api.rowsClose(cursor[0]);
  }
}

function readInt(call, code) {
  const value = [0];
  check(call(value), code);
  return value[0];
}

function readBuffer(capacity, call) {
  const length = [0];
  let buffer = Buffer.allocUnsafe(capacity);
  let status = call(buffer, buffer.length, length);
  if (status === XL_BUFFER_TOO_SMALL) {
    buffer = Buffer.allocUnsafe(length[0]);
    status = call(buffer, buffer.length, length);
  }
  check(status);
  return buffer.subarray(0, length[0]);
}

function checkWrite(status) {
  check(status, "WRITE_FAILED");
}

function check(status, code = "READ_FAILED") {
  if (status === XL_OK) {
    return;
  }
  if (status === XL_STATUS_PASSWORD_REQUIRED) {
    throw passwordRequired();
  }
  if (status === XL_STATUS_PASSWORD_INCORRECT) {
    throw passwordIncorrect();
  }
  throw new ExcelReaderError(code, lastError() || `The native library returned status ${status}.`);
}

function lastError() {
  const length = [0];
  const buffer = Buffer.allocUnsafe(4096);
  if (api.lastError(buffer, buffer.length, length) !== XL_OK) {
    return "";
  }
  return buffer.toString("utf8", 0, length[0]);
}
