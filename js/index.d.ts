/** `"auto"` detects XLSX, XLSB and XLS. CSV has no signature, so it must be asked for. */
export type WorkbookFormat = "auto" | "xlsx" | "xlsb" | "xls" | "csv";

export interface OpenOptions {
  /** Defaults to `"auto"`. */
  format?: WorkbookFormat;
  /** Only with `format: "csv"`. */
  csv?: CsvReadOptions;
  limits?: ReadLimits;
  /** Fails on XLSX and XLSB files whose contents do not match their checksums. Defaults to `true`. */
  verifyZipChecksums?: boolean;
  /** Opens an encrypted XLSX or XLSB file. A file that is not encrypted ignores it. */
  password?: string;
}

export interface CsvReadOptions {
  /** One ASCII character, or `"auto"` to detect the delimiter and the quote. Defaults to `","`. */
  delimiter?: string;
  /** One ASCII character. Defaults to `'"'`. */
  quote?: string;
  /** Any encoding name `TextDecoder` takes, such as `"windows-1252"`. Defaults to `"utf-8"`. */
  encoding?: string;
}

/** Positive integers. Going over one fails with `READ_FAILED`. */
export interface ReadLimits {
  /** What one sheet and the shared parts may decompress to. Defaults to 512 MiB. */
  maxTotalDecompressedBytes?: number;
  /** What a cell's value or a CSV record may take when it is copied to be decoded. Defaults to 32 MiB. */
  maxCellBytes?: number;
  /** The table of texts an Excel file shares between cells. Defaults to 128 MiB. */
  maxSharedStringBytes?: number;
  /** The files inside an XLSX or XLSB file. Defaults to 65,536. */
  maxZipEntries?: number;
  /**
   * The cells one `rows()`, `records()` or batch may hold, counting the empty ones before the last of
   * each row, or each key of each record. Defaults to 20,000,000.
   */
  maxCells?: number;
}

/** A cell holding an Excel error, such as `#DIV/0!`. */
export declare class CellError {
  readonly code: string;
  constructor(code: string);
  toString(): string;
}

/** `null` is an empty cell. A `Date` carries the cell's clock time in its UTC fields. */
export type CellValue = string | number | boolean | Date | CellError | null;

/** Cell values by column. Rows stop at their last cell, so lengths differ. */
export type Row = CellValue[];

export type ExcelReaderErrorCode = "READ_FAILED" | "WRITE_FAILED" | "PASSWORD_REQUIRED" | "PASSWORD_INCORRECT" | "NATIVE_UNAVAILABLE" | "CLOSED";

export declare class ExcelReaderError extends Error {
  readonly code: ExcelReaderErrorCode;
}

export interface Sheet {
  readonly name: string;
  /** Excel offers `"hidden"` sheets in its Unhide menu, and `"veryHidden"` ones only to macros. */
  readonly visibility: "visible" | "hidden" | "veryHidden";
}

/** A range formatted as a table in Excel. Positions are zero-based and include the header and totals rows. */
export interface Table {
  readonly name: string;
  /** The name of the sheet that holds it. */
  readonly sheet: string;
  readonly firstRow: number;
  readonly lastRow: number;
  readonly firstColumn: number;
  readonly lastColumn: number;
  readonly headerRowCount: number;
  readonly totalsRowCount: number;
}

/** A sheet by zero-based index, by name ignoring case or from `sheets`, or a table from `tables`. */
export type Source = number | string | Sheet | Table;

export interface BatchOptions {
  /** The most rows a batch has. Defaults to 1000. */
  rows?: number;
}

export interface Workbook {
  /** The sheets in workbook order, hidden ones included. A CSV has one sheet, named `""`. */
  readonly sheets: readonly Sheet[];
  /** The Excel tables. XLS and CSV have none. */
  readonly tables: readonly Table[];
  /**
   * Reads a whole sheet or table. Defaults to the first sheet. A table gives its header row and data rows,
   * without the totals row, starting at the table's first column.
   */
  rows(source?: Source): Promise<Row[]>;
  /**
   * Reads a sheet or table as objects, with the first row's values as keys. A column without a header is
   * named `Column1`, `Column2` and so on by position, and a repeated header gains `_2`, `_3`. Every object
   * has every key, with `null` for an empty cell. Rows and columns with no value are left out.
   */
  records(source?: Source): Promise<Record<string, CellValue>[]>;
  /**
   * Reads like `rows`, a batch at a time, without holding the whole sheet in memory. Closing the workbook
   * ends a running loop with `CLOSED`.
   */
  batches(source?: Source, options?: BatchOptions): AsyncGenerator<Row[], void, undefined>;
  /** Releases the workbook. Safe to call twice. */
  close(): Promise<void>;
}

/** Opens a workbook held in memory. Close it when done. */
export declare function openWorkbook(data: Uint8Array | ArrayBuffer, options?: OpenOptions): Promise<Workbook>;

export interface WriteOptions {
  /** Defaults to `"xlsx"`. */
  format?: Exclude<WorkbookFormat, "auto">;
  /** Encrypts the file, so that Excel asks for this password to open it. Only for `xlsx` and `xlsb`; at most 255 characters. */
  password?: string;
  /** Only with `format: "csv"`. */
  csv?: CsvWriteOptions;
}

export interface CsvWriteOptions {
  /** One ASCII character. Defaults to `","`. */
  delimiter?: string;
  /** One ASCII character. Defaults to `'"'`. */
  quote?: string;
  /** Starts the file with the mark Excel needs to read accented letters. Defaults to `false`. */
  bom?: boolean;
}

export type BorderStyle =
  | "none"
  | "thin"
  | "medium"
  | "dashed"
  | "dotted"
  | "thick"
  | "double"
  | "hair"
  | "mediumDashed"
  | "dashDot"
  | "mediumDashDot"
  | "dashDotDot"
  | "mediumDashDotDot"
  | "slantDashDot";

export type HorizontalAlignment =
  | "general"
  | "left"
  | "center"
  | "right"
  | "fill"
  | "justify"
  | "centerContinuous"
  | "distributed";

export type VerticalAlignment = "bottom" | "top" | "center" | "justify" | "distributed";

export interface Border {
  /** Defaults to `"none"`. */
  style?: BorderStyle;
  /** `"#RRGGBB"`. */
  color?: string;
}

/** Colors are `"#RRGGBB"`. A CSV ignores styles. */
export interface CellStyle {
  /**
   * An Excel number format, such as `"#,##0.00"` or `"dd/mm/yyyy"`. A `Date` without one is shown as
   * `yyyy-mm-dd`, with `hh:mm:ss` when it has a time.
   */
  numberFormat?: string;
  fontName?: string;
  /** In points, from 1 to 409. */
  fontSize?: number;
  fontColor?: string;
  fillColor?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  horizontalAlignment?: HorizontalAlignment;
  verticalAlignment?: VerticalAlignment;
  wrapText?: boolean;
  /** From 0 to 15. */
  indent?: number;
  /** Degrees from -90 to 90, or `"stacked"` for letters one below the other. */
  rotation?: number | "stacked";
  border?: { left?: Border; right?: Border; top?: Border; bottom?: Border };
}

/** A value with a style of its own, which replaces its column's instead of adding to it. */
export interface StyledCell {
  value: CellValue | undefined;
  style?: CellStyle;
}

/**
 * `null` and `undefined` leave a cell empty. A `Date` writes the clock time in its UTC fields. A
 * `CellError` is written as text.
 */
export type CellInput = CellValue | undefined | StyledCell;

export interface Column {
  /** When any column has one, the first row written is a header row. */
  header?: string;
  /** The property object rows keep this column in. Defaults to `header`. */
  key?: string;
  /** In characters, from 0 to 255. A CSV ignores it. */
  width?: number;
  /** For the cells below the header. */
  style?: CellStyle;
}

/**
 * An object with a {@link CellInput} in each property. The second form admits rows typed by an interface,
 * whose properties TypeScript does not check here; a wrong value fails when it is written.
 */
export type ObjectRow = Readonly<Record<string, CellInput>> | (object & { readonly [Symbol.iterator]?: never });

export interface SheetInput {
  /** Defaults to `Sheet1`, `Sheet2` and so on, by position. A CSV does not record it. */
  name?: string;
  /** Left out, rows that are objects take their columns and header from the keys of the first one. */
  columns?: readonly Column[];
  /** For the header row that `columns` or object rows give. */
  headerStyle?: CellStyle;
  /** Either all arrays, or all objects. */
  rows: Iterable<readonly CellInput[]> | Iterable<ObjectRow>;
}

/** Writes a workbook to memory. A CSV takes exactly one sheet. */
export declare function writeWorkbook(sheets: readonly SheetInput[], options?: WriteOptions): Promise<Uint8Array>;
