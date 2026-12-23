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

export type ExcelReaderErrorCode = "READ_FAILED" | "WRITE_FAILED" | "PASSWORD_REQUIRED" | "NATIVE_UNAVAILABLE" | "CLOSED";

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
  /** Releases the workbook. Safe to call twice. */
  close(): Promise<void>;
}

/** Opens a workbook held in memory. Close it when done. */
export declare function openWorkbook(data: Uint8Array | ArrayBuffer, options?: OpenOptions): Promise<Workbook>;

export interface WriteOptions {
  /** Defaults to `"xlsx"`. */
  format?: Exclude<WorkbookFormat, "auto">;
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

export interface SheetInput {
  /** Defaults to `Sheet1`, `Sheet2` and so on, by position. A CSV does not record it. */
  name?: string;
  /**
   * `null` and `undefined` leave a cell empty. A `Date` writes the clock time in its UTC fields. A
   * `CellError` is written as text.
   */
  rows: Iterable<readonly (CellValue | undefined)[]>;
}

/** Writes a workbook to memory. A CSV takes exactly one sheet. */
export declare function writeWorkbook(sheets: readonly SheetInput[], options?: WriteOptions): Promise<Uint8Array>;
