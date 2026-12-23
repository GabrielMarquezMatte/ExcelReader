/** `"auto"` detects XLSX, XLSB and XLS. CSV has no signature, so it must be asked for. */
export type WorkbookFormat = "auto" | "xlsx" | "xlsb" | "xls" | "csv";

export interface OpenOptions {
  /** Defaults to `"auto"`. */
  format?: WorkbookFormat;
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

export interface Workbook {
  /** Sheet names in workbook order. A CSV has one sheet, named `""`. */
  readonly sheets: readonly string[];
  /** Reads a whole sheet, by zero-based index or by name ignoring case. Defaults to the first one. */
  rows(sheet?: number | string): Promise<Row[]>;
  /** Releases the workbook. Safe to call twice. */
  close(): Promise<void>;
}

/** Opens a workbook held in memory. Close it when done. */
export declare function openWorkbook(data: Uint8Array | ArrayBuffer, options?: OpenOptions): Promise<Workbook>;

export interface WriteOptions {
  /** Defaults to `"xlsx"`. */
  format?: Exclude<WorkbookFormat, "auto">;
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
