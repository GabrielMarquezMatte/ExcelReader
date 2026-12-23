// What Node.js has besides index.d.ts: files.
import type { OpenOptions, SheetInput, Workbook, WriteOptions } from "./index.js";

export * from "./index.js";

/**
 * Opens a workbook held in memory, or a file by its path or `file:` URL. A path ending in `.csv` is read as
 * CSV unless `format` says otherwise. The file stays open until the workbook is closed. Close it when done.
 */
export declare function openWorkbook(
  source: Uint8Array | ArrayBuffer | string | URL,
  options?: OpenOptions,
): Promise<Workbook>;

/**
 * Writes a workbook to a file, given its path or `file:` URL. The extension chooses the format, XLSX when it
 * is none of the four, unless `format` says otherwise. An existing file is replaced only when the write succeeds.
 */
export declare function writeWorkbookFile(
  file: string | URL,
  sheets: readonly SheetInput[],
  options?: WriteOptions,
): Promise<void>;
