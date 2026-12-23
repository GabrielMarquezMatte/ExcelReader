/** The formats each library reads. Every one of them writes XLSX. */
export const LIBRARIES = {
  excelreader: ["xlsx", "xlsb", "xls"],
  hucre: ["xlsx", "xls"],
  "excel-file": ["xlsx"],
  sheetjs: ["xlsx", "xlsb", "xls"],
  exceljs: ["xlsx"],
};

/** The libraries named on the command line, or all of them. */
export function selected() {
  const names = process.argv.slice(2);
  const unknown = names.filter((name) => !Object.hasOwn(LIBRARIES, name));
  if (unknown.length > 0) {
    throw new Error(`Unknown library: ${unknown.join(", ")}. Choose from ${Object.keys(LIBRARIES).join(", ")}.`);
  }
  return names.length > 0 ? names : Object.keys(LIBRARIES);
}
