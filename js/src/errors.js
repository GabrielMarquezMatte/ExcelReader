export class ExcelReaderError extends Error {
  constructor(code, message, options) {
    super(message, options);
    this.name = "ExcelReaderError";
    this.code = code;
  }
}

export function closed() {
  return new ExcelReaderError("CLOSED", "The workbook is closed.");
}

export function passwordRequired() {
  return new ExcelReaderError("PASSWORD_REQUIRED", "The workbook is encrypted, and this package cannot decrypt it.");
}
