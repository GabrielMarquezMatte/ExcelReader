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

export function passwordIncorrect() {
  return new ExcelReaderError("PASSWORD_INCORRECT", "The password does not open the workbook.");
}

export function passwordRequired() {
  return new ExcelReaderError("PASSWORD_REQUIRED", "The workbook is encrypted. Pass its password.");
}
