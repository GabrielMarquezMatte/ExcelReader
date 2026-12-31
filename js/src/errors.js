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

export function tooManyCells(maxCells) {
  return new ExcelReaderError(
    "READ_FAILED",
    `The data takes more than ${maxCells} cells, counting the empty ones before the last of each row. ` +
      "Read it with batches(), or raise limits.maxCells.",
  );
}

export function passwordIncorrect() {
  return new ExcelReaderError("PASSWORD_INCORRECT", "The password does not open the workbook.");
}

export function passwordRequired() {
  return new ExcelReaderError("PASSWORD_REQUIRED", "The workbook is encrypted. Pass its password.");
}
