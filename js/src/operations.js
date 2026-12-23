// The operation stream src/ExcelReader.Wasm/WorkbookOperations.cs replays, little-endian.
const START_SHEET = 1;
const END_SHEET = 2;
const START_ROW = 3;
const END_ROW = 4;
const EMPTY = 5;
const STRING = 6;
const NUMBER = 7;
const FALSE = 8;
const TRUE = 9;
const DATE = 10;

const MAX_UTF8_BYTES_PER_UNIT = 3;
const encoder = new TextEncoder();

export class OperationStream {
  #bytes = new Uint8Array(64 * 1024);
  #view = new DataView(this.#bytes.buffer);
  #length = 0;

  startSheet(name) {
    this.#text(START_SHEET, name);
  }

  endSheet() {
    this.#operation(END_SHEET, 0);
  }

  startRow() {
    this.#operation(START_ROW, 0);
  }

  endRow() {
    this.#operation(END_ROW, 0);
  }

  empty() {
    this.#operation(EMPTY, 0);
  }

  string(value) {
    this.#text(STRING, value);
  }

  number(value) {
    this.#float64(NUMBER, value);
  }

  boolean(value) {
    this.#operation(value ? TRUE : FALSE, 0);
  }

  date(milliseconds) {
    this.#float64(DATE, milliseconds);
  }

  toBytes() {
    return this.#bytes.slice(0, this.#length);
  }

  #operation(code, payloadCapacity) {
    const required = this.#length + 1 + payloadCapacity;
    if (required > this.#bytes.length) {
      const grown = new Uint8Array(Math.max(required, this.#bytes.length * 2));
      grown.set(this.#bytes);
      this.#bytes = grown;
      this.#view = new DataView(grown.buffer);
    }
    this.#bytes[this.#length++] = code;
  }

  #float64(code, value) {
    this.#operation(code, 8);
    this.#view.setFloat64(this.#length, value, true);
    this.#length += 8;
  }

  #text(code, value) {
    this.#operation(code, 4 + value.length * MAX_UTF8_BYTES_PER_UNIT);
    const { written } = encoder.encodeInto(value, this.#bytes.subarray(this.#length + 4));
    this.#view.setInt32(this.#length, written, true);
    this.#length += 4 + written;
  }
}
