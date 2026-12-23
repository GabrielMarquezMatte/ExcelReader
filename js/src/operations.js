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
const ADD_STYLE = 11;
const COLUMN_STYLE = 12;
const COLUMN_WIDTH = 13;
const STYLE_NEXT = 14;

const MAX_UTF8_BYTES_PER_UNIT = 3;
const encoder = new TextEncoder();

export class OperationStream {
  #bytes = new Uint8Array(64 * 1024);
  #view = new DataView(this.#bytes.buffer);
  #length = 0;
  #styleCount = 0;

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

  /** Returns the style's id: its position in the stream, from 1. */
  addStyle(style) {
    const numbers = [
      style.fontFlags,
      style.fontColor,
      style.fillColor,
      style.horizontalAlignment,
      style.verticalAlignment,
      style.wrapText,
      style.indent,
      style.rotation,
      ...[style.left, style.right, style.top, style.bottom].flatMap((edge) => [edge.style, edge.color]),
    ];
    this.#float64(ADD_STYLE, style.fontSize);
    this.#int32s(numbers);
    this.#payloadText(style.numberFormat);
    this.#payloadText(style.fontName);
    this.#styleCount++;
    return this.#styleCount;
  }

  columnStyle(column, style) {
    this.#operation(COLUMN_STYLE, 0);
    this.#int32s([column, style]);
  }

  columnWidth(column, width) {
    this.#float64(COLUMN_WIDTH, width);
    this.#int32s([column]);
  }

  styleNext(style) {
    this.#operation(STYLE_NEXT, 4);
    this.#view.setInt32(this.#length, style, true);
    this.#length += 4;
  }

  toBytes() {
    return this.#bytes.slice(0, this.#length);
  }

  #operation(code, payloadCapacity) {
    this.#reserve(1 + payloadCapacity);
    this.#bytes[this.#length++] = code;
  }

  #reserve(count) {
    const required = this.#length + count;
    if (required > this.#bytes.length) {
      const grown = new Uint8Array(Math.max(required, this.#bytes.length * 2));
      grown.set(this.#bytes);
      this.#bytes = grown;
      this.#view = new DataView(grown.buffer);
    }
  }

  #int32s(values) {
    this.#reserve(4 * values.length);
    for (const value of values) {
      this.#view.setInt32(this.#length, value, true);
      this.#length += 4;
    }
  }

  #float64(code, value) {
    this.#operation(code, 8);
    this.#view.setFloat64(this.#length, value, true);
    this.#length += 8;
  }

  #text(code, value) {
    this.#operation(code, 0);
    this.#payloadText(value);
  }

  #payloadText(value) {
    this.#reserve(4 + value.length * MAX_UTF8_BYTES_PER_UNIT);
    const { written } = encoder.encodeInto(value, this.#bytes.subarray(this.#length + 4));
    this.#view.setInt32(this.#length, written, true);
    this.#length += 4 + written;
  }
}
