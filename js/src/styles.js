import { fields } from "./options.js";

/** The style of a cell that has none. It needs no registering. */
export const GENERAL_STYLE = 0;

const DATE_FORMAT = "yyyy-mm-dd";
const DATE_TIME_FORMAT = "yyyy-mm-dd hh:mm:ss";
const MS_PER_DAY = 86_400_000;
const UNSET_COLOR = -1;
const STACKED_TEXT = 255;
const NO_STYLE = Object.freeze({});

// Each position is the number of XL_FONT_*, XL_BORDER_*, XL_HALIGN_* and XL_VALIGN_* in excelreader.h.
const FONT_FLAGS = { bold: 1, italic: 2, underline: 4, strikethrough: 8 };
const BORDER_STYLES = [
  "none",
  "thin",
  "medium",
  "dashed",
  "dotted",
  "thick",
  "double",
  "hair",
  "mediumDashed",
  "dashDot",
  "mediumDashDot",
  "dashDotDot",
  "mediumDashDotDot",
  "slantDashDot",
];
const HORIZONTAL_ALIGNMENTS = [
  "general",
  "left",
  "center",
  "right",
  "fill",
  "justify",
  "centerContinuous",
  "distributed",
];
const VERTICAL_ALIGNMENTS = ["bottom", "top", "center", "justify", "distributed"];
const EDGES = ["left", "right", "top", "bottom"];
const PROPERTIES = [
  "numberFormat",
  "fontName",
  "fontSize",
  "fontColor",
  "fillColor",
  ...Object.keys(FONT_FLAGS),
  "horizontalAlignment",
  "verticalAlignment",
  "wrapText",
  "indent",
  "rotation",
  "border",
];

/** Registers each different style once with a writer. */
export class StyleTable {
  #sink;
  #entries = new WeakMap();
  #ids = new Map();

  constructor(sink) {
    this.#sink = sink;
  }

  /** Gets a style's id. `numberFormat` is used when the style has none of its own. */
  id(style, numberFormat = "") {
    let entry = this.#entries.get(style);
    if (entry === undefined) {
      entry = { record: toStyle(style), ids: new Map() };
      this.#entries.set(style, entry);
    }
    let id = entry.ids.get(numberFormat);
    if (id === undefined) {
      id = this.#register({ ...entry.record, numberFormat: entry.record.numberFormat || numberFormat });
      entry.ids.set(numberFormat, id);
    }
    return id;
  }

  /** Gets the id to give a cell, or null when its column's style, or none, already shows it right. */
  cellId(value, cellStyle, columnStyle) {
    if (!(value instanceof Date)) {
      return cellStyle === undefined ? null : this.id(cellStyle);
    }
    const hasTime = value.getTime() % MS_PER_DAY !== 0;
    if (cellStyle === undefined && showsDate(columnStyle, hasTime)) {
      return null;
    }
    return this.id(cellStyle ?? columnStyle ?? NO_STYLE, hasTime ? DATE_TIME_FORMAT : DATE_FORMAT);
  }

  #register(record) {
    const key = JSON.stringify(record);
    let id = this.#ids.get(key);
    if (id === undefined) {
      id = this.#sink.addStyle(record);
      this.#ids.set(key, id);
    }
    return id;
  }
}

/** Whether a date shows as one in a column of this style. Without any style, the writer gives it a day format. */
function showsDate(columnStyle, hasTime) {
  if (columnStyle === undefined) {
    return !hasTime;
  }
  return Boolean(columnStyle.numberFormat);
}

/** Validates a CellStyle and translates it to the fields of xl_cell_style. */
export function toStyle(style) {
  if (typeof style !== "object" || style === null) {
    throw new TypeError("style must be an object.");
  }
  const given = fields(style, "style", PROPERTIES);
  const border = fields(given.border, "style.border", EDGES);
  return {
    numberFormat: toText(given.numberFormat, "numberFormat", 0, 255),
    fontName: toText(given.fontName, "fontName", 1, 31),
    fontFlags: toFontFlags(given),
    fontSize: toNumber(given.fontSize, "fontSize", 1, 409),
    fontColor: toColor(given.fontColor, "fontColor"),
    fillColor: toColor(given.fillColor, "fillColor"),
    horizontalAlignment: toIndex(given.horizontalAlignment, "horizontalAlignment", HORIZONTAL_ALIGNMENTS),
    verticalAlignment: toIndex(given.verticalAlignment, "verticalAlignment", VERTICAL_ALIGNMENTS),
    wrapText: Number(toFlag(given.wrapText, "wrapText")),
    indent: toInteger(given.indent, "indent", 0, 15),
    rotation: given.rotation === "stacked" ? STACKED_TEXT : toInteger(given.rotation, "rotation", -90, 90),
    left: toEdge(border.left, "border.left"),
    right: toEdge(border.right, "border.right"),
    top: toEdge(border.top, "border.top"),
    bottom: toEdge(border.bottom, "border.bottom"),
  };
}

function toFontFlags(style) {
  return Object.entries(FONT_FLAGS).reduce((flags, [name, flag]) => flags + (toFlag(style[name], name) ? flag : 0), 0);
}

function toEdge(edge, name) {
  const { style, color } = fields(edge, `style.${name}`, ["style", "color"]);
  return { style: toIndex(style, `${name}.style`, BORDER_STYLES), color: toColor(color, `${name}.color`) };
}

function toText(text, name, minLength, maxLength) {
  if (text === undefined) {
    return "";
  }
  if (typeof text !== "string" || text.length < minLength || text.length > maxLength) {
    throw invalid(name, `a string of ${minLength} to ${maxLength} characters`);
  }
  return text;
}

function toInteger(value, name, min, max) {
  if (value !== undefined && !Number.isInteger(value)) {
    throw invalid(name, `an integer from ${min} to ${max}`);
  }
  return toNumber(value, name, min, max);
}

function toNumber(value, name, min, max) {
  if (value === undefined) {
    return 0;
  }
  if (typeof value !== "number" || !(value >= min && value <= max)) {
    throw invalid(name, `a number from ${min} to ${max}`);
  }
  return value;
}

function toColor(color, name) {
  if (color === undefined) {
    return UNSET_COLOR;
  }
  if (typeof color !== "string" || !/^#[0-9a-f]{6}$/i.test(color)) {
    throw invalid(name, 'a color such as "#1F4E78"');
  }
  return Number.parseInt(color.slice(1), 16);
}

function toIndex(value, name, names) {
  if (value === undefined) {
    return 0;
  }
  const index = names.indexOf(value);
  if (index < 0) {
    throw invalid(name, `one of ${names.join(", ")}`);
  }
  return index;
}

function toFlag(value, name) {
  if (value !== undefined && typeof value !== "boolean") {
    throw invalid(name, "true or false");
  }
  return value === true;
}

function invalid(name, expected) {
  return new TypeError(`style.${name} must be ${expected}.`);
}
