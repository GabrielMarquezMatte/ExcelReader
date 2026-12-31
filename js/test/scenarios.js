/**
 * What the package does the same way in every engine. Node.js and the browser page run each scenario,
 * and the tests compare the results, which travel as JSON.
 */
export const scenarios = {
  async sheetsAndTables({ openWorkbook }, load) {
    const hidden = await openWorkbook(await load("js/test/hidden-sheets.xlsx"));
    const workbook = await openWorkbook(await load("tests/ExcelReader.Tests/data/tables/tables.xlsx"));
    const table = (name) => workbook.tables.find((candidate) => candidate.name === name);
    const result = {
      sheets: hidden.sheets,
      deep: await hidden.rows(hidden.sheets[2]),
      sales: table("Sales"),
      rows: await workbook.rows(table("Sales")),
      records: await workbook.records(table("Sales")),
      noHeader: await workbook.records(table("NoHeader")),
    };
    await hidden.close();
    await workbook.close();
    return result;
  },

  async csvDialect({ openWorkbook }) {
    const windows1252 = Uint8Array.from("Jos\xe9;S\xe3o Paulo\r\nAna;\"a;b\"", (character) => character.charCodeAt(0));
    const utf8 = new TextEncoder().encode('José;São Paulo\r\nAna;"a;b"');
    return {
      windows1252: await firstSheet(openWorkbook, windows1252, {
        format: "csv",
        csv: { delimiter: ";", encoding: "windows-1252" },
      }),
      detected: await firstSheet(openWorkbook, utf8, { format: "csv", csv: { delimiter: "auto" } }),
      quote: await firstSheet(openWorkbook, new TextEncoder().encode("'a,b',c"), { format: "csv", csv: { quote: "'" } }),
    };
  },

  async csvWritten({ writeWorkbook }) {
    const write = async (csv) => [...(await writeWorkbook([{ rows: [["é", "a;b", "c'd"]] }], { format: "csv", csv }))];
    return { dialect: await write({ delimiter: ";", bom: true }), quote: await write({ quote: "'" }) };
  },

  async styledWorkbook({ openWorkbook, writeWorkbook }) {
    const results = {};
    for (const format of ["xlsx", "xlsb", "xls"]) {
      results[format] = await firstSheet(openWorkbook, await writeWorkbook([STYLED_SHEET], { format }), { format });
    }
    return results;
  },

  async writtenObjects({ openWorkbook, writeWorkbook }) {
    const objects = function* () {
      yield { a: 1, b: "x" };
      yield { b: "y" };
    };
    return {
      derived: await firstSheet(openWorkbook, await writeWorkbook([{ rows: objects() }])),
      chosen: await firstSheet(openWorkbook, await writeWorkbook([{ columns: [{ key: "b" }], rows: objects() }])),
    };
  },

  async batches({ openWorkbook }, load) {
    const workbook = await openWorkbook(await load("RealExcel.xlsx"));
    const batches = await collect(workbook.batches(0, { rows: 40 }));
    const whole = await workbook.rows();
    const pending = workbook.rows().catch(({ code }) => code);
    await workbook.close();

    const tables = await openWorkbook(await load("tests/ExcelReader.Tests/data/tables/tables.xlsx"));
    const sources = [tables.sheets[0], tables.sheets[1], tables.tables[0]];
    const [first, second, table] = await Promise.all(sources.map((source) => collect(tables.batches(source, { rows: 1 }))));
    const result = {
      lengths: batches.map((batch) => batch.length),
      sameRows: same(batches.flat(), whole),
      sameSheets: same(first.flat(), await tables.rows(0)) && same(second.flat(), await tables.rows(1)),
      table: table.flat(),
      emptyCsv: await firstBatches(openWorkbook, new Uint8Array(), { format: "csv" }),
      closedWhileReading: ["CLOSED", "array"].includes(Array.isArray(await pending) ? "array" : await pending),
    };
    await tables.close();
    return result;
  },

  async limits({ openWorkbook }, load) {
    const bytes = await load("RealExcel.xlsx");
    const longField = new TextEncoder().encode(`"${"x".repeat(300_000)}"""`);
    const codes = {
      maxCellBytes: await firstSheet(openWorkbook, longField, { format: "csv", limits: { maxCellBytes: 1000 } }).catch(
        ({ code }) => code,
      ),
    };
    for (const [name, value] of Object.entries({
      maxZipEntries: 1,
      maxTotalDecompressedBytes: 100,
      maxSharedStringBytes: 1,
    })) {
      codes[name] = await firstSheet(openWorkbook, bytes, { limits: { [name]: value } }).catch(({ code }) => code);
    }
    // Seven cells, which become twelve keys.
    const csv = new TextEncoder().encode("a,b,c\n1\n2\n3\n4");
    const wide = await openWorkbook(csv, { format: "csv", limits: { maxCells: 7 } });
    const long = await openWorkbook(csv, { format: "csv", limits: { maxCells: 6 } });
    codes.maxCells = {
      rows: (await wide.rows()).length,
      records: await wide.records().catch(({ code }) => code),
      tooManyRows: await long.rows().catch(({ code }) => code),
      batches: (await collect(long.batches(0, { rows: 2 }))).map((batch) => batch.length),
      tooLongBatch: await collect(long.batches()).catch(({ code }) => code),
    };
    await wide.close();
    await long.close();
    const damaged = withWrongChecksums(bytes);
    codes.checksums = await firstSheet(openWorkbook, damaged).catch(({ code }) => code);
    codes.unchecked = (await firstSheet(openWorkbook, damaged, { verifyZipChecksums: false })).length;
    return codes;
  },
};

async function collect(iterable) {
  const items = [];
  for await (const item of iterable) {
    items.push(item);
  }
  return items;
}

async function firstBatches(openWorkbook, bytes, options) {
  const workbook = await openWorkbook(bytes, options);
  const batches = await collect(workbook.batches());
  await workbook.close();
  return batches;
}

function same(left, right) {
  return left.length > 0 && JSON.stringify(left) === JSON.stringify(right);
}

/**
 * Kept apart from the others because it downloads the password module, which a page that opens no
 * protected file must not.
 */
export async function password({ openWorkbook, writeWorkbook }, load) {
  const directory = "tests/ExcelReader.Tests/data/encrypted";
  const agile = `${directory}/agile-aes256-sha512`;
  const standard = `${directory}/standard-aes128-sha1`;
  const matches = async (path, extension, secret) => {
    const plain = await firstSheet(openWorkbook, await load(`${path}.plain.${extension}`));
    return same(await firstSheet(openWorkbook, await load(`${path}.${extension}`), { password: secret }), plain);
  };
  const codeOf = (promise) => promise.then(() => "opened", ({ code }) => code);
  const bytes = await load(`${agile}.xlsx`);
  const result = {
    agileXlsx: await matches(agile, "xlsx", "hunter2"),
    agileXlsb: await matches(agile, "xlsb", "hunter2"),
    standardXlsx: await matches(standard, "xlsx", "VelvetSweatshop"),
    wrong: await codeOf(openWorkbook(bytes, { password: "hunter3" })),
    missing: await codeOf(openWorkbook(bytes)),
    unneeded: (await firstSheet(openWorkbook, await load("RealExcel.xlsx"), { password: "x" })).length,
    broken: await codeOf(openWorkbook(bytes.slice(0, 5000), { password: "hunter2" })),
    limited: await codeOf(
      firstSheet(openWorkbook, bytes, { password: "hunter2", limits: { maxTotalDecompressedBytes: 100 } }),
    ),
    written: {},
  };
  for (const format of ["xlsx", "xlsb"]) {
    const written = await writeWorkbook([STYLED_SHEET], { format, password: "çé😀" });
    result.written[format] = {
      rows: await firstSheet(openWorkbook, written, { password: "çé😀" }),
      missing: await codeOf(openWorkbook(written)),
    };
  }
  return result;
}

/** One of everything a sheet can carry besides values. */
export const STYLED_SHEET = {
  name: "Styled",
  columns: [
    { header: "Product", width: 20 },
    { header: "Price", width: 12, style: { numberFormat: "#,##0.00" } },
    { header: "When", width: 20, style: { bold: true } },
  ],
  headerStyle: { bold: true, fillColor: "#1F4E78", fontColor: "#FFFFFF", border: { bottom: { style: "thin" } } },
  rows: [
    ["Pen", 2.5, new Date("2024-01-02T03:04:05Z")],
    ["Notebook", { value: 1234.5, style: { italic: true, fontSize: 14, fontName: "Arial" } }, new Date("2024-01-02T00:00:00Z")],
  ],
};

async function firstSheet(openWorkbook, bytes, options) {
  const workbook = await openWorkbook(bytes, options);
  try {
    return await workbook.rows();
  } finally {
    await workbook.close();
  }
}

/** Changes the CRC-32 of every entry in the ZIP central directory. */
function withWrongChecksums(bytes) {
  const damaged = bytes.slice();
  const view = new DataView(damaged.buffer);
  for (let i = 0; i < damaged.length - 20; i++) {
    if (view.getUint32(i, true) === 0x02014b50) {
      damaged[i + 16] ^= 1;
    }
  }
  return damaged;
}
