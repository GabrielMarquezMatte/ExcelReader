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
    const damaged = withWrongChecksums(bytes);
    codes.checksums = await firstSheet(openWorkbook, damaged).catch(({ code }) => code);
    codes.unchecked = (await firstSheet(openWorkbook, damaged, { verifyZipChecksums: false })).length;
    return codes;
  },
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
