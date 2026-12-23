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
};
