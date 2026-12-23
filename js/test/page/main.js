import { openWorkbook, writeWorkbook } from "../../src/browser.js";
import { WRITE_FORMATS, sheetsFor } from "../samples.js";

const results = { written: {} };
for (const { path, format } of await (await fetch("/cases")).json()) {
  results[path] = await read(path, format);
}
for (const format of WRITE_FORMATS) {
  results.written[format] = Array.from(await writeWorkbook(sheetsFor(format), { format }));
}
results.writeError = await writeWorkbook([{ rows: [[Infinity]] }]).catch(({ name, code, message }) => ({ name, code, message }));
await fetch("/results", { method: "POST", body: JSON.stringify(results) });

async function read(path, format) {
  try {
    const response = await fetch(`/${path}`);
    const workbook = await openWorkbook(await response.arrayBuffer(), { format });
    const rows = [];
    for (const sheet of workbook.sheets.keys()) {
      rows.push(await workbook.rows(sheet));
    }
    await workbook.close();
    return { sheets: workbook.sheets, rows };
  } catch (error) {
    return { name: error.name, code: error.code, message: error.message };
  }
}
