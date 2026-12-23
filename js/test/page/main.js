import * as api from "../../src/browser.js";
import { WRITE_FORMATS, sheetsFor } from "../samples.js";
import { password, scenarios } from "../scenarios.js";

const { openWorkbook, writeWorkbook } = api;

const results = { written: {}, scenarios: {} };
for (const { path, format } of await (await fetch("/cases")).json()) {
  results[path] = await read(path, format);
}
for (const format of WRITE_FORMATS) {
  results.written[format] = Array.from(await writeWorkbook(sheetsFor(format), { format }));
}
results.writeError = await writeWorkbook([{ rows: [[Infinity]] }]).catch(describe);
results.pathError = await openWorkbook("RealExcel.xlsx").catch(describe);
for (const [name, run] of Object.entries(scenarios)) {
  results.scenarios[name] = await run(api, load).catch(describe);
}
await fetch("/password"); // What the page requests from here on, it requests because of a password.
results.scenarios.password = await password(api, load).catch(describe);
await fetch("/results", { method: "POST", body: JSON.stringify(results) });

async function read(path, format) {
  try {
    const workbook = await openWorkbook(await load(path), { format });
    const rows = [];
    for (const sheet of workbook.sheets.keys()) {
      rows.push(await workbook.rows(sheet));
    }
    await workbook.close();
    return { sheets: workbook.sheets, rows };
  } catch (error) {
    return describe(error);
  }
}

async function load(path) {
  const response = await fetch(`/${path}`);
  return new Uint8Array(await response.arrayBuffer());
}

function describe({ name, code, message }) {
  return { name, code, message };
}
