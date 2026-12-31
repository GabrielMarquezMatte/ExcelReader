// Each measurement runs in a process of its own, one at a time.
import { spawnSync } from "node:child_process";
import { existsSync, readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { ROUNDS, makeRows, median, printTable, summarize } from "./data.js";
import { LIBRARIES, selected } from "./libraries/index.js";
import { read as readBack } from "./libraries/excelreader.js";

const MEGABYTE = 1_048_576;
const script = fileURLToPath(import.meta.url);

if (process.argv[2] === "--measure") {
  const [name, task, rounds] = process.argv.slice(3);
  console.log(JSON.stringify(await measure(name, task, Number(rounds))));
  process.exit(0);
}

const missing = ["xlsx", "xlsb", "xls"].filter((format) => !existsSync(fixture(format)));
if (missing.length > 0) {
  throw new Error("The workbooks to read are missing. Run fixtures.ps1 first.");
}
const expected = summarize(makeRows());
const rows = [];
for (const name of selected()) {
  const formats = LIBRARIES[name];
  const row = { Library: name };
  for (const format of ["xlsx", "xlsb", "xls"]) {
    row[`Read ${format}, ms`] = formats.includes(format) ? run(name, format, ROUNDS).time : "";
  }
  const written = run(name, "write", ROUNDS);
  row["Write xlsx, ms"] = written.time;
  row["Read xlsx, MB"] = run(name, "xlsx", 1).memory;
  row["Write xlsx, MB"] = run(name, "write", 1).memory;
  row["Written file, MB"] = written.size;
  rows.push(row);
}
printTable(rows);

function run(name, task, rounds) {
  const child = spawnSync(process.execPath, ["--expose-gc", script, "--measure", name, task, rounds], { encoding: "utf8" });
  if (child.status !== 0) {
    throw new Error(`${name} failed on ${task}: ${child.stderr}`);
  }
  const result = JSON.parse(child.stdout);
  if (result.summary !== expected) {
    throw new Error(`${name} changed the values on ${task}: ${result.summary}, expected ${expected}`);
  }
  return result;
}

async function measure(name, task, rounds) {
  const library = await import(`./libraries/${name}.js`);
  const writes = task === "write";
  const input = writes ? makeRows() : new Uint8Array(readFileSync(fixture(task)));
  const before = process.memoryUsage().rss;
  const times = [];
  let output;
  for (let round = 0; round < rounds; round++) {
    output = null;
    globalThis.gc();
    const start = performance.now();
    output = writes ? await library.write(input) : await library.read(input);
    times.push(performance.now() - start);
  }
  const peak = process.resourceUsage().maxRSS * 1024;
  return {
    time: Math.round(median(times)),
    memory: Math.round((peak - before) / MEGABYTE),
    size: writes ? (output.byteLength / MEGABYTE).toFixed(1) : undefined,
    summary: summarize(writes ? await readBack(new Uint8Array(output)) : output),
  };
}

function fixture(format) {
  return fileURLToPath(new URL(`./fixtures/bench.${format}`, import.meta.url));
}
