import assert from "node:assert/strict";
import { existsSync, mkdtempSync, rmSync, statSync } from "node:fs";
import http from "node:http";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { after, before, test } from "node:test";
import { fileURLToPath } from "node:url";
import { build } from "vite";
import * as api from "@excelreader/excelreader";
import { browsers, openBrowser, sendFile } from "./browsers.js";
import { ENCRYPTED, WORKBOOKS, read } from "./fixtures.js";
import { WRITE_FORMATS, sheetsFor } from "./samples.js";
import { password, scenarios } from "./scenarios.js";

const root = fileURLToPath(new URL("../../", import.meta.url));
const { openWorkbook, writeWorkbook } = api;
const PAGES = { "as modules": "/js/test/page/", "bundled by Vite": "/bundled/" };
const PAGE_TIMEOUT_MS = 120_000;
const MODULE_BUDGET_BYTES = 1_000_000;
const MODULE = join(root, "js", "wasm", "ExcelReader.Wasm.wasm");
const RUNS = browsers.flatMap((browser) => {
  return Object.entries(PAGES).map(([name, page]) => ({ name: `${browser.name}, ${name}`, browser, page }));
});
const results = {};
const requests = {};
let bundle;

before(async () => {
  if (RUNS.length === 0) {
    return;
  }
  bundle = mkdtempSync(join(tmpdir(), "excelreader-bundle-"));
  after(() => rmSync(bundle, { recursive: true, force: true }));
  await build({
    root: join(root, "js", "test", "page"),
    base: "./",
    logLevel: "warn",
    build: { outDir: bundle, emptyOutDir: true, target: "esnext" },
  });
  const cases = [...WORKBOOKS, { path: ENCRYPTED }, { path: "LICENSE" }];
  // Settled, so that no browser is still loading the bundle when a failure removes it.
  const outcomes = await Promise.allSettled(
    browsers.map(async (browser) => {
      // One after the other: of two Firefoxes that start together, one may never load its page.
      for (const run of RUNS.filter((candidate) => candidate.browser === browser)) {
        results[run.name] = await runInBrowser(run, cases);
      }
    }),
  );
  const failure = outcomes.find(({ status }) => status === "rejected");
  if (failure) {
    throw failure.reason;
  }
}, { timeout: 300_000 });

for (const name of ["Chrome", "Firefox"]) {
  const found = browsers.some((browser) => browser.name === name);
  test(`${name} is installed`, { skip: found ? false : `Set ${name.toUpperCase()}_PATH.` }, () => {});
}

for (const { name } of RUNS) {
  for (const { path, format } of WORKBOOKS) {
    test(`${name} reads ${path} as Node does`, async () => {
      const expected = await readAll(read(path), format);
      assert.deepEqual(results[name][path], JSON.parse(JSON.stringify(expected)));
    });
  }

  for (const format of WRITE_FORMATS) {
    test(`${name} writes ${format} as Node does`, async () => {
      const written = await readAll(Uint8Array.from(results[name].written[format]), format);
      assert.deepEqual(written, await readAll(await writeWorkbook(sheetsFor(format), { format }), format));
    });
  }

  for (const [scenario, run] of Object.entries({ ...scenarios, password })) {
    test(`${name} runs ${scenario} as Node does`, async () => {
      const expected = await run(api, async (path) => new Uint8Array(read(path)));
      assert.deepEqual(results[name].scenarios[scenario], JSON.parse(JSON.stringify(expected)));
    });
  }

  test(`${name}, a page that uses no password never requests the password module`, () => {
    const modules = (urls) => new Set(urls.filter((url) => url.endsWith(".wasm")));
    const before = requests[name].slice(0, requests[name].indexOf("/password"));
    assert.equal(modules(before).size, 2, "the reader and the writer");
    assert.equal(modules(requests[name]).size, 3);
  });

  test(`${name} reports failures by code`, () => {
    assert.equal(results[name][ENCRYPTED].code, "PASSWORD_REQUIRED");
    assert.equal(results[name].LICENSE.code, "READ_FAILED");
    assert.equal(results[name].writeError.code, "WRITE_FAILED");
    assert.equal(results[name].pathError.name, "TypeError");
  });
}

const unbuilt = existsSync(MODULE) ? false : "The WebAssembly module was not built.";
test("the module readers download stays within its budget", { skip: unbuilt }, () => {
  const { size } = statSync(MODULE);
  assert.ok(size < MODULE_BUDGET_BYTES, `${size} bytes`);
});

async function readAll(bytes, format) {
  const workbook = await openWorkbook(bytes, { format });
  const rows = [];
  for (const sheet of workbook.sheets.keys()) {
    rows.push(await workbook.rows(sheet));
  }
  await workbook.close();
  return { sheets: workbook.sheets, rows };
}

async function runInBrowser({ name, browser, page }, cases) {
  let post;
  let fail;
  const posted = new Promise((resolve, reject) => {
    post = resolve;
    fail = reject;
  });
  requests[name] = [];
  const server = http.createServer((request, response) => {
    requests[name].push(request.url);
    respond(request, response, cases, post);
  });
  await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
  const close = openBrowser(browser, `http://127.0.0.1:${server.address().port}${page}`, fail);
  const timer = setTimeout(() => fail(new Error(`${name}: the page did not finish.`)), PAGE_TIMEOUT_MS);
  try {
    return await posted;
  } finally {
    clearTimeout(timer);
    await close();
    server.closeAllConnections();
    server.close();
  }
}

async function respond(request, response, cases, resolve) {
  if (request.url === "/cases") {
    response.end(JSON.stringify(cases));
    return;
  }
  if (request.url === "/password") {
    response.end();
    return;
  }
  if (request.url === "/results") {
    const chunks = await request.toArray();
    response.end();
    resolve(JSON.parse(Buffer.concat(chunks).toString("utf8")));
    return;
  }
  const [directory, url] = request.url.startsWith("/bundled/") ? [bundle, request.url.slice(8)] : [root, request.url];
  sendFile(response, directory, url);
}
