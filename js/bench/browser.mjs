// Bundles each library with Vite, then times it in a Chrome of its own, one at a time.
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import http from "node:http";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { brotliCompressSync } from "node:zlib";
import { build } from "vite";
import { browsers, openBrowser, sendFile } from "../test/browsers.js";
import { makeRows, printTable, summarize } from "./data.js";
import { selected } from "./libraries/index.js";
import { read as readBack } from "./libraries/excelreader.js";

const chrome = browsers.find(({ name }) => name === "Chrome");
if (!chrome) {
  throw new Error("Chrome was not found; set CHROME_PATH.");
}
const bench = fileURLToPath(new URL("./", import.meta.url));
const expected = summarize(makeRows());
const rows = [];
for (const name of selected()) {
  rows.push(await measure(name));
}
printTable(rows);

async function measure(name) {
  const bundle = mkdtempSync(join(tmpdir(), "excelreader-bench-"));
  try {
    await build({
      root: join(bench, "page"),
      base: "./",
      logLevel: "error",
      resolve: { alias: { library: join(bench, "libraries", `${name}.js`) } },
      build: { outDir: bundle, emptyOutDir: true, target: "esnext" },
    });
    const { results, downloaded } = await runPage(bundle);
    if (results.error) {
      throw new Error(`${name} failed: ${results.error}`);
    }
    const written = summarize(await readBack(Uint8Array.from(results.write.bytes)));
    if (results.read.summary !== expected || written !== expected) {
      throw new Error(`${name} changed the values.`);
    }
    return {
      Library: name,
      "Read xlsx, ms": results.read.time,
      "Write xlsx, ms": results.write.time,
      "Longest freeze reading, ms": results.read.freeze,
      "Longest freeze writing, ms": results.write.freeze,
      "Download, KB (Brotli)": Math.round(downloaded / 1024),
    };
  } finally {
    rmSync(bundle, { recursive: true, force: true });
  }
}

async function runPage(bundle) {
  const downloads = new Set();
  let post;
  let fail;
  const posted = new Promise((resolve, reject) => {
    post = resolve;
    fail = reject;
  });
  const server = http.createServer(async (request, response) => {
    if (request.url === "/results") {
      const chunks = await request.toArray();
      response.end();
      post(JSON.parse(Buffer.concat(chunks).toString("utf8")));
      return;
    }
    if (request.url === "/bench.xlsx") {
      sendFile(response, join(bench, "fixtures"), request.url);
      return;
    }
    const path = sendFile(response, bundle, request.url);
    if (path) {
      downloads.add(path);
    }
  });
  await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
  const close = openBrowser(chrome, `http://127.0.0.1:${server.address().port}/`, fail);
  try {
    const results = await posted;
    return { results, downloaded: compressedSize(downloads) };
  } finally {
    await close();
    server.closeAllConnections();
    server.close();
  }
}

/** Runs after the page is done: compressing while it downloads would delay its next request. */
function compressedSize(paths) {
  let total = 0;
  for (const path of paths) {
    total += brotliCompressSync(readFileSync(path)).length;
  }
  return total;
}
