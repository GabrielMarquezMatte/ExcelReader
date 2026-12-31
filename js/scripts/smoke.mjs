// Installs the staged packages as a user would, and uses them: npm run smoke -- <staged-dir>
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";

const USE = `
import assert from "node:assert/strict";
import { openWorkbook, writeWorkbook } from "@excelreader/excelreader";

const rows = [["Name", "When"], ["Zoë", new Date("2024-01-02T03:04:05Z")], [null, 1.5]];
const workbook = await openWorkbook(await writeWorkbook([{ rows }]));
const read = await workbook.rows();
await workbook.close();
assert.deepEqual(read, rows);
console.log("excelreader wrote and read", read);
`;

const [stagedDir] = process.argv.slice(2);
const npm = process.env.npm_execpath;
if (!stagedDir || !npm) {
  throw new Error("Usage: npm run smoke -- <staged-dir>");
}

const project = mkdtempSync(join(tmpdir(), "excelreader-smoke-"));
try {
  writeFileSync(join(project, "package.json"), '{ "private": true, "type": "module" }\n');
  const packages = ["excelreader", nativePackage()].map((directory) => pack(resolve(stagedDir, directory)));
  runNpm(["install", "--no-audit", "--no-fund", ...packages]);
  use();
} finally {
  rmSync(project, { recursive: true, force: true });
}

function pack(directory) {
  const [{ filename }] = JSON.parse(runNpm(["pack", directory, "--json"]));
  return join(project, filename);
}

/** Finds the staged package npm would pick on this machine. */
function nativePackage() {
  const { glibcVersionRuntime } = process.report.getReport().header;
  const libc = glibcVersionRuntime ? "glibc" : "musl";
  const directories = readdirSync(stagedDir).filter((directory) => directory.startsWith("native-"));
  const found = directories.find((directory) => {
    const manifest = JSON.parse(readFileSync(join(stagedDir, directory, "package.json"), "utf8"));
    // Only the Linux packages have a libc.
    const rightLibc = process.platform !== "linux" || manifest.libc?.includes(libc);
    return manifest.os.includes(process.platform) && manifest.cpu.includes(process.arch) && rightLibc;
  });
  assert.ok(found, `No staged native package for ${process.platform}-${process.arch}.`);
  return found;
}

// Runs in a process of its own, because Windows cannot delete a library that is still loaded.
function use() {
  const { EXCELREADER_NATIVE_LIB: _, ...env } = process.env;
  execFileSync(process.execPath, ["--input-type=module", "--eval", USE], { cwd: project, env, stdio: "inherit" });
}

function runNpm(args) {
  return execFileSync(process.execPath, [npm, ...args], {
    cwd: project,
    encoding: "utf8",
    stdio: ["ignore", "pipe", "inherit"],
  });
}
