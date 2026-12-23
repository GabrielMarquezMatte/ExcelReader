// Publishes src/ExcelReader.Wasm and copies the module into js/wasm.
import { execFileSync } from "node:child_process";
import { cpSync, mkdtempSync, readFileSync, readdirSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const NAME = "ExcelReader.Wasm";
const root = fileURLToPath(new URL("../../", import.meta.url));
const wasm = join(root, "js", "wasm");

const output = mkdtempSync(join(tmpdir(), "excelreader-wasm-"));
try {
  const project = join(root, "src", NAME, `${NAME}.csproj`);
  execFileSync("dotnet", ["publish", project, "-c", "Release", "-o", output], { stdio: "inherit" });
  rmSync(wasm, { recursive: true, force: true });
  cpSync(join(output, "browser"), wasm, { recursive: true });
} finally {
  rmSync(output, { recursive: true, force: true });
}
makeBundlerFriendly();

// The runtime fetches its files by names it reads from deployment.json, which a bundler cannot see and
// so leaves out. The worker starts from a module that names each file in a form bundlers do follow.
function makeBundlerFriendly() {
  const { artifacts } = JSON.parse(readFileSync(join(wasm, "deployment.json"), "utf8"));
  const files = artifacts.filter(({ role }) => role !== "worker-javascript").map(({ relativePath }) => relativePath);
  const entries = files.map((file) => `  ["${file}", new URL("./${neutralName(file)}", import.meta.url)],\n`);
  writeFileSync(
    join(wasm, "artifacts.mjs"),
    `const artifacts = new Map([\n${entries.join("")}]);
const { fetch } = globalThis;
globalThis.fetch = (resource, options) => {
  const name = String(resource.url ?? resource).split("/").pop();
  return fetch(artifacts.get(name) ?? resource, options);
};
`,
  );
  writeFileSync(join(wasm, "worker.mjs"), `import "./artifacts.mjs";\nimport "./${NAME}.worker.mjs";\n`);

  patch(/`\.\/ExcelReader\.Wasm\.worker\.mjs`/, "`./worker.mjs`");
  patch(/\bimport\((\w+)\)/, "import(/* webpackIgnore: true */ $1)");
}

function patch(pattern, replacement) {
  const scripts = readdirSync(wasm).filter((file) => file.endsWith(".mjs"));
  const matches = scripts.filter((file) => pattern.test(readFileSync(join(wasm, file), "utf8")));
  if (matches.length !== 1) {
    throw new Error(`Expected one script to match ${pattern}; found ${matches.length}. Did NetWasm change its output?`);
  }
  const path = join(wasm, matches[0]);
  writeFileSync(path, readFileSync(path, "utf8").replace(pattern, replacement));
}

// The runtime checks each file's hash, and development servers rewrite the scripts they serve.
function neutralName(file) {
  if (!file.endsWith(".mjs")) {
    return file;
  }
  renameSync(join(wasm, file), join(wasm, `${file}.txt`));
  return `${file}.txt`;
}
