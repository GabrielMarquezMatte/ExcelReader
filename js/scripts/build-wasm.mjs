// Publishes src/ExcelReader.Wasm twice: into js/wasm, and with encryption into js/wasm-password.
import { spawn } from "node:child_process";
import { cpSync, mkdtempSync, readFileSync, readdirSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const NAME = "ExcelReader.Wasm";
const root = fileURLToPath(new URL("../../", import.meta.url));
const project = join(root, "src", NAME, `${NAME}.csproj`);

// The two share these outputs, so they are built before the publishes run side by side.
await dotnet(["build", project, "-c", "Release", "-t:ResolveProjectReferences"]);
await Promise.all([publish("wasm", "false"), publish("wasm-password", "true")]);

async function publish(directory, password) {
  const wasm = join(root, "js", directory);
  const output = mkdtempSync(join(tmpdir(), "excelreader-wasm-"));
  try {
    // As an environment variable the property does not reach ExcelReader.Core, which would build again.
    await dotnet(["publish", project, "-c", "Release", "-o", output, "--no-restore", "-p:BuildProjectReferences=false"], {
      ExcelReaderPassword: password,
    });
    rmSync(wasm, { recursive: true, force: true });
    cpSync(join(output, "browser"), wasm, { recursive: true });
  } finally {
    rmSync(output, { recursive: true, force: true });
  }
  makeBundlerFriendly(wasm);
}

function dotnet(args, env = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn("dotnet", args, { stdio: "inherit", env: { ...process.env, ...env } });
    child.once("error", reject);
    child.once("exit", (code) => {
      if (code === 0) {
        resolve();
        return;
      }
      reject(new Error(`dotnet ${args[0]} exited with code ${code}.`));
    });
  });
}

// The runtime fetches its files by names it reads from deployment.json, which a bundler cannot see and
// so leaves out. The worker starts from a module that names each file in a form bundlers do follow.
function makeBundlerFriendly(wasm) {
  const { artifacts } = JSON.parse(readFileSync(join(wasm, "deployment.json"), "utf8"));
  const files = artifacts.filter(({ role }) => role !== "worker-javascript").map(({ relativePath }) => relativePath);
  const entries = files.map((file) => `  ["${file}", new URL("./${neutralName(wasm, file)}", import.meta.url)],\n`);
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

  patch(wasm, /`\.\/ExcelReader\.Wasm\.worker\.mjs`/, "`./worker.mjs`");
  patch(wasm, /\bimport\((\w+)\)/, "import(/* webpackIgnore: true */ $1)");
}

function patch(wasm, pattern, replacement) {
  const scripts = readdirSync(wasm).filter((file) => file.endsWith(".mjs"));
  const matches = scripts.filter((file) => pattern.test(readFileSync(join(wasm, file), "utf8")));
  if (matches.length !== 1) {
    throw new Error(`Expected one script to match ${pattern}; found ${matches.length}. Did NetWasm change its output?`);
  }
  const path = join(wasm, matches[0]);
  writeFileSync(path, readFileSync(path, "utf8").replace(pattern, replacement));
}

// The runtime checks each file's hash, and development servers rewrite the scripts they serve.
function neutralName(wasm, file) {
  if (!file.endsWith(".mjs")) {
    return file;
  }
  renameSync(join(wasm, file), join(wasm, `${file}.txt`));
  return `${file}.txt`;
}
