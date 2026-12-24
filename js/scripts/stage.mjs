// Lays out the publishable npm packages: node scripts/stage.mjs <version> <native-dir> <output-dir>
// <native-dir> holds the release assets, named excelreader-native-<platform>.<ext>.
import { cpSync, existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const NATIVE = [
  { asset: "win-x64.dll", os: "win32", cpu: "x64" },
  { asset: "osx-x64.dylib", os: "darwin", cpu: "x64" },
  { asset: "osx-arm64.dylib", os: "darwin", cpu: "arm64" },
  { asset: "linux-x64.so", os: "linux", cpu: "x64", libc: "glibc", suffix: "-gnu" },
  { asset: "linux-arm64.so", os: "linux", cpu: "arm64", libc: "glibc", suffix: "-gnu" },
  { asset: "linux-musl-x64.so", os: "linux", cpu: "x64", libc: "musl", suffix: "-musl" },
  { asset: "linux-musl-arm64.so", os: "linux", cpu: "arm64", libc: "musl", suffix: "-musl" },
];

const [version, nativeDir, outputDir] = process.argv.slice(2);
if (!version || !nativeDir || !outputDir) {
  throw new Error("Usage: node scripts/stage.mjs <version> <native-dir> <output-dir>");
}
if (existsSync(outputDir)) {
  throw new Error(`${outputDir} already exists.`);
}

const js = fileURLToPath(new URL("../", import.meta.url));
const { private: _, scripts, devDependencies, ...manifest } = JSON.parse(readFileSync(join(js, "package.json"), "utf8"));
manifest.version = version;
manifest.optionalDependencies = {};
for (const target of NATIVE) {
  manifest.optionalDependencies[stageNative(target)] = version;
}
stagePackage("excelreader", manifest);
for (const entry of ["README.md", "index.d.ts", "node.d.ts", "src", "wasm", "wasm-password"]) {
  cpSync(join(js, entry), join(outputDir, "excelreader", entry), { recursive: true });
}

function stageNative({ asset, os, cpu, libc, suffix = "" }) {
  const directory = `native-${os}-${cpu}${suffix}`;
  const name = `@excelreader/${directory}`;
  const file = `ExcelReader.Native.${asset.split(".").pop()}`;
  stagePackage(directory, {
    name,
    version,
    description: `The ${os} ${cpu}${suffix} native library of excelreader.`,
    license: manifest.license,
    repository: manifest.repository,
    os: [os],
    cpu: [cpu],
    ...(libc && { libc: [libc] }),
    files: [file, "THIRD-PARTY-NOTICES.md"],
  });
  cpSync(join(nativeDir, `excelreader-native-${asset}`), join(outputDir, directory, file));
  return name;
}

function stagePackage(directory, packageManifest) {
  const target = join(outputDir, directory);
  mkdirSync(target, { recursive: true });
  writeFileSync(join(target, "package.json"), `${JSON.stringify(packageManifest, null, 2)}\n`);
  for (const file of ["LICENSE", "THIRD-PARTY-NOTICES.md"]) {
    cpSync(join(js, "..", file), join(target, file));
  }
}
