# ExcelReader

A .NET library that reads and writes XLSX, XLSB, XLS and CSV, and the bindings built on it. `src/ExcelReader.Core` holds every format. `src/ExcelReader.Native` exposes it as a C ABI (NativeAOT), which the Python, C++, Rust, .NET Framework and Node.js packages call. `src/ExcelReader.Wasm` compiles the same Core to WebAssembly for the browser half of the JavaScript package in `js/`. `src/ExcelReader.Arrow` and `src/ExcelReader.Cli` are a .NET package and a command-line tool over Core.

## Before writing code

- **[STYLEGUIDE.md](STYLEGUIDE.md)** applies to all code. Read it before the first change. The rules most often missed: no `else`, no nested or complex ternary, block bodies only, methods of at most 70 lines, and comments only for a constraint the code cannot show.
- **[ARCHITECTURE.md](ARCHITECTURE.md)** explains the format families, the parallel engines and the `Row`/`Cell` lifetime.
- **[CONTRIBUTING.md](CONTRIBUTING.md)** has the build, public API, test and commit rules, and **[docs/guide/versioning.md](docs/guide/versioning.md)** what a minor version may change.
- If one of these rules blocks a clearly better solution, ask.

## Rules the code does not show

- **Stability first.** Avoid breaking changes in the .NET API, the C ABI and the bindings. An unavoidable one is raised with the owner before it is written.
- **Everything read from a file is untrusted.** Bound every length, offset and count before it drives an allocation (STYLEGUIDE.md, "Untrusted Input").
- **Performance claims are measured**, on the same machine and with the same work on both sides. Numbers go in `docs/performance`, a package README or the pull request, never in a code comment.

### Core: readers and writers (`src/ExcelReader.Core`)

- Targets `net10.0` only.
- **The four formats move together.** A feature lands in XLSX, XLSB, XLS and CSV, or its absence in one is a decision that the documentation states. The same goes for the sync and async twins, which `SyncAsyncParityTests` compares.
- **A round trip proves nothing about Excel.** Our reader accepts files that Excel refuses, repairs or silently truncates. A change to what a writer emits is checked by opening the file in Excel itself and reading the values back, for each format it touches.
- **Hardcoded binary records are unverified until compared with a file Excel wrote.** `RealExcel.xlsx` and `RealExcel.xlsb` at the root are such files. An XLSB record id means different things in different parts of the file.
- **`[SkipLocalsInit]` leaves `stackalloc` uninitialized.** Fill every byte that reaches the output.
- A `Row` or `Cell` is valid for one step of the enumerator. Copy what must outlive it.

### Native: the C ABI (`src/ExcelReader.Native`)

- **It only grows.** A struct gains fields at its end and keeps accepting the old `struct_size`; new functions go beside the old ones. Neither changes `XL_ABI_VERSION`, which the bindings compare for equality.
- **A new export touches:** `Exports.*.cs`, `include/excelreader.h`, and both copies of `excelreader.def` (`src/ExcelReader.Native/include` and `rust/excelreader`), which stay identical. Then come the bindings and `src/ExcelReader.Native/README.md`.
- **It is published from `net11.0`.** The `net10.0` target exists for the tests and benchmarks that reference it.
- **Renames cost performance.** `pgo/excelreader.mibc` matches methods by name, so renaming a hot type or method, in Core too, drops its profile until the file is regenerated. A publish ignores a changed `.mibc` until `obj/Release/net11.0/<rid>/native` is deleted.
- x64 builds need AVX2 (`x86-64-v3`).
- **macOS failures in the native bindings workflow** can come from a known NativeAOT bug in .NET. Compare with an earlier run before debugging one.

### Bindings: Python, C++, Rust and .NET Framework

- **The header is the contract.** Each binding mirrors it by hand: `python/src/excelreader/_native.py`, `src/ExcelReader.Native/include/excelreader.hpp` (C++), `rust/excelreader/src/ffi.rs`, `src/ExcelReader.NetFramework/Interop/NativeMethods.cs` and `js/src/native.js`. A change to a struct is made in all of them.
- **They wrap, they do not reimplement.** Parsing, limits and format rules stay in Core.
- **Check which library a test loaded.** Rust and C++ keep the import library and the DLL they first saw. After changing `excelreader.def` or the library, run `cargo clean -p excelreader` and delete `rust/target/tests/trybuild`, or delete the generated `.lib` in the CMake build directory.

### JavaScript package (`js/`)

- **One API, two engines.** The browser uses the WebAssembly module and Node.js the native library. A feature lands in both, with the same results and the same error codes. The exceptions are the ones that need a file system.
- `src/ExcelReader.Wasm` targets `net11.0-netwasm`.
- **`js/index.d.ts` is the contract.** Change it first, then both engines.
- **Options are checked in JavaScript** (`js/src/options.js`), before either engine sees them, so that both refuse the same things. Unknown names are refused too. Error messages never repeat a password.
- **Values cross in shared layouts.** Rows come back in the format of `RowBlob.cs`, and `js/src/operations.js` and `WorkbookOperations.cs` change together.
- **The reader's download is a budget.** Code that only some pages need stays out of the main module. A lazy module does not isolate code that the normal read path can reach, so decryption is a second build, `js/wasm-password`, which a page requests only when it uses a password.
- **NetWasm is pinned.** `js/scripts/build-wasm.mjs` patches its output so that bundlers find the files, so upgrading it means running the browser tests with Vite.
- **Node.js never falls back to WebAssembly.** A missing native library is an error that says so.

### Source generator (`src/ExcelReader.Generator`)

- **Roslyn stays at the version in the project file.** A newer one makes the generator fail to load in older compilers, docfx included. Decline automatic updates of it.
- It targets `netstandard2.0`, so newer runtime APIs are not available.

### Benchmarks and documentation

- A new benchmark class belongs to a group in `tests/ExcelReader.Benchmarks/benchmark-groups.json`; CI fails without one.
- C# examples in `docs/guide` come from regions in `docs/snippets`. Edit the region, then run the sync script.

## Build and test

| What | Command | Notes |
| --- | --- | --- |
| Solution | `dotnet build ExcelReader.slnx -c Release` | Warnings are errors |
| Core and Native | `dotnet test --project tests/ExcelReader.Tests/ExcelReader.Tests.csproj -c Release` | Microsoft.Testing.Platform |
| Guide snippets | `python docs/snippets/sync.py` | After editing `docs/snippets` |
| Native library | `python python/scripts/build_native.py` | Writes to `python/src/excelreader/_lib` |
| Python | `pytest python/tests` | After building the native library and `pip install -e "python[dev]"` |
| C++ | `cmake -S cpp -B build/cpp -DEXCELREADER_BUILD_TESTS=ON`, build, then `ctest --test-dir build/cpp -C Release` | `EXCELREADER_NATIVE_LIB` names the library file when configuring |
| Rust | `cargo test --workspace --all-features` in `rust/` | `EXCELREADER_NATIVE_LIB_DIR` names its directory |
| .NET Framework | `dotnet test --project tests/ExcelReader.NetFramework.Tests/ExcelReader.NetFramework.Tests.csproj -c Release` | Windows only |
| WebAssembly module | `npm run build:wasm` in `js/` | Writes to `js/wasm` and `js/wasm-password`; needs the .NET 11 SDK |
| JavaScript package | `npm test` in `js/` | Needs `EXCELREADER_NATIVE_LIB`, the WebAssembly modules, Chrome and Firefox; skips a browser that is missing |
| JavaScript types | `npm run test:types` in `js/` | After changing `index.d.ts` |
| JavaScript benchmark | `npm run bench:node`, `npm run bench:browser` in `js/bench` | See `js/README.md` |

After a change to the .NET code, build it and leave the full .NET suite to the owner unless asked to run it. Report what ran and what did not.

## Git

- Development happens on `develop`; `master` receives it by pull request.
- Conventional Commits with a scope: `feat(js): ...`, `fix(writer): ...`.
- Never add a `Co-Authored-By` trailer.
- Commit, push or open a pull request only when asked, and stage by explicit path.

## Plans

A design and a plan are for large features: a new package, a new format, a new family of API. A small change goes straight to code, with its tests.

- **Where:** designs in `docs/superpowers/specs/`, plans in `docs/superpowers/plans/`. Both are working notes and are never committed.
- **One plan at a time.** When it ends, its file is deleted, and the rules that still hold move here or to STYLEGUIDE.md. The design stays.
- **Before running a plan,** the owner reviews it and chooses how to run it: natively in the session, or by subagents. Recommend one, and say why.
- **Work on `develop`,** without worktrees.

In both forms:

1. Each task ends with its tests passing and one commit.
2. A decision the plan did not make is recorded as `Ruling: <decision>. <why>. <cost if wrong>`.
3. **Performance.** If the plan touched reading, writing or the size of the browser download, run the benchmark again. A regression becomes a task before the plan ends.
4. **Simplification.** Run `/ponytail:ponytail-review` over the whole diff. Apply the cuts worth making and record why the others were not.
5. **Security.** If the plan touched a parser, encryption, a file path or a publishing workflow, run `/security-review` over the whole diff.
6. A fresh reviewer on the most capable model reads the whole diff last.
7. The final report gives what was delivered with measured numbers, the known limits, every ruling, the findings left aside and the next steps.

By subagents, also:

- Every subagent loads `caveman:caveman` and `ponytail:ponytail`, creates no subagents and does not push.
- The model follows the difficulty: a cheap one to transcribe finished code, a mid-tier one for work across files, the most capable for parsers, encryption and the last review.
- The progress ledger is `.superpowers/sdd/<plan>/progress.md`, outside git. After a compaction, trust it and `git log`, not memory.
- A task gets at most five rounds of correction. What is left is decided and recorded.
