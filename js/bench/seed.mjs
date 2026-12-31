import { writeFileSync } from "node:fs";
import { makeRows } from "./data.js";
import { write } from "./libraries/excelreader.js";

writeFileSync(process.argv[2], await write(makeRows()));
