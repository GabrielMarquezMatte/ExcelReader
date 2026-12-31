import * as library from "library";
import { ROUNDS, makeRows, median, summarize } from "../data.js";

const TICK = 10;
const results = {};
try {
  const response = await fetch("/bench.xlsx");
  const bytes = new Uint8Array(await response.arrayBuffer());
  const read = await measure(() => library.read(bytes.slice()));
  results.read = { ...read.timing, summary: summarize(read.output) };
  const rows = makeRows();
  const written = await measure(() => library.write(rows));
  results.write = { ...written.timing, bytes: Array.from(new Uint8Array(written.output)) };
} catch (error) {
  results.error = String(error.stack ?? error);
}
await fetch("/results", { method: "POST", body: JSON.stringify(results) });

async function measure(work) {
  const times = [];
  let freeze = 0;
  let output;
  for (let round = 0; round < ROUNDS; round++) {
    output = null;
    await sleep(100);
    let last = performance.now();
    const tick = () => {
      const now = performance.now();
      freeze = Math.max(freeze, now - last);
      last = now;
    };
    const timer = setInterval(tick, TICK);
    const start = performance.now();
    output = await work();
    times.push(performance.now() - start);
    tick();
    clearInterval(timer);
  }
  return { output, timing: { time: Math.round(median(times)), freeze: Math.round(freeze) } };
}

function sleep(milliseconds) {
  return new Promise((resolve) => setTimeout(resolve, milliseconds));
}
