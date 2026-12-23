const ROWS = 60_000;
const DAY = 86_400_000;
const REGIONS = ["North", "South", "East", "West", "Export"];
const HEADER = ["Id", "Customer", "Region", "Email", "Quantity", "Price", "Ratio", "Active", "Created", "Note"];

export const ROUNDS = 5;

export function makeRows() {
  const rows = [HEADER];
  for (let id = 1; id < ROWS; id++) {
    rows.push([
      id,
      `Customer ${id}`,
      REGIONS[id % REGIONS.length],
      `user${id}@example.com`,
      (id * 7) % 500,
      ((id * 1_234_567) % 1_000_000) / 100,
      id / 7,
      id % 3 === 0,
      new Date(Date.UTC(2020, 0, 1) + (id % 1500) * DAY + (id % 24) * 3_600_000),
      id % 4 === 0 ? `Note & <${id}>` : null,
    ]);
  }
  return rows;
}

/** Equal for two libraries that read the same values, however they represent empty cells. */
export function summarize(rows) {
  const summary = { rows: rows.length, strings: 0, characters: 0, numbers: 0, sum: 0, booleans: 0, dates: 0, seconds: 0 };
  for (const value of rows.flat()) {
    if (value === null || value === undefined) {
      continue;
    }
    if (value instanceof Date) {
      summary.dates++;
      summary.seconds += Math.round(value.getTime() / 1000);
      continue;
    }
    switch (typeof value) {
      case "string":
        summary.strings++;
        summary.characters += value.length;
        break;
      case "number":
        summary.numbers++;
        summary.sum += value;
        break;
      case "boolean":
        summary.booleans++;
        break;
      default:
        throw new TypeError(`Unexpected cell value: ${JSON.stringify(value)}`);
    }
  }
  summary.sum = Number(summary.sum.toFixed(2));
  return JSON.stringify(summary);
}

export function median(values) {
  return values.toSorted((left, right) => left - right)[values.length >> 1];
}

export function printTable(rows) {
  const columns = Object.keys(rows[0]);
  console.log(`| ${columns.join(" | ")} |\n|${" --- |".repeat(columns.length)}`);
  for (const row of rows) {
    console.log(`| ${columns.map((column) => row[column]).join(" | ")} |`);
  }
}
