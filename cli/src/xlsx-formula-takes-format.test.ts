// The number format a new formula takes from the cells it reads, as Excel gives one a person types: £21.50 for the sum
// of £12.50 and £9.00. A ratio, a count and the days between two dates are plain numbers, a cell whose format the save
// names keeps it, and the receipt names only a cell that had a value before.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const TOOK = "as the cell";

const sheetOf = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

async function save(file: string): Promise<string> {
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

/** A new book holding `cells`, saved, with `looks` under its sheet in format.md. */
async function book(cells: readonly string[], looks: readonly string[] = []): Promise<{ file: string; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Stone.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheetOf(file), `# Sheet1\n${cells.join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${looks.join("\n")}\n`);
  return { file, text: await save(file) };
}

/** What the sheet's file shows for the formula of `at` after the save. */
function shows(file: string, at: string): string | undefined {
  const line = readFileSync(sheetOf(file), "utf8")
    .split("\n")
    .find((l) => l.startsWith(`${at}: =`));
  return line?.split(" → ")[1];
}

/** The folder's value of each formula of a new book of `cells`, by its address. */
async function shown(cells: readonly string[], ...ats: readonly string[]): Promise<Record<string, string | undefined>> {
  const { file } = await book(cells);
  return Object.fromEntries(ats.map((at) => [at, shows(file, at)]));
}

it("shows a sum, a product and a mean of pounds in pounds, and a ratio and a count plain", async () => {
  const { file, text } = await book([
    "A1: Quoin",
    "B1: £12.50",
    "A2: Lintel",
    "B2: £9.00",
    "A3: In all",
    "B3: =SUM(B1:B2)",
    "A4: With tax",
    "B4: =B3*1.2",
    "A5: Mean",
    "B5: =AVERAGE(B1:B2)",
    "A6: Share",
    "B6: =B1/B2",
    "A7: How many",
    "B7: =COUNT(B1:B2)",
  ]);
  expect(["B3", "B4", "B5", "B6", "B7"].map((at) => shows(file, at))).toEqual([
    "£21.50",
    "£25.80",
    "£10.75",
    "1.388888889",
    "2",
  ]);
  expect(text).not.toContain(TOOK);
});

it("shows dollars, euros with pence beside euros without, and none of two currencies", async () => {
  const at = await shown(
    ["A1: $18.50", "A2: $4", "A3: =SUM(A1:A2)", "B1: €9", "B2: €12.50", "B3: =B1+B2", "C3: =A1+B2", "D3: =A1-1"],
    "A3",
    "B3",
    "C3",
    "D3",
  );
  expect(at).toEqual({ A3: "$22.50", B3: "€21.50", C3: "31", D3: "$17.50" });
});

it("shows a percent where the formula only adds or averages percents", async () => {
  const at = await shown(
    ["A1: 5%", "A2: 7%", "A3: =AVERAGE(A1:A2)", "B1: =A1+A2", "C1: =1+A1", "D1: =200*A1", "E1: £40", "F1: =E1*(1+A1)"],
    "A3",
    "B1",
    "C1",
    "D1",
    "F1",
  );
  expect(at).toEqual({ A3: "6%", B1: "12%", C1: "1.05", D1: "10", F1: "£42" });
});

it("shows a date where a formula gives one, and the days between two dates as their number", async () => {
  const { file, text } = await book([
    "A1: Start",
    "B1: 2031-01-06",
    "A2: End",
    "B2: 2031-02-10",
    "A3: Days",
    "B3: =B2-B1",
    "A4: Later",
    "B4: =B2+7",
    "A5: Last",
    "B5: =MAX(B1:B2)",
    "A6: Fixed",
    "B6: =DATE(2031,3,4)",
  ]);
  expect(["B3", "B4", "B5", "B6"].map((at) => shows(file, at))).toEqual([
    "35",
    "2031-02-17",
    "2031-02-10",
    "2031-03-04",
  ]);
  // The look of the column's dates would show the 35 days as a day of 1900.
  expect(text).not.toContain("like B");
});

it("shows hours added past a day as their count, and times 24 as a number", async () => {
  const at = await shown(
    ["A1: 08:30", "A2: 17:15", "A3: =A2-A1", "B1: =SUM(A3,A3,A3)", "C1: =(A2-A1)*24", "D1: $20.00", "E1: =C1*D1"],
    "A3",
    "B1",
    "C1",
    "E1",
  );
  expect(at).toEqual({ A3: "08:45", B1: "26:15", C1: "8.75", E1: "$175.00" });
});

it("gives the cells of one column's formula one format, the row still without a price too", async () => {
  const { file } = await book([
    "1 | Stone | Price | Count | Cost",
    "D2:D4: =IF(B2=\"\",\"\",B2*C2)",
    "2 | Quoin | £9 | 3 | ",
    "3 | Corbel | £12.50 | 2 | ",
    "4 | Sill |  |  | ",
  ]);
  writeFileSync(sheetOf(file), readFileSync(sheetOf(file), "utf8").replace("4 | Sill |  |  |", "4 | Sill | £4 | 2 |"));
  await save(file);
  const rows = readFileSync(sheetOf(file), "utf8").split("\n").filter((l) => /^[234] \| /u.test(l));
  expect(rows.map((l) => l.split("→ ")[1])).toEqual(["£27.00", "£25.00", "£8.00"]);
});

it("keeps a cell plain that the save names General, and a formula beside older plain ones of its kind", async () => {
  const { file } = await book(["B1: £12.50", "B2: £9.00", "B3: =SUM(B1:B2)", "C1: =B1*2"], ["B3: number General", "C1: number General"]);
  expect([shows(file, "B3"), shows(file, "C1")]).toEqual(["21.5", "25"]);
  writeFileSync(sheetOf(file), `${readFileSync(sheetOf(file), "utf8").trimEnd()}\nC2: =B2*2\n`);
  await save(file);
  expect(readFileSync(sheetOf(file), "utf8")).toContain("C1:C2: =B1*2 → 25 | 18");
});

it("names in the receipt a cell whose value the save made a formula", async () => {
  const { file } = await book(["A1: Mullion", "B1: £12.50", "A2: Transom", "B2: £9.00", "A3: In all", "B3: 21"]);
  writeFileSync(sheetOf(file), readFileSync(sheetOf(file), "utf8").replace("B3: 21", "B3: =SUM(B1:B2)"));
  const text = await save(file);
  expect(shows(file, "B3")).toBe("£21.50");
  expect(text).toContain('Sheet1!B3 takes the number format "£"#,##0.00, as the cells its formula reads have, where it had none');
});

it("labels a chart made in the same save in the format its formulas took", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Stone.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const cells = ["B1: Cost", "A2: Quoin", "A3: Sill", "D2: £12.50", "D3: £9.00", "B2: =D2*3", "B3: =D3*2"];
  writeFileSync(sheetOf(file), `# Sheet1\n${cells.join("\n")}\n`);
  const charts = join(`${file}.ao`, "charts.md");
  const line = 'chart: column "Cost" · at F2:L16 · categories A2:A3 · series B2:B3 named B1';
  writeFileSync(charts, readFileSync(charts, "utf8").replace("(no charts)", `## Sheet1\n${line}`));
  await save(file);
  const xml = chartXmlOf(file);
  expect(xml).toContain("<c:formatCode>\"£\"#,##0.00</c:formatCode>");
  expect(xml).toContain('<c:numFmt formatCode="&quot;£&quot;#,##0.00" sourceLinked="1"/>');
});
