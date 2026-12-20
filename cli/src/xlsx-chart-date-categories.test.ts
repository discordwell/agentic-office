// A new chart whose categories are date cells: its category axis carries the cells' date code, linked to its source
// (ECMA-376 c:numFmt), so a viewer that reads the cells labels the axis with the dates, not their serial numbers.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The category axis's number format in the file's first chart, as written. */
const axisFormat = (file: string): string | undefined =>
  /<c:catAx>.*?(<c:numFmt [^>]*\/>)/su.exec(chartXmlOf(file))?.[1];

/** Six months as dates shown in `code` and a count each, with a line chart over them, saved. */
async function swifts(code: string): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Martinsbook.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const counts = [14, 17, 12, 19, 21, 16].map((n, k) => `B${k + 2}: ${n}`);
  const lines = ["A1: Month", "B1: Swifts", "A2: 2031-03-01", "A3:A7: =EDATE(A2,1)", ...counts];
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `# Sheet1\n${lines.join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\nA2:A7: number ${code}\n`);
  const charts = join(`${file}.ao`, "charts.md");
  const chart = 'chart: line "Swifts a month" · at D2:J16 · categories A2:A7 · series B2:B7 named B1';
  writeFileSync(charts, readFileSync(charts, "utf8").replace("(no charts)", `## Sheet1\n${chart}`));
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

it("gives the category axis of a chart over date cells the cells' date code", async () => {
  const file = await swifts("mmm yyyy");
  expect(axisFormat(file)).toBe('<c:numFmt formatCode="mmm yyyy" sourceLinked="1"/>');
});

it("keeps General on the category axis of a chart over cells of words", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Martinsbook.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const lines = ["A1: Site", "B1: Swifts", "A2: North", "B2: 4", "A3: South", "B3: 9"];
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `# Sheet1\n${lines.join("\n")}\n`);
  const charts = join(`${file}.ao`, "charts.md");
  const chart = 'chart: column "Swifts by site" · at D2:J16 · categories A2:A3 · series B2:B3 named B1';
  writeFileSync(charts, readFileSync(charts, "utf8").replace("(no charts)", `## Sheet1\n${chart}`));
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect(axisFormat(file)).toBe('<c:numFmt formatCode="General" sourceLinked="1"/>');
});
