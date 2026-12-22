// A chart made in the same save as the formulas it reads: its axes linked to their source (ECMA-376 c:numFmt
// sourceLinked) carry the number format of the cells, computed as typed, so a viewer labels the axis as the cells
// show, not with General: a month a date formula works out reads as its month, not as its serial number.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The number format of the file's first chart's axis `axis`, as written. */
const axisFormat = (file: string, axis: "catAx" | "valAx"): string | undefined =>
  new RegExp(`<c:${axis}>.*?(<c:numFmt [^>]*/>)`, "su").exec(chartXmlOf(file))?.[1];

/** A new book of `cells` and `looks`, with one column chart of `chart`, all in one save. */
async function saved(cells: readonly string[], looks: readonly string[], chart: string): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Kegs.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `# Sheet1\n${cells.join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${looks.join("\n")}\n`);
  const charts = join(`${file}.ao`, "charts.md");
  writeFileSync(charts, readFileSync(charts, "utf8").replace("(no charts)", `## Sheet1\n${chart}`));
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

it("gives a category axis over date formulas the cells' date code", async () => {
  const file = await saved(
    ["A1: Month", "B1: Kegs", "A2: =DATE(2031,1,1)", "A3:A4: =EDATE(A2,1)", "B2: 7", "B3: 9", "B4: 4"],
    ["A2:A4: number mmmm"],
    'chart: column "Kegs a month" · at D2:J16 · categories A2:A4 · series B2:B4 named B1',
  );
  expect(axisFormat(file, "catAx")).toBe('<c:numFmt formatCode="mmmm" sourceLinked="1"/>');
});

it("gives a value axis over money formulas the cells' money code", async () => {
  const file = await saved(
    ["A1: Month", "B1: Kegs", "C1: Takings", "A2: May", "A3: June", "B2: 7", "B3: 9", "C2:C3: =B2*40"],
    ["C2:C3: number $#,##0"],
    'chart: column "Takings a month" · at D2:J16 · categories A2:A3 · series C2:C3 named C1',
  );
  expect(axisFormat(file, "valAx")).toBe('<c:numFmt formatCode="$#,##0" sourceLinked="1"/>');
});

it("leaves the axis of a chart the file holds in the format it has when a number it draws changes", async () => {
  const s = new XSheet("Kegs");
  s.line(1, 1, [{ v: "Month" }, { v: "Takings" }]);
  s.line(2, 1, [{ v: "May" }, { v: 280, s: { numFmt: "#,##0.00" } }]);
  s.line(3, 1, [{ v: "June" }, { v: 360, s: { numFmt: "#,##0.00" } }]);
  s.chart = {
    title: "Takings a month",
    from: [3, 1],
    to: [9, 15],
    fill: "1F4E79",
    series: [{ name: "Kegs!$B$1", cat: "Kegs!$A$2:$A$3", val: "Kegs!$B$2:$B$3" }],
    cache: [{ cat: ["May", "June"], val: [280, 360] }],
  };
  const file = written("Kegs.xlsx", writeXlsx({ title: "Kegs", sheets: [s], names: [], date1904: false }));
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const chart = (): string => /^chart 1: .*$/mu.exec(readFileSync(join(`${file}.ao`, "charts.md"), "utf8"))?.[0] ?? "";
  const [line, format] = [chart(), axisFormat(file, "valAx")];
  const sheet = join(`${file}.ao`, "sheets/Kegs.md");
  writeFileSync(sheet, readFileSync(sheet, "utf8").replace("360.00", "410.00"));
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect(chartXmlOf(file)).toContain("<c:v>410</c:v>");
  expect([line, axisFormat(file, "valAx"), chart()]).toEqual([expect.stringContaining("Takings a month"), format, line]);
});
