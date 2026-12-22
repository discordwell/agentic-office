// A chart series whose name the file holds as a reference to no cell, as a defined name, is laid out as the text it
// shows, in quotes, so its line is one a save takes: copied as a new chart, it adds one with that name. A line left
// with its series as they were keeps the reference; a name from a cell is laid out as that cell, as before.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const chartsPath = (file: string): string => join(`${file}.ao`, "charts.md");

/** Fallow.xlsx: sheet Furrow's four selions and a column chart of them, its series named by `name`. */
function fallow(name: string, cached: boolean): string {
  const s = new XSheet("Furrow");
  s.line(1, 1, [{ v: "Selion" }, { v: "Furrows" }]);
  [12, 9, 15, 7].forEach((v, i) => s.line(i + 2, 1, [{ v: `P${i + 1}` }, { v }]));
  s.chart = {
    title: "Furrows by selion",
    from: [3, 1],
    to: [10, 12],
    series: [{ name, cat: "Furrow!$A$2:$A$5", val: "Furrow!$B$2:$B$5" }],
    cache: [{ cat: ["P1", "P2", "P3", "P4"], val: [12, 9, 15, 7] }],
    fill: "4472C4",
  };
  const names = [{ name: "Acreage", formula: "Furrow!$B$1" }];
  const bytes = writeXlsx({ title: "Fallow", sheets: [s], names, date1904: false });
  // Excel keeps the text a name shows beside its reference.
  const withCache = (): Uint8Array =>
    withChartXml(bytes, (xml) =>
      xml.replace(
        `<c:f>${name}</c:f></c:strRef>`,
        `<c:f>${name}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Furrows</c:v></c:pt></c:strCache></c:strRef>`,
      ),
    );
  return written("Fallow.xlsx", cached ? withCache() : bytes);
}

const chartLine = (file: string): string =>
  readFileSync(chartsPath(file), "utf8")
    .split("\n")
    .find((l) => l.startsWith("chart 1:")) ?? "";

/** The chart's line moved: removed, and added again at `at` as it stood. */
function moved(file: string, at: string): void {
  const line = chartLine(file);
  writeFileSync(
    chartsPath(file),
    readFileSync(chartsPath(file), "utf8").replace(
      line,
      line.replace("chart 1:", "chart:").replace(/ · at [A-Z]+\d+:[A-Z]+\d+/u, ` · at ${at}`),
    ),
  );
}

describe("a chart series named by a reference to no cell", () => {
  it("is laid out as the text it shows, and its line copied as shown adds the chart again", async () => {
    const file = fallow("Acreage", true);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    expect(chartLine(file)).toMatch(/ · series Furrow!B2:B5 named "Furrows"(?: ·|$)/u);
    moved(file, "D8:K20");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toMatch(/Not written|no address/u);
    expect(chartLine(file)).toMatch(/^chart 1: column "Furrows by selion" · at D8:K20 · .*named "Furrows"(?: ·|$)/u);
    expect(chartXmlOf(file)).toMatch(/<c:tx><c:v>Furrows<\/c:v><\/c:tx>/u);
  });

  it("with no text kept beside it, is laid out as the reference's own words", async () => {
    const file = fallow("Acreage", false);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    expect(chartLine(file)).toMatch(/ named "Acreage"(?: ·|$)/u);
    moved(file, "D8:K20");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toMatch(/Not written|no address/u);
  });

  it("keeps its reference when the line changes other parts", async () => {
    const file = fallow("Acreage", true);
    await runAo(["open", file], NO_RENDERER);
    const line = chartLine(file);
    writeFileSync(
      chartsPath(file),
      readFileSync(chartsPath(file), "utf8").replace(
        line,
        line.replace('"Furrows by selion"', '"Furrows on each selion"'),
      ),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(chartXmlOf(file)).toMatch(/<c:f>Acreage<\/c:f>/u);
  });

  it("from a cell is laid out as that cell, as before", async () => {
    const file = fallow("Furrow!$B$1", false);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    expect(chartLine(file)).toMatch(/ named Furrow!B1(?: ·|$)/u);
  });
});
