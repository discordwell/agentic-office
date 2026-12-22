// A chart over times, or over days with hours, gives each cell a place of its own: its category axis is one of
// categories (ECMA-376 c:auto 0), as Excel's Text axis is. Left to choose, an application puts the hours of a day on one
// place, so that a line runs up and down there. A chart over whole days, months or years keeps the axis it had.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
/** 2 March 2026, as a sheet counts days. */
const DAY = 46_083;

/** Sheet "Penstock": eight cells of A in `code`, `step` apart from `from`, with a head each; C holds whole days. */
function penstockBook(from: number, step: number, code: string): string {
  const s = new XSheet("Penstock");
  s.line(1, 1, [{ v: "When" }, { v: "Head" }, { v: "Day" }]);
  for (let k = 0; k < 8; k++)
    s.line(k + 2, 1, [
      { v: from + k * step, s: { numFmt: code } },
      { v: 30 + ((k * 7) % 11) },
      { v: DAY + k, s: { numFmt: "yyyy-mm-dd" } },
    ]);
  return bookFile("Penstock.xlsx", [s]);
}

const chartsPath = (file: string): string => join(`${file}.ao`, "charts.md");

/** The file with this chart line on Penstock saved, then its chart's axis across: its element and its c:auto. */
async function charted(file: string, line: string): Promise<string[]> {
  await runAo(["open", file], NO_RENDERER);
  writeFileSync(chartsPath(file), `## Penstock\n${line}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  return axisOf(file);
}
const axisOf = (file: string): string[] =>
  [...chartXmlOf(file).matchAll(/<c:(catAx|dateAx)>.*?<c:auto val="(\d)"\/>/gsu)].map((m) => `${m[1] ?? ""} ${m[2] ?? ""}`);

const line = (kind: string): string => `chart: ${kind} "Head" · at E2:L16 · categories A2:A9 · series B2:B9 named B1`;

describe("a new chart over cells with hours", () => {
  it.each(["line", "column", "bar", "area"])("gives each hour of a %s chart a place of its own", async (kind) => {
    expect(await charted(penstockBook(DAY + 0.25, 1 / 24, "yyyy-mm-dd hh:mm"), line(kind))).toEqual(["catAx 0"]);
  });

  it("does so for times with no day", async () => {
    expect(await charted(penstockBook(0.25, 1 / 48, "h:mm"), line("line"))).toEqual(["catAx 0"]);
  });

  it("does so for hours the same save works out", async () => {
    const file = penstockBook(DAY, 1, "yyyy-mm-dd hh:mm");
    await runAo(["open", file], NO_RENDERER);
    const sheet = join(`${file}.ao`, "sheets/Penstock.md");
    writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\nA3:A9: =A2+1/24\n`);
    writeFileSync(chartsPath(file), `## Penstock\n${line("line")}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    expect(axisOf(file)).toEqual(["catAx 0"]);
  });
});

describe("a new chart over whole days", () => {
  it.each([
    ["days", 1, "yyyy-mm-dd"],
    ["days in a format with hours", 1, "yyyy-mm-dd hh:mm"],
    ["months", 31, "mmm yyyy"],
    ["years", 366, "yyyy"],
  ])("leaves the axis of %s to the application", async (_, step, code) => {
    expect(await charted(penstockBook(DAY, step, code), line("line"))).toEqual(["catAx 1"]);
  });
});

describe("a chart that stands", () => {
  /** A line chart over the days of C, its axis as `edit` writes it, its folder open. */
  async function overDays(edit: (xml: string) => string): Promise<string> {
    const file = penstockBook(DAY + 0.25, 1 / 24, "yyyy-mm-dd hh:mm");
    await charted(file, line("line").replace("A2:A9", "C2:C9"));
    writeFileSync(file, withChartXml(readFileSync(file), edit));
    await runAo(["close", file], NO_RENDERER);
    await runAo(["open", file], NO_RENDERER);
    return file;
  }
  async function overHours(file: string): Promise<string[]> {
    writeFileSync(chartsPath(file), readFileSync(chartsPath(file), "utf8").replace("Penstock!C2:C9", "A2:A9"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    return axisOf(file);
  }

  it("gives hours places of their own once its categories are hours", async () => {
    expect(await overHours(await overDays((xml) => xml.replace("<c:lblAlgn", "<!-- --><c:lblAlgn")))).toEqual(["catAx 0"]);
  });

  it("turns the axis of days an application made for its days into one of categories", async () => {
    const file = await overDays((xml) =>
      xml
        .replace(/(<\/?c:)catAx>/gu, "$1dateAx>")
        .replace(/<c:lblAlgn[^>]*\/>/u, "")
        .replace(/<c:noMultiLvlLbl[^>]*\/>/u, '<c:baseTimeUnit val="days"/><c:majorUnit val="2"/><c:majorTimeUnit val="days"/>'),
    );
    expect(axisOf(file)).toEqual(["dateAx 1"]);
    expect(await overHours(file)).toEqual(["catAx 0"]);
    const xml = chartXmlOf(file);
    expect(xml).not.toMatch(/TimeUnit|majorUnit/u);
    expect(xml).toMatch(/<c:catAx><c:axId val="500000001"\/>.*<c:lblOffset val="100"\/><\/c:catAx>/su);
  });

  it("labels a linked axis in the format of the cells its categories are now", async () => {
    const file = await overDays((xml) => xml.replace(/(<c:catAx>.*?<c:numFmt formatCode=")[^"]*/su, "$1General"));
    await overHours(file);
    expect(/<c:catAx>.*?(<c:numFmt [^>]*\/>)/su.exec(chartXmlOf(file))?.[1]).toBe('<c:numFmt formatCode="yyyy-mm-dd hh:mm" sourceLinked="1"/>');
  });

  it("keeps an axis of days somebody chose", async () => {
    const file = await overDays((xml) =>
      xml.replace(/(<\/?c:)catAx>/gu, "$1dateAx>").replace(/<c:lblAlgn[^>]*\/>|<c:noMultiLvlLbl[^>]*\/>/gu, "").replace('<c:auto val="1"/>', '<c:auto val="0"/>'),
    );
    expect(await overHours(file)).toEqual(["dateAx 0"]);
  });
});
