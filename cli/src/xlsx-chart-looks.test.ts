// A chart line's legend and category labels, as Excel's Legend and Label Position choices set them: charts.md shows
// each in Excel's words, a changed line sets them on the chart, and a part taken off takes the legend off. The part's
// values are ECMA-376 Part 1's: c:legendPos "b" is bottom, c:tickLblPos "low" low. A line a save refuses leaves its
// chart in the file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readWorkbook } from "@agentic-office/service/core/sml";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const chartsPath = (file: string): string => join(`${file}.ao`, "charts.md");

/** Sheet "Cash": six months of two balances, the second below zero in three of them. */
function cashSheet(): XSheet {
  const s = new XSheet("Cash");
  s.line(1, 1, [{ v: "Month" }, { v: "Plan" }, { v: "Late" }]);
  const late = [40, 10, -20, -35, -5, 15];
  for (let r = 2; r <= 7; r++)
    s.line(r, 1, [{ v: `M${r - 1}` }, { v: 50 + r }, { v: late[r - 2] ?? 0 }]);
  return s;
}

/** The first chart's legend place, null for none, and its category axis's label place. */
function chartLook(file: string): { legend: string | null; labels: string | null } {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const book = readWorkbook(opened.doc);
  const part = book.ok ? book.model.sheets[0]?.charts[0]?.part : undefined;
  const xml = part === undefined ? undefined : partXml(opened.doc, part);
  if (xml === undefined || !xml.ok) throw new Error("the chart does not read");
  const text = xml.xml.text;
  return {
    legend: /<c:legend>.*?<c:legendPos\b[^>]*\bval="(\w+)"/su.exec(text)?.[1] ?? null,
    labels: /<c:catAx>.*?<c:tickLblPos\b[^>]*\bval="(\w+)"/su.exec(text)?.[1] ?? null,
  };
}

/** How many charts the saved file's first sheet holds. */
function chartCount(file: string): number {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const book = readWorkbook(opened.doc);
  return book.ok ? (book.model.sheets[0]?.charts.length ?? 0) : -1;
}

/** The workbook with one column chart of Plan alone, no legend, laid out again. */
async function oneSeriesChart(): Promise<string> {
  const file = bookFile("Cash.xlsx", [cashSheet()]);
  await runAo(["open", file], NO_RENDERER);
  const was = readFileSync(chartsPath(file), "utf8").trimEnd();
  const line =
    'chart: column "Cash by month" · at E2:L16 · categories A2:A7 · series B2:B7 named B1';
  writeFileSync(chartsPath(file), `${was}\n## Cash\n${line}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect(chartLook(file).legend).toBeNull();
  return file;
}

/** charts.md with chart 1's line through `edit`. */
function editChartLine(file: string, edit: (line: string) => string): void {
  const text = readFileSync(chartsPath(file), "utf8");
  writeFileSync(chartsPath(file), text.replace(/^chart 1: .*$/mu, edit));
}

describe("a chart line's legend and category labels", () => {
  it("gives an edited chart a legend and low category labels, shown in Excel's words", async () => {
    const file = await oneSeriesChart();
    editChartLine(
      file,
      (l) => `${l} · series Cash!C2:C7 named Cash!C1 · legend bottom · labels low`,
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).not.toMatch(/no part of a chart line/u);
    expect(chartLook(file)).toEqual({ legend: "b", labels: "low" });
    expect(readFileSync(chartsPath(file), "utf8")).toMatch(
      /^chart 1: .* · legend bottom · labels low$/mu,
    );
  });

  it("keeps a chart whose line a save refuses", async () => {
    const file = await oneSeriesChart();
    editChartLine(file, (l) => `${l} · gridlines major`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).toMatch(/"gridlines major" is no part of a chart line/u);
    expect(chartCount(file)).toBe(1);
    expect(readFileSync(chartsPath(file), "utf8")).toMatch(/^chart 1: column "Cash by month"/mu);
  });

  it("takes the legend off a chart whose line no longer has it", async () => {
    const file = await oneSeriesChart();
    editChartLine(file, (l) => `${l} · legend right`);
    await runAo(["save", file], NO_RENDERER);
    expect(chartLook(file).legend).toBe("r");
    editChartLine(file, (l) => l.replace(" · legend right", ""));
    await runAo(["save", file], NO_RENDERER);
    expect(chartLook(file).legend).toBeNull();
  });
});
