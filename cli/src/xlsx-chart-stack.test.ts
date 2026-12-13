// A chart line's `stacked` or `100% stacked` part draws a column, bar or area chart's series one on another, so each
// category's stack shows their total, as Excel's Stacked and 100% Stacked chart types do: c:grouping stacked or
// percentStacked, and on bars c:overlap 100 (ECMA-376 Part 1). charts.md shows the part a chart's file sets, a changed
// line restacks the chart, and a line with no such part sets its series side by side. A line chart's series do not
// stack.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const chartsPath = (file: string): string => join(`${file}.ao`, "charts.md");

/** Sheet "Tins": loaves and rolls baked on four days. */
function tins(): XSheet {
  const s = new XSheet("Tins");
  s.line(1, 1, [{ v: "Day" }, { v: "Loaves" }, { v: "Rolls" }]);
  ["Mon", "Tue", "Wed", "Thu"].forEach((day, i) =>
    s.line(i + 2, 1, [{ v: day }, { v: 30 + i * 4 }, { v: 55 - i * 3 }]),
  );
  return s;
}

const LINE = "at E2:K16 · categories A2:A5 · series B2:B5 named B1 · series C2:C5 named C1";

/** The workbook with `chart` added under its sheet's heading and saved: the save's text. */
async function added(file: string, chart: string): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  const was = readFileSync(chartsPath(file), "utf8").trimEnd();
  writeFileSync(chartsPath(file), `${was}\n## Tins\n${chart}\n`);
  return (await runAo(["save", file], NO_RENDERER)).text;
}

/** charts.md's chart 1 line through `edit`, then saved. */
async function edited(file: string, edit: (line: string) => string): Promise<void> {
  const text = readFileSync(chartsPath(file), "utf8");
  writeFileSync(chartsPath(file), text.replace(/^chart 1: .*$/mu, edit));
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
}

/** The chart's grouping and overlap as its part holds them, and its line in charts.md. */
function stackOf(file: string): { grouping: string; overlap: string; line: string } {
  const xml = chartXmlOf(file);
  return {
    grouping: /<c:grouping val="(\w+)"\/>/u.exec(xml)?.[1] ?? "none",
    overlap: /<c:overlap val="(-?\d+)"\/>/u.exec(xml)?.[1] ?? "none",
    line: /^chart 1: .*$/mu.exec(readFileSync(chartsPath(file), "utf8"))?.[0] ?? "",
  };
}

describe("a column chart's line", () => {
  it("stacks its series with `stacked`, fills the axis with `100% stacked`, and sets them side by side without", async () => {
    const file = bookFile("Tins.xlsx", [tins()]);
    const saved = await added(file, `chart: column "Tins baked a day" · ${LINE} · stacked`);
    expect(saved).not.toMatch(/Not written/u);
    const stacked = stackOf(file);
    await edited(file, (l) => l.replace(" · stacked", " · 100% stacked"));
    const percent = stackOf(file);
    await edited(file, (l) => l.replace(" · 100% stacked", ""));
    const apart = stackOf(file);
    expect({
      stacked: { ...stacked, line: stacked.line.endsWith(" · stacked") },
      percent: { ...percent, line: percent.line.endsWith(" · 100% stacked") },
      apart: { ...apart, line: /stacked/u.test(apart.line) },
    }).toEqual({
      stacked: { grouping: "stacked", overlap: "100", line: true },
      percent: { grouping: "percentStacked", overlap: "100", line: true },
      apart: { grouping: "clustered", overlap: "none", line: false },
    });
  });
});

describe("a line chart's line", () => {
  it("is refused with `stacked`, which only bars, columns and areas take", async () => {
    const file = bookFile("Tins.xlsx", [tins()]);
    const text = await added(file, `chart: line "Tins baked a day" · ${LINE} · stacked`);
    expect(text).toMatch(/a line chart's series do not stack/u);
  });
});
