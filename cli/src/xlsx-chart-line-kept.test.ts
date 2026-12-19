// A chart line the save does not write stays in charts.md as written, under its sheet's heading, though the save
// wrote other lines, and the receipt lists charts.md among the files kept to fix; an empty axis title is named with
// the line to write. Followed, the next save makes the chart.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const chartsPath = (file: string): string => join(`${file}.ao`, "charts.md");

/** Sheet "Looms": three looms and the bolts each wove. */
function looms(): XSheet {
  const s = new XSheet("Looms");
  s.line(1, 1, [{ v: "Loom" }, { v: "Bolts" }]);
  s.line(2, 1, [{ v: "treadle" }, { v: 4 }]);
  s.line(3, 1, [{ v: "jacquard" }, { v: 2 }]);
  s.line(4, 1, [{ v: "tape" }, { v: 1 }]);
  return s;
}

const PARTS = "at D1:J15 · categories A2:A4 · series B2:B4 named B1";

/** The workbook with `chart` added under its sheet's heading and a cell written beside, saved: the save's text. */
async function added(file: string, chart: string): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  const was = readFileSync(chartsPath(file), "utf8").trimEnd();
  writeFileSync(chartsPath(file), `${was}\n## Looms\n${chart}\n`);
  const sheet = join(`${file}.ao`, "sheets", "Looms.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\nC1: Warp\n`);
  return (await runAo(["save", file], NO_RENDERER)).text;
}

it("keeps a chart line with an empty axis title as written, says what to write, and takes the fix", async () => {
  const file = bookFile("Looms.xlsx", [looms()]);
  const line = `chart: bar "Bolts woven" · ${PARTS} · axes "" / "Bolts"`;
  const saved = await added(file, line);
  const kept = readFileSync(chartsPath(file), "utf8");
  writeFileSync(chartsPath(file), kept.replace(' · axes "" / "Bolts"', ' · axes none / "Bolts"'));
  const fixed = await runAo(["save", file], NO_RENDERER);
  expect({
    said: saved.includes('an axis title has words, or is none: write `axes none / "Bolts"`'),
    kept: kept.includes(`## Looms\n${line}\n`),
    listed: /^Kept as you wrote them, to fix: .*charts\.md/mu.test(saved),
    fixed: fixed.exit,
    made: /^chart 1: bar "Bolts woven" · /mu.test(readFileSync(chartsPath(file), "utf8")),
  }).toEqual({ said: true, kept: true, listed: true, fixed: 0, made: true });
});

it("keeps a chart line the core refuses as written, beside the sheet's other lines", async () => {
  const file = bookFile("Looms.xlsx", [looms()]);
  const line = `chart: column "Bolts woven" · ${PARTS} · first at top`;
  const saved = await added(file, line);
  const kept = readFileSync(chartsPath(file), "utf8");
  expect({
    refused: /Not written, to fix:\n- charts\.md line \d+: /u.test(saved),
    kept: kept.includes(`## Looms\n${line}\n`),
    listed: /^Kept as you wrote them, to fix: .*charts\.md/mu.test(saved),
  }).toEqual({ refused: true, kept: true, listed: true });
});
