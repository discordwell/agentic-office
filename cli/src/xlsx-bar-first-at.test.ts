// A bar chart's line in charts.md says the end it draws its first category's bar at, `first at top` or `first at
// bottom`, and the word sets it: the category axis's c:orientation maxMin with the value axis crossing at its maximum
// (the top), or minMax crossing at zero (the bottom), so the values stay at the bottom either way. A new bar chart
// draws its first category at the top unless its line asks for the bottom; a line kept as laid out changes nothing,
// and a chart of another kind takes no such word.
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
const charts = (file: string): string => readFileSync(chartsPath(file), "utf8");

/** Sheet "Dyes": the hues three dyes drew, most first. */
function dyes(): XSheet {
  const s = new XSheet("Dyes");
  s.line(1, 1, [{ v: "Dye" }, { v: "Hues" }]);
  const rows: [string, number][] = [
    ["madder", 40],
    ["woad", 25],
    ["sepia", 9],
  ];
  rows.forEach(([dye, hues], i) => s.line(i + 2, 1, [{ v: dye }, { v: hues }]));
  return s;
}

const LINE = "at D1:J15 · categories A2:A4 · series B2:B4 named B1";

/** The workbook with `chart` added under its sheet's heading and saved: the save's text. */
async function added(file: string, chart: string): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  const was = readFileSync(chartsPath(file), "utf8").trimEnd();
  writeFileSync(chartsPath(file), `${was}\n## Dyes\n${chart}\n`);
  return (await runAo(["save", file], NO_RENDERER)).text;
}

/** The category axis's orientation and the value axis's crossing in the part; chart 1's end word. */
function endOf(file: string): { orientation: string; crosses: string; line: string } {
  const xml = chartXmlOf(file);
  const cat = /<c:catAx>.*?<\/c:catAx>/su.exec(xml)?.[0] ?? "";
  const val = /<c:valAx>.*?<\/c:valAx>/su.exec(xml)?.[0] ?? "";
  return {
    orientation: /<c:orientation val="(\w+)"\/>/u.exec(cat)?.[1] ?? "none",
    crosses: /<c:crosses val="(\w+)"\/>/u.exec(val)?.[1] ?? "none",
    line: /^chart 1: bar .* · (first at \w+)$/mu.exec(charts(file))?.[1] ?? "",
  };
}

describe("a bar chart's line", () => {
  it("says the top for a new one, and `first at bottom` puts its first bar there", async () => {
    const file = bookFile("Dyes.xlsx", [dyes()]);
    expect(await added(file, `chart: bar "Hues" · ${LINE}`)).not.toMatch(/Not written/u);
    const made = endOf(file);
    const text = readFileSync(chartsPath(file), "utf8");
    writeFileSync(chartsPath(file), text.replace(" · first at top", " · first at bottom"));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    const turned = endOf(file);
    const again = await runAo(["save", file], NO_RENDERER);
    expect({ made, turned, again: again.text.startsWith("Nothing to save") }).toEqual({
      made: { orientation: "maxMin", crosses: "max", line: "first at top" },
      turned: {
        orientation: "minMax",
        crosses: "autoZero",
        line: "first at bottom",
      },
      again: true,
    });
  });

  it("makes a new chart with its first bar at the bottom when it asks so", async () => {
    const file = bookFile("Dyes.xlsx", [dyes()]);
    const saved = await added(file, `chart: bar "Hues" · ${LINE} · first at bottom`);
    expect({ saved: /Not written/u.test(saved), ...endOf(file) }).toEqual({
      saved: false,
      orientation: "minMax",
      crosses: "autoZero",
      line: "first at bottom",
    });
  });
});

describe("a column chart's line", () => {
  it("is refused with `first at top`, which only a bar chart takes", async () => {
    const file = bookFile("Dyes.xlsx", [dyes()]);
    const saved = await added(file, `chart: column "Hues" · ${LINE} · first at top`);
    expect(saved).toMatch(/Not written, to fix:\n- charts\.md line \d+: .*bar chart/u);
  });
});
