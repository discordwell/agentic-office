// The value labels of a new bar chart, and those a standing one is given, are no larger than their bars leave room for:
// as tall as the step from bar to bar, never under 8 points. Where 8 points are too large as well, a chart given no
// cells of its own is made larger, and for one with cells or a box the save says which would do.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { footerDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const PLACES = ["Alder", "Birch", "Cedar", "Elm", "Fir", "Hazel", "Larch", "Maple", "Oak", "Pine", "Sycamore", "Willow", "Yew", "Beech"];

/** Sheet "Trees": saplings planted and lost by kind, the first `n` kinds. */
function trees(n: number): Uint8Array {
  const s = new XSheet("Trees");
  s.line(1, 1, [{ v: "Kind" }, { v: "Planted" }, { v: "Lost" }]);
  PLACES.slice(0, n).forEach((k, i) => s.line(i + 2, 1, [{ v: k }, { v: 140 + 7 * i }, { v: 131 + 7 * i }]));
  return writeXlsx({ title: "Trees", sheets: [s], names: [], date1904: false });
}

async function saved(n: number, line: string): Promise<{ readonly text: string; readonly xml: string; readonly line: string }> {
  const file = written("Trees.xlsx", trees(n));
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "charts.md");
  writeFileSync(path, `${readFileSync(path, "utf8").replace("(no charts)", "").trimEnd()}\n## Trees\nchart: ${line} · categories A2:A${n + 1} · series B2:B${n + 1} named B1 · series C2:C${n + 1} named C1\n`);
  const save = await runAo(["save", file], NO_RENDERER);
  expect(save.exit, save.text).toBe(0);
  return { text: save.text, xml: chartXmlOf(file), line: /^chart 1: .*$/mu.exec(readFileSync(path, "utf8"))?.[0] ?? "" };
}

/** The size a chart's value labels state, in points; null for the chart's own. */
const labelPt = (xml: string): number | null => {
  const labels = /<c:dLbls>.*?<\/c:dLbls>/su.exec(xml)?.[0] ?? "";
  const sz = /<a:defRPr[^>]*\bsz="(\d+)"/u.exec(labels)?.[1];
  return sz === undefined ? null : Number(sz) / 100;
};
const CROWDED = "print over each other";

describe("a new chart's value labels in a workbook", () => {
  it("are as tall as its bars leave room for, where the chart's other text is larger", async () => {
    const { text, xml } = await saved(12, 'bar "Saplings" · at E2:K28 · data labels');
    const pt = labelPt(xml);
    expect(pt).toBeGreaterThanOrEqual(8);
    expect(pt).toBeLessThan(11);
    expect(text).not.toContain(CROWDED);
  });
  it("keep the chart's own size where its bars have room for it", async () => {
    const { xml } = await saved(3, 'bar "Saplings" · at E2:K28 · data labels');
    expect(labelPt(xml)).toBeNull();
  });
  it("are 8 points where the cells given leave no room, and the save names cells that do", async () => {
    const { text, xml } = await saved(12, 'bar "Saplings" · at E2:K10 · data labels');
    expect(labelPt(xml)).toBe(8);
    const at = /its value labels print over each other, at 8 points too, in E2:K10: `at (E2:K\d+)` on its line gives them room/u.exec(text)?.[1];
    expect(at, text).toBeDefined();
    const again = await saved(12, `bar "Saplings" · at ${at ?? ""} · data labels`);
    expect(again.text).not.toContain(CROWDED);
  });
  it("make a chart given no cells tall enough for them", async () => {
    const { text, line } = await saved(14, 'bar "Saplings" · data labels');
    const [, top, bottom] = / at [A-Z]+(\d+):[A-Z]+(\d+) /u.exec(line) ?? [];
    expect(Number(bottom) - Number(top) + 1, line).toBeGreaterThan(20);
    expect(text).not.toContain(CROWDED);
  });
  it("on columns side by side of near heights are as narrow as their columns", async () => {
    const { text } = await saved(14, 'column "Saplings" · at E2:H16 · data labels');
    expect(text).toMatch(/print over each other, at 8 points too, in E2:H16: `at E2:[A-Z]+16` on its line gives them room/u);
  });
});

const series = (n: number): string =>
  `  categories: ${PLACES.slice(0, n).join(" · ")}\n  series "Planted": ${PLACES.slice(0, n).map((_, i) => 140 + 7 * i).join(" · ")}\n  series "Lost": ${PLACES.slice(0, n).map((_, i) => 131 + 7 * i).join(" · ")}\n`;

async function onSlide(box: string, n: number, more = ""): Promise<{ readonly text: string; readonly xml: string; readonly file: string }> {
  const file = written("Trees.pptx", footerDeck());
  await ao("open", file);
  pieceAdded(file, 1, `chart bar · ${box}\n  title: Saplings\n${series(n)}${more}`);
  const save = await ao("save", file);
  expect(save.exit, save.text).toBe(0);
  return { text: save.text, xml: chartXmlOf(file), file };
}

describe("a new chart's value labels on a slide", () => {
  it("are as tall as its bars leave room for", async () => {
    const { text, xml } = await onSlide("x 1.00 y 1.60 w 7.00 h 4.60", 9, "  data labels\n");
    const pt = labelPt(xml);
    expect(pt).toBeGreaterThanOrEqual(8);
    expect(pt).toBeLessThan(11);
    expect(text).not.toContain(CROWDED);
  });
  it("are 8 points in a box with no room for more, and the save names a box that has it", async () => {
    const { text, xml } = await onSlide("x 1.00 y 2.00 w 5.00 h 2.40", 12, "  data labels\n");
    expect(labelPt(xml)).toBe(8);
    expect(text).toMatch(/its value labels print over each other, at 8 points too: `w 5\.00 h [\d.]+` on its line gives them room/u);
  });
});
