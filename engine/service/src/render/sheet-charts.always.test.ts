// What the drawing of a workbook says of its charts, on pages made up as LibreOffice draws them.
import { expect, test } from "vitest";
import type { DrawnLine, DrawnObject, DrawnPage } from "./facts.ts";
import { chartNotes } from "./sheet-charts.ts";

const line = (text: string, x: number, y: number, order: number): DrawnLine => ({ text, rect: { x0: x, top: y - 10, x1: x + 6 * text.length, bottom: y }, base: y, order, size: 12, xs: new Float32Array() });
const path = (x0: number, top: number, x1: number, bottom: number, fill: string | null, stroke: string | null = null): DrawnObject => ({ kind: "path", rect: { x0, top, x1, bottom }, fill, stroke });
const page = (n: number, lines: readonly (readonly [string, number, number])[], objects: readonly DrawnObject[]): DrawnPage => ({ page: n, w: 612, h: 792, lines: lines.map(([t, x, y], k) => line(t, x, y, k)), objects, cut: [] });
const chart = (categories: readonly string[]) => ({ sheet: "Boats", title: "Boats a month", categories });
const told = (pages: readonly DrawnPage[], categories = ["May", "June", "July", "August"]): string[] => chartNotes(pages, pages.map((p) => p.lines), [chart(categories)], () => "Boats").map((n) => n.kind);
const FRAME = path(51, 135, 441, 361, null, "#d9d9d9"), BAR = path(107, 229, 131, 349, "#4473c5");

test("a chart that shows no bar is named, its labels read one by one or as one line, and one with a bar is not", () => {
  const drawn = (labels: readonly (readonly [string, number, number])[], ...marks: DrawnObject[]): DrawnPage => page(1, [["Boats a month", 165, 167], ...labels], [FRAME, ...marks]);
  const [apart, asOne] = [["May", "June", "July", "August"].map((m, k) => [m, 107 + 85 * k, 361] as const), [["May June July August", 107, 361] as const]];
  expect([told([drawn(apart)]), told([drawn(asOne)]), told([drawn(asOne, BAR)])]).toEqual([["empty_chart"], ["empty_chart"], []]);
  expect(told([drawn([["Oar Oars Oarlock Oarsman", 107, 361]])], ["Oar", "Oars", "Oarlock", "Oarsman"])).toEqual(["empty_chart"]);
  // A line with other words in it is none of its labels.
  expect(told([drawn([["In May June was full", 107, 361]])])).toEqual([]);
});

test("a chart that a page's end cuts in two is named with its pages", () => {
  const frame = (top: number): DrawnObject => path(51, top, 441, top + 226, null, "#d9d9d9");
  const pages = [page(1, [["Boats a month", 165, 700]], [frame(670), path(107, 764, 131, 884, "#4473c5")]), page(2, [], [frame(-122), path(107, -28, 131, 92, "#4473c5")])];
  expect(told(pages)).toEqual(["chart_split"]);
  expect(told([pages[0]!, page(2, [], [])])).toEqual([]);
});
