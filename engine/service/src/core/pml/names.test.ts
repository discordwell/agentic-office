// placeholder_names: every placeholder of sixteen layouts is named by the rule of names.ts, as a person says it:
// PowerPoint's own layouts at their 16:9 places, Collabora's save of one (obj retyped body), layouts whose words repeat
// across, down, and three times, and the starter's title slide with a kicker above its title; then a line under a picture
// and a large figure, told by its prompt, on a divider and over the words it goes with. The names are written from the
// rule, not from the code.
import { describe, expect, test } from "vitest";
import type { PhType } from "@agentic-office/contracts";
import type { Box, Emu } from "@agentic-office/types";
import { placeholderNames, type Placed } from "./names.ts";

const emu = (inches: number): Emu => Math.round(inches * 914_400) as Emu;
const box = (x: number, y: number, w: number, h: number): Box => ({
  x: emu(x),
  y: emu(y),
  w: emu(w),
  h: emu(h),
});
type Row = readonly [type: PhType, idx: number, at: Box | null, name: string];
const FIELDS: readonly Row[] = [
  ["dt", 10, box(0.92, 6.95, 3, 0.4), "date"],
  ["ftr", 11, box(4.42, 6.95, 4.5, 0.4), "footer"],
  ["sldNum", 12, box(9.42, 6.95, 3, 0.4), "slide number"],
];
const TITLE: Row = ["title", 0, box(0.92, 0.4, 11.5, 1.45), "title"];

const LAYOUTS: Readonly<Record<string, readonly Row[]>> = {
  "Title Slide": [
    ["ctrTitle", 0, box(1.67, 1.12, 10, 2.38), "title"],
    ["subTitle", 1, box(1.67, 3.6, 10, 1.65), "subtitle"],
    ...FIELDS,
  ],
  "Title and Content": [TITLE, ["obj", 1, box(0.92, 2, 11.5, 4.76), "content"], ...FIELDS],
  "Section Header": [
    ["title", 0, box(0.92, 1.71, 11.5, 2.85), "title"],
    ["body", 1, box(0.92, 4.59, 11.5, 1.5), "content"],
    ...FIELDS,
  ],
  "Two Content": [
    TITLE,
    ["obj", 1, box(0.92, 2, 5.67, 4.76), "left"],
    ["obj", 2, box(6.75, 2, 5.67, 4.76), "right"],
    ...FIELDS,
  ],
  Comparison: [
    TITLE,
    ["body", 1, box(0.92, 1.84, 5.65, 0.81), "left heading"],
    ["obj", 2, box(0.92, 2.65, 5.65, 3.62), "left content"],
    ["body", 3, box(6.75, 1.84, 5.67, 0.81), "right heading"],
    ["obj", 4, box(6.75, 2.65, 5.67, 3.62), "right content"],
    ...FIELDS,
  ],
  "Title Only": [TITLE, ...FIELDS],
  Blank: FIELDS,
  "Content with Caption": [
    ["title", 0, box(0.92, 0.5, 4.3, 1.75), "title"],
    ["obj", 1, box(5.67, 1.08, 6.75, 5.33), "right"],
    ["body", 2, box(0.92, 2.25, 4.3, 4.17), "left"],
    ...FIELDS,
  ],
  "Picture with Caption": [
    ["title", 0, box(0.92, 0.5, 4.3, 1.75), "title"],
    ["pic", 1, box(5.67, 1.08, 6.75, 5.33), "picture"],
    ["body", 2, box(0.92, 2.25, 4.3, 4.17), "content"],
    ...FIELDS,
  ],
  "Title and Vertical Text": [TITLE, ["body", 1, box(0.92, 2, 11.5, 4.76), "content"], ...FIELDS],
  "Vertical Title and Text": [
    ["title", 0, box(9.54, 0.4, 2.88, 6.35), "title"],
    ["body", 1, box(0.92, 0.4, 8.46, 6.35), "content"],
    ...FIELDS,
  ],
  "Two Content, saved by Collabora": [
    TITLE,
    ["body", 1, box(0.92, 2, 5.67, 4.76), "left"],
    ["body", 2, box(6.75, 2, 5.67, 4.76), "right"],
  ],
  "Three Content": [
    TITLE,
    ["obj", 1, box(0.92, 2, 3.7, 4.76), "content 1"],
    ["obj", 3, box(8.72, 2, 3.7, 4.76), "content 3"],
    ["obj", 2, box(4.82, 2, 3.7, 4.76), "content 2"],
  ],
  "Content over Content": [
    TITLE,
    ["obj", 1, box(0.92, 2, 11.5, 2), "top"],
    ["obj", 2, box(0.92, 4.3, 11.5, 2), "bottom"],
  ],
  "Two Pictures": [
    TITLE,
    ["pic", 2, box(6.75, 2, 5.67, 4.76), "right picture"],
    ["pic", 1, box(0.92, 2, 5.67, 4.76), "left picture"],
  ],
  "Two Charts": [
    ["chart", 1, box(0.92, 0.5, 11.5, 3), "top chart"],
    ["chart", 2, box(0.92, 3.7, 11.5, 3), "bottom chart"],
    TITLE,
  ],
  "Content and Takeaway": [
    TITLE,
    ["obj", 1, box(0.6, 1.75, 12.13, 3.95), "content"],
    ["body", 2, box(0.6, 5.85, 12.13, 0.7), "takeaway"],
    ...FIELDS,
  ],
  "Big Number": [
    TITLE,
    ["body", 1, box(0.6, 2, 12.13, 2), "content"],
    ["body", 2, box(0.6, 4.1, 12.13, 0.95), "takeaway"],
  ],
  "Title Slide with a kicker": [
    ["body", 2, box(0.9, 1.45, 11.5, 0.4), "kicker"],
    ["ctrTitle", 0, box(0.9, 2.15, 11.5, 2.45), "title"],
    ["subTitle", 1, box(0.9, 4.8, 11.5, 1.3), "subtitle"],
  ],
};

const rows = Object.entries(LAYOUTS).flatMap(([layout, placed]) => {
  const names = placeholderNames(placed.map(([type, idx, at]): Placed => ({ type, idx, box: at })));
  return placed.map(([type, idx, , name], k) => ({ layout, type, idx, name, got: names[k] }));
});

describe("placeholder names", () => {
  test("hold at least 60 placeholders", () => {
    expect(rows.length).toBeGreaterThanOrEqual(60);
  });

  test.each(rows)("$layout: $type, idx $idx, is named $name", ({ name, got }) => {
    expect(got).toBe(name);
  });

  const named = (placed: readonly Placed[]): readonly string[] => placeholderNames(placed);

  test("a short text right under a picture is its caption, one well under it is content", () => {
    const picture: Placed = { type: "pic", idx: 1, box: box(0.9, 1.8, 5, 3.6) };
    const under = (y: number): Placed => ({ type: "body", idx: 2, box: box(0.9, y, 5, 0.4) });
    expect(named([picture, under(5.45)])).toEqual(["picture", "caption"]);
    expect(named([picture, under(6.4)])).toEqual(["picture", "content"]);
  });

  test.each(["01", "#", "00%", "$XX", "3."])("a text whose prompt is the figure %s takes a number", (prompt) => {
    const title: Placed = { type: "title", idx: 0, box: box(0.9, 3.4, 10, 1.2) };
    expect(named([title, { type: "body", idx: 1, box: box(0.9, 2, 2, 1.3), prompt }])).toEqual(["title", "number"]);
  });

  test("a text whose prompt has words is no number", () => {
    const at = box(0.9, 1.8, 11, 4);
    for (const prompt of ["Click to edit", "Add 3 points", "2027 in numbers"])
      expect(named([{ type: "body", idx: 1, box: at, prompt }])).toEqual(["content"]);
  });
});
