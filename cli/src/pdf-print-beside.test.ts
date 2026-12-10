// A printed note sits beside what it marks. It keeps 12 pt from the page's edge and 6 pt from the page's own text,
// though a label may touch the box it labels. It sits level with the line it marks, in the nearest gap or margin on
// that line; where its text does not fit there it wraps and is set smaller, and only then shifts, never further than
// a line's height. A label goes inside a black box in white where the box holds it. One save's notes share one size and
// one colour, with no border, each first line on the baseline of the line it marks. A note with no room on its line is
// refused with the room there is, and never becomes an icon.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import {
  addNotes,
  boxAnchors,
  firstBaseline,
  letterPage,
  printedNotes,
  stickyCount,
  type Box,
  type Printed,
} from "./testing/pdf-written.ts";

afterEach(removeCopies);

const EDGE = 12;
const CLEAR = 6;
/** The page's own text, Helvetica 10 pt at a baseline: its glyphs reach about 2 pt below it and 7 pt above. */
const text = (x: number, y: number, s: string): string =>
  `0 g BT /F1 10 Tf ${x} ${y} Td (${s}) Tj ET`;
const rules = (ls: readonly (readonly [number, number, number, number])[]): string =>
  `0 G 0.5 w ${ls.map(([a, b, c, d]) => `${a} ${b} m ${c} ${d} l S`).join(" ")}`;
/** Whether a box's height overlaps the band from `y0` to `y1`, in the page's space. */
const level = (r: Box, y0: number, y1: number): boolean => r[1] < y1 && r[3] > y0;
const noted = (file: string, words: string): Printed | undefined =>
  printedNotes(file).find((n) => n.text === words);

async function saved(
  bytes: Uint8Array,
  lines: (file: string) => string[],
): Promise<{
  file: string;
  said: string;
}> {
  const file = written("Register.pdf", bytes);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, lines(file));
  return { file, said: (await runAo(["save", file], {})).text };
}

describe("a printed note's room", () => {
  it("keeps 12 pt from the page's edge, so a margin narrower than a quarter inch still holds it", async () => {
    // A shaded bar across the page leaves its line free only in margins 40 pt wide: "Seen." at the least size, 8 pt,
    // is 21 pt across, so 6 pt clear of the bar it sits nearer the edge than a quarter inch.
    const { file } = await saved(
      letterPage(["0.85 g 40 690 532 24 re f", text(200, 698, "Quarterly figures")]),
      () => ['printed on page 1 "Quarterly figures": Seen.'],
    );
    const n = noted(file, "Seen.");
    if (n === undefined) throw new Error("no printed note");
    const r = n.rect;
    expect(Math.min(r[0], r[1], 612 - r[2], 792 - r[3])).toBeGreaterThanOrEqual(EDGE - 0.01);
    expect(Math.min(r[0], 612 - r[2])).toBeLessThan(18);
    expect(level(r, 696, 705)).toBe(true);
  });

  it("may touch the black box it labels, though it keeps 6 pt from the page's other content", async () => {
    const bytes = letterPage([
      rules([
        [72, 700, 240, 700],
        [72, 716, 240, 716],
        [72, 700, 72, 716],
        [160, 700, 160, 716],
        [240, 700, 240, 716],
      ]),
      text(76, 704, "Reference"),
      "0 g 164 702 30 12 re f",
    ]);
    const { file } = await saved(bytes, (f) => [`printed on {${boxAnchors(f, 1)[0]}}: Kept back.`]);
    const n = noted(file, "Kept back.");
    if (n === undefined) throw new Error("no printed note");
    // In the box's own cell, 45 pt across right of the box, which holds "Kept back." on one line at 9 pt, 42.5 pt; right
    // of the box and nearer it than the room kept from other content.
    expect(n.rect[0]).toBeGreaterThanOrEqual(194 - 0.01);
    expect(n.rect[2]).toBeLessThanOrEqual(240 + 0.01);
    expect(n.rect[0] - 194).toBeLessThan(CLEAR);
    expect(level(n.rect, 702, 714)).toBe(true);
  });
});

/**
 * A ledger row 27.5 pt high whose black box leaves a cell 110 pt wide, and a heading far below with the line free. KEPT
 * takes three lines in the cell at 9, 8.5 and 8 pt (Helvetica's widths), 29.3, 27.6 and 26 pt high: the row holds them at
 * 8 pt only.
 */
const LEDGER = letterPage([
  rules([
    [72, 600, 330, 600],
    [72, 627.5, 330, 627.5],
    [72, 600, 72, 627.5],
    [160, 600, 160, 627.5],
    [330, 600, 330, 627.5],
  ]),
  text(76, 618, "Holder"),
  "0 g 164 614 56 10 re f",
  text(72, 500, "Summary"),
]);
const KEPT = "Kept back: private details under rule nine of the records act";
const SEEN = "Seen and agreed.";
const ledger = (): Promise<{ file: string; said: string }> =>
  saved(LEDGER, (f) => [
    `printed on {${boxAnchors(f, 1)[0]}}: ${KEPT}`,
    `printed on page 1 "Summary": ${SEEN}`,
  ]);

describe("a printed note with little room on its line", () => {
  it("wraps and is set smaller in the gap beside its box, then shifts within its row, not into a far margin", async () => {
    const { file, said } = await ledger();
    const n = noted(file, KEPT);
    if (n === undefined) throw new Error("no printed note");
    // In the cell right of the box, between the row's rules: never across one.
    expect(n.rect[0]).toBeGreaterThanOrEqual(220 - 0.01);
    expect(n.rect[2]).toBeLessThanOrEqual(330);
    expect(n.rect[1]).toBeGreaterThanOrEqual(600);
    expect(n.rect[3]).toBeLessThanOrEqual(627.5);
    expect(n.size).toBe(8);
    expect([...n.drawing.matchAll(/\bTj\b/gu)].length).toBe(3);
    expect(said).toMatch(/at 8 pt on 3 lines.*above that line's baseline/u);
  });

  it("is refused with the room there is when its line has none, and is never made an icon", async () => {
    const full = "W".repeat(62);
    const lines = Array.from({ length: 51 }, (_, k) => 100 + 12 * k).map((y) =>
      text(14, y, y === 400 ? `Target${"W".repeat(58)}` : full),
    );
    const { file, said } = await saved(letterPage(lines), () => [
      'printed on page 1 "TargetWW": Checked.',
    ]);
    expect(said).toMatch(/has no room level with what it marks/u);
    expect(said).toMatch(/about \d+ of its 8 characters fit there/u);
    expect(printedNotes(file)).toEqual([]);
    expect(stickyCount(file)).toBe(0);
  });
});

describe("a label for a black box that holds it", () => {
  it("is printed inside the box in white", async () => {
    const { file } = await saved(letterPage(["0 g 200 400 160 40 re f"]), (f) => [
      `printed on {${boxAnchors(f, 1)[0]}}: Kept back under rule nine.`,
    ]);
    const n = noted(file, "Kept back under rule nine.");
    if (n === undefined) throw new Error("no printed note");
    const r = n.rect;
    expect(r[0] >= 200 && r[1] >= 400 && r[2] <= 360 && r[3] <= 440).toBe(true);
    expect(n.colour).toBe("1 g");
  });
});

describe("the printed notes of one save", () => {
  it("share one size and one colour, have no border, and set their first line on the baseline they mark", async () => {
    const { file } = await ledger();
    const [a, b] = [noted(file, KEPT), noted(file, SEEN)];
    if (a === undefined || b === undefined) throw new Error("no printed notes");
    expect(b.size).toBe(a.size);
    expect(b.colour).toBe(a.colour);
    for (const n of [a, b]) {
      expect(n.border).toBe(0);
      expect(n.drawing).not.toMatch(/\bre\b|\bS\b/u);
    }
    expect(Math.abs(firstBaseline(b) - 500)).toBeLessThan(0.5);
  });
});
