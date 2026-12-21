// A printed note beside a short line with a drawing close under it: its text has no room right after the words, where
// its second line would meet the drawing, but all the room it wants further along, past the drawing. How far the drawing
// is under the line is no reason to refuse the note or to squeeze it into the page's edge.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import {
  addNotes,
  firstBaseline,
  letterPage,
  printedNotes,
  type Printed,
} from "./testing/pdf-written.ts";

afterEach(removeCopies);

const text = (x: number, y: number, size: number, s: string): string =>
  `0 g BT /F1 ${size} Tf ${x} ${y} Td (${s}) Tj ET`;
const LINE = 600;
const GAPS = [3, 7, 7.5, 8, 9, 12, 16, 20];

/**
 * A line at y 600 under a line of text, and a drawing `gap` points under it, 216 points wide from `x`; a running head
 * from `head`.
 */
const page =
  (x: number, head: number) =>
  (gap: number): Uint8Array =>
    letterPage([
      text(head, 750, 8, "Barns of the valley and their grain"),
      text(x, LINE + 14.5, 9.5, "All but one of them stay dry through the winter."),
      text(x + 78, LINE, 8, "Counted: grain stored, 2034"),
      `0.8 g ${x} ${LINE - gap - 120} 216 120 re f`,
    ]);
const leftHalf = page(72, 420);
const rightHalf = page(324, 60);

const LONG =
  "This counts the lower barn twice; read it with the weighbridge book, which has the right sum for both of the barns that year.";
const SHORT = "Counts the lower barn twice; take one off.";

async function printed(bytes: Uint8Array, note: string): Promise<Printed | string> {
  const file = written("Barns.pdf", bytes);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [`printed on page 1 "grain stored, 2034": ${note}`]);
  const said = (await runAo(["save", file], {})).text;
  return printedNotes(file)[0] ?? said;
}

/** Each gap's note: whether its whole text is there, level with its line, and off the drawing, which starts at `x`. */
async function atGaps(at: (gap: number) => Uint8Array, x: number): Promise<[number, unknown][]> {
  const out: [number, unknown][] = [];
  for (const gap of GAPS) {
    const n = await printed(at(gap), LONG);
    if (typeof n === "string") {
      out.push([gap, n]);
      continue;
    }
    const [x0, y0, x1] = n.rect;
    const clear = x1 <= x || x0 >= x + 216 || y0 >= LINE - gap;
    const level = Math.abs(firstBaseline(n) - LINE) <= 9.6;
    out.push([gap, { whole: n.text === LONG, level, clear }]);
  }
  return out;
}
const placed = GAPS.map((gap) => [gap, { whole: true, level: true, clear: true }]);

describe("a printed note beside a line with a drawing close under it", () => {
  it("is printed whole past the drawing, however far under the line that is", async () => {
    expect(await atGaps(leftHalf, 72)).toEqual(placed);
  });

  it("is printed whole before the drawing where the page's left half is the empty one", async () => {
    expect(await atGaps(rightHalf, 324)).toEqual(placed);
  });

  it("takes the open room beside the drawing on one line, not the page's narrow edge on five", async () => {
    for (const gap of [7, 8, 12]) {
      const n = await printed(leftHalf(gap), SHORT);
      if (typeof n === "string") throw new Error(n);
      expect({ gap, lines: [...n.drawing.matchAll(/\bTj\b/gu)].length }).toEqual({ gap, lines: 1 });
    }
  });
});
