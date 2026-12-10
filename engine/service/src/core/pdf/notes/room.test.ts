// Where a note sits on a page: a printed note never covers part of its own black box drawn as thin strips, or a
// table's grid lines; it stays level with its own line, in small type in the margin before it leaves the line; and a
// note for the place where words were taken out sits at that place, not on the line above it.
import type { Rect } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { pathObject, type TextRun } from "../read/testing/engine.ts";
import { onePage, overlaps, written } from "./testing/written.ts";

const NOTE = "Kept back under rule 4 of the records act";
/** A line of 106 characters from x 40: at 10 points it reaches x 570, so neither margin holds a box. */
const across = (baseline: number): TextRun => ({
  text: "A line of the page that runs across the whole of its width, from one edge of the column to the other one.",
  x: 40,
  baseline,
});
const level = (a: Rect, b: Rect): boolean => a.top < b.bottom && b.top < a.bottom;

describe("a printed note about a black box drawn as thin strips", () => {
  test("covers none of it: sits beside it, level with it, or wholly inside it", async () => {
    const strips = Array.from({ length: 80 }, (_, k) =>
      pathObject(k, { x0: 130 + 2.4 * k, top: 106, x1: 132.4 + 2.4 * k, bottom: 118 }, "#000000"),
    );
    const { doc, model } = await onePage({
      runs: [across(95), { text: "Home address", x: 40, baseline: 115 }, across(140)],
      objects: strips,
    });
    const box = model.pages[0]?.darkBoxes[0];
    if (box === undefined) throw new Error("the strips were not read as one box");
    const { notes } = written(doc, model, [{ note: NOTE, field: box.anchor, printed: true }]);
    const note = notes.get(1)?.rect;
    if (note === undefined) throw new Error("no note");
    const b = box.rect;
    const inside =
      note.x0 >= b.x0 && note.x1 <= b.x1 && note.top >= b.top && note.bottom <= b.bottom;
    expect(inside || (!overlaps(note, b) && level(note, b))).toBe(true);
  });
});

/** A table of three rows 14 points high, its grid drawn as lines 1 point thick, between two lines across the page. */
function table(): { runs: TextRun[]; lines: Rect[] } {
  const lines = [
    ...[90, 104, 118, 132].map((y) => ({ x0: 54, top: y - 0.5, x1: 558, bottom: y + 0.5 })),
    ...[54, 130, 380, 558].map((x) => ({ x0: x - 0.5, top: 90, x1: x + 0.5, bottom: 132 })),
  ];
  const runs: TextRun[] = [
    across(70),
    { text: "Name", x: 58, baseline: 101 },
    { text: "Jo Smith", x: 134, baseline: 101 },
    { text: "Phone", x: 58, baseline: 115 },
    { text: "Contacted by an officer", x: 384, baseline: 115 },
    { text: "Statement", x: 58, baseline: 129 },
    { text: "Typed and signed, attached", x: 134, baseline: 129 },
    across(160),
  ];
  return { runs, lines };
}

describe("a printed note about a black box in a table's row", () => {
  test("stays inside the box's own cell and crosses no grid line", async () => {
    const { runs, lines } = table();
    const box = { x0: 134, top: 106, x1: 190, bottom: 116 };
    const { doc, model } = await onePage({
      runs,
      objects: [
        ...lines.map((r, k) => pathObject(k, r, null, "#000000")),
        pathObject(lines.length, box, "#000000"),
      ],
    });
    const anchor = model.pages[0]?.darkBoxes[0]?.anchor ?? "";
    const { notes } = written(doc, model, [{ note: NOTE, field: anchor, printed: true }]);
    const note = notes.get(1)?.rect;
    if (note === undefined) throw new Error("no note");
    expect(lines.filter((l) => overlaps(l, note))).toEqual([]);
    // The cell right of "Phone": between the grid's lines at x 130 and 380, y 104 and 118.
    expect(note.x0 >= 130 && note.x1 <= 380 && note.top >= 104 && note.bottom <= 118).toBe(true);
  });
});

describe("a printed note whose row is full and whose page margin only small type fits", () => {
  test("sits level with its line in the margin in small type before it leaves its line", async () => {
    const full = (baseline: number): TextRun => ({
      text: "Every line of this page is full across its width, so that the text reaches the right margin's edge.",
      x: 40,
      baseline,
    });
    // Lines end near x 535, leaving a right margin that holds only 6-point text; under the second line, 40 points are
    // free.
    const { doc, model } = await onePage({ runs: [full(100), full(114), full(170)] });
    const { notes } = written(doc, model, [
      { note: NOTE, at: { text: "reaches the right", page: "1", occurrence: 2 }, printed: true },
    ]);
    const note = notes.get(1);
    const text = model.pages[0]?.lines[1]?.rect;
    if (note === undefined || text === undefined) throw new Error("no note");
    expect(note.rect.x0).toBeGreaterThanOrEqual(text.x1);
    expect(level(note.rect, text)).toBe(true);
  });
});

describe("a note that marks the place after words that end their line", () => {
  test("has an insert icon just after the words, level with the gap to the next line", async () => {
    const { doc, model } = await onePage({
      runs: [
        { text: "The first line ends here.", x: 72, baseline: 100 },
        { text: "Short.", x: 72, baseline: 120 },
      ],
    });
    const [first, second] = model.pages[0]?.lines ?? [];
    if (first === undefined || second === undefined) throw new Error("no lines");
    const { notes } = written(doc, model, [
      {
        note: "A sentence was taken out here.",
        at: { text: "ends here.", page: "1" },
        after: true,
      },
    ]);
    const icon = notes.get(1);
    if (icon === undefined) throw new Error("no note");
    expect(icon.name).toBe("Insert");
    const middle = (icon.rect.top + icon.rect.bottom) / 2;
    expect(middle).toBeGreaterThanOrEqual(first.rect.bottom);
    expect(middle).toBeLessThanOrEqual(second.rect.top);
    expect(icon.rect.x0 - first.rect.x1).toBeGreaterThanOrEqual(0);
    expect(icon.rect.x0 - first.rect.x1).toBeLessThan(12);
  });

  test("between long lines set closer than an icon is tall, has it just after the words on their line", async () => {
    const long = "A long line of the list that runs on to the right edge of its column.";
    const { doc, model } = await onePage({
      runs: [
        { text: long, x: 72, baseline: 100, size: 15 },
        { text: "The second item ends here.", x: 72, baseline: 119.2, size: 15 },
        { text: long, x: 72, baseline: 138.4, size: 15 },
      ],
    });
    const words = model.pages[0]?.lines[1]?.rect;
    if (words === undefined) throw new Error("no line");
    const { notes } = written(doc, model, [
      { note: "An item was taken out here.", at: { text: "ends here.", page: "1" }, after: true },
    ]);
    const icon = notes.get(1);
    if (icon === undefined) throw new Error("no note");
    expect(icon.name).toBe("Insert");
    expect(level(icon.rect, words)).toBe(true);
    expect(icon.rect.x0 - words.x1).toBeGreaterThanOrEqual(0);
    expect(icon.rect.x0 - words.x1).toBeLessThan(12);
  });
});
