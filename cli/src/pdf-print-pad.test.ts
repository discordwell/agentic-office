// A printed note's box leaves a few points around its text, so a viewer that draws the box's text again inset from its
// edge, as Preview does, still shows the last line's descenders and the first line's capitals whole.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** Helvetica's reach above and below the baseline, as shares of the size: its capitals' and parentheses' and its g's. */
const ABOVE = 0.74;
const BELOW = 0.21;
/** The least room the box leaves around its text, in points. */
const ROOM = 1.5;

it("leaves room around a printed note's text on every side of its box", async () => {
  const file = written(
    "Greenhouse.pdf",
    letterPage(["0 g BT /F1 10 Tf 72 700 Td (Bench 12 is let from spring.) Tj ET"]),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [
    'printed on page 1 "Bench 12": Gate key: ask the shop, giving your bench number (bring ID).',
  ]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const [note] = printedNotes(file);
  if (note === undefined) throw new Error("no printed note");
  const lines = [...note.drawing.matchAll(/1 0 0 1 ([\d.-]+) ([\d.-]+) Tm/gu)].map((m) => ({
    x: Number(m[1]),
    y: Number(m[2]),
  }));
  const [, , w, h] = note.bbox;
  const lowest = Math.min(...lines.map((l) => l.y)) - BELOW * note.size;
  const highest = Math.max(...lines.map((l) => l.y)) + ABOVE * note.size;
  expect({
    foot: lowest >= ROOM,
    head: h - highest >= ROOM,
    left: Math.min(...lines.map((l) => l.x)) >= ROOM,
    inside: w > 0,
  }).toEqual({ foot: true, head: true, left: true, inside: true });
});
