// A mark keeps clear of the page's edge and of its text. A printed note stays where a printer prints: macOS's generic
// printer leaves 16.6 pt of a Letter page's sides and 18.6 pt of its top and foot unprinted (ImageableArea in
// PrintCore's Generic.ppd), so a margin too narrow for a note outside that holds none, and the save says so. An icon
// keeps 6 pt, as much as a printed note keeps, from the words beside it at the size a viewer draws it: PDFKit draws a
// sticky note's icon 24 pt square from its /Rect's top left corner.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, boxAnchors, letterPage, printedNotes, type Box } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** Where the generic printer prints on Letter, in the page's space: [x0 y0 x1 y1]. */
const PRINTABLE: Box = [16.6, 18.6, 595.4, 773.4];
const within = (r: Box): boolean =>
  r[0] >= PRINTABLE[0] && r[1] >= PRINTABLE[1] && r[2] <= PRINTABLE[2] && r[3] <= PRINTABLE[3];

/** A shaded bar across a Letter page with a heading on it, leaving `margin` points free at each side of its line. */
const barred = (margin: number): Uint8Array =>
  letterPage([
    `0.85 g ${margin} 690 ${612 - 2 * margin} 24 re f`,
    "0 g BT /F1 10 Tf 200 698 Td (Quarterly figures) Tj ET",
  ]);

it("prints a note only where a printer prints, and says so when a margin is too narrow for it", async () => {
  for (const margin of [40, 64]) {
    const file = written("Figures.pdf", barred(margin));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    addNotes(file, ['printed on page 1 "Quarterly figures": Seen.']);
    const said = (await runAo(["save", file], {})).text;
    const notes = printedNotes(file);
    expect({
      margin,
      // A note the save wrote sits inside the printable area; one it could not is named as not written.
      inside: notes.every((n) => within(n.rect)),
      told: notes.length === 1 || /Not written:[\s\S]*notes\.md line/u.test(said),
    }).toEqual({ margin, inside: true, told: true });
    // A margin wide enough holds the note.
    if (margin === 64) expect(notes.length).toBe(1);
  }
});

const SIZE = 10;
/** Helvetica's reach above and below its baseline (its AFM's cap height and descender, in thousandths of its size). */
const UP = (718 * SIZE) / 1000;
const DOWN = (207 * SIZE) / 1000;
/** Five long lines down the page; the middle one starts with a black box where its first words were blacked out. */
const BASELINES = [700, 686, 672, 658, 644];
const LONG =
  "the borough council will hear the appeal at its next sitting and write to each party with";
const blacked = (): Uint8Array =>
  letterPage([
    ...BASELINES.map(
      (y, i) => `0 g BT /F1 ${SIZE} Tf ${i === 2 ? 100 : 72} ${y} Td (${LONG}) Tj ET`,
    ),
    "0 g 72 669 24 12 re f",
  ]);

/** The gap between two boxes [x0 y0 x1 y1], 0 when they touch or overlap. */
const gap = (a: Box, b: Box): number =>
  Math.hypot(Math.max(0, b[0] - a[2], a[0] - b[2]), Math.max(0, b[1] - a[3], a[1] - b[3]));

it("keeps an icon 6 pt from the words beside it, at the size PDFKit draws it", async () => {
  const file = written("Appeal.pdf", blacked());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const [box] = boxAnchors(file, 1);
  addNotes(file, [`on {${box ?? ""}}: Ask what was blacked out here.`]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const rect = /\/Subtype\s*\/Text\b[\s\S]*?\/Rect\s*\[([^\]]+)\]/u
    .exec(readFileSync(file, "latin1"))?.[1]
    ?.trim()
    .split(/\s+/u)
    .map(Number);
  const [x0 = 0, , , y1 = 0] = rect ?? [];
  const drawn: Box = [x0, y1 - 24, x0 + 24, y1];
  // Each line's words, from where they start to the line's end, as far as the page's right margin.
  const words = BASELINES.map((y, i): Box => [i === 2 ? 100 : 72, y - DOWN, 540, y + UP]);
  expect({
    icon: rect !== undefined,
    nearest: Math.min(...words.map((w) => gap(drawn, w))) >= 6 - 0.01,
  }).toEqual({ icon: true, nearest: true });
});
