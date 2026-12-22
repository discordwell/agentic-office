// A label that runs up the side of a deck's box or table cell: a word the box breaks inside itself keeps its ⚑ while it
// stands, one with less than a letter to spare is named once by the save that wrote it, each with the h that gives it room, and upright
// cells do not make a table taller than it is.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { withPart } from "./testing/book-part.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const SLIDE = "ppt/slides/slide1.xml";
/** A deck of one slide with this piece, the first `from` of its XML written as `to`, opened. */
async function opened(piece: GPiece, from: string, to: string): Promise<string> {
  const bytes = smallDeck("Tide work", [{ layout: "Title Only", pieces: [titleOf("Tide work"), piece] }]);
  const file = written("Tides.pptx", withPart(bytes, SLIDE, from, to));
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}
/** A label of 14 pt Calibri up the side of a box half an inch wide and `h` inches high. */
const labelled = (text: string, h: number): Promise<string> =>
  opened(
    { kind: "shape", name: "Side", textBox: true, box: box(1, 1.5, 0.5, h), body: { wrap: "none", paras: [{ runs: [{ text, size: 14 }] }] } },
    ' wrap="none"',
    ' wrap="square" vert="vert270"',
  );

const upright = (file: string): string[] =>
  readFileSync(slidePath(file, 1), "utf8").split("\n").flatMap((l) => (/⚑ .*upright/u.test(l) ? [l.trim()] : []));

/** One line of the slide rewritten by `to` and saved: its ⚑ lines on upright words, and what the receipt says. */
async function saved(file: string, find: RegExp, to: (line: string) => string) {
  edit(file, 1, find, to);
  const said = await ao("save", file);
  expect(said.exit).toBe(0);
  return { flags: upright(file), text: said.text };
}
const reworded = (words: string) => (l: string): string => l.replace(/\w+$/u, words);
const NEW = "Faults new since ao open";
const BROKEN =
  '⚑ "Wednesday" breaks "Wednesday" inside the word, which is longer than its upright box: give it a larger h, a smaller `text N pt`, or a shorter word; `h 1.24` keeps it whole';
const TIGHT =
  '⚑ "Wednesday" has less than a letter to spare along its upright box, and PowerPoint may break its last letter off: `h 1.24` gives it room';

describe("an upright label", () => {
  it("is named where a save's word breaks in its box, until the h named holds it", async () => {
    const file = await labelled("Tides", 0.9);
    expect(upright(file)).toEqual([]);
    const cut = await saved(file, /Tides$/u, reworded("Wednesday"));
    expect(cut.flags).toEqual([BROKEN]);
    expect(cut.text).toContain(`text box: ${BROKEN}`);
    const held = await ao("close", file);
    expect(held.text).toMatch(/text box "Wednesday": its word "Wednesday" is broken over two lines\. In \S+ line \d+ write `h 1\.24` for `h 0\.90`, which keeps it whole; else /u);
    const mended = await saved(file, /Wednesday$/u, (l) => l.replace("h 0.90", "h 1.24"));
    expect(mended.flags).toEqual([]);
    expect(mended.text).not.toContain(NEW);
  });

  it("is named once where a save's word has less than a letter to spare", async () => {
    const file = await labelled("Tides", 1.16);
    const tight = await saved(file, /Tides$/u, reworded("Wednesday"));
    expect(tight.flags).toEqual([TIGHT]);
    expect(tight.text).toContain(TIGHT);
    expect((await saved(file, /Wednesday$/u, (l) => l.replace("x 1.00", "x 1.20"))).flags).toEqual([]);
    expect((await saved(file, /Wednesday$/u, (l) => l.replace("h 1.16", "h 1.14"))).flags).toEqual([TIGHT]);
  });

  it("is no fault of a save that found it so", async () => {
    const tight = await labelled("Wednesday", 1.16);
    expect((await saved(tight, /Wednesday$/u, (l) => l.replace("x 1.00", "x 1.20"))).flags).toEqual([]);
    const cut = await labelled("Wednesday", 0.9);
    expect(upright(cut)).toEqual([BROKEN]);
    const moved = await saved(cut, /Wednesday$/u, (l) => l.replace("x 1.00", "x 1.20"));
    expect({ flags: moved.flags, new: moved.text.includes(NEW) }).toEqual({ flags: [BROKEN], new: false });
  });

  it("is not named with a letter's room, nor where a second line has its place across the box", async () => {
    const file = await labelled("Tides", 1.24);
    expect((await saved(file, /Tides$/u, reworded("Wednesday"))).flags).toEqual([]);
  });
});

describe("a table's upright cells", () => {
  /** A table of two columns `w` wide with its first cell turned, its foot at `y` + `h`. */
  const table = (first: string, y: number, w: number, h: number): Promise<string> =>
    opened(
      { kind: "table", name: "Week", box: box(1, y, w, h), rows: [[first, "Net loft"], ["Boats", "Slip"]] },
      "<a:tcPr/>",
      '<a:tcPr vert="vert270"/>',
    );

  it("are named by their column, with the h of the table that holds them", async () => {
    const file = await table("Tides", 1.5, 3, 1.6);
    const cut = await saved(file, /Tides/u, (l) => l.replace("Tides", "Wednesday"));
    expect(cut.flags).toEqual([
      '⚑ column 1 breaks "Wednesday" inside the word, which is longer than its upright cell: give it a larger h, a smaller `text N pt`, or a shorter word; `h 3.11` keeps it whole',
    ]);
    expect((await saved(file, /^\{\w+\} table/u, (l) => l.replace("h 1.60", "h 3.11"))).flags).toEqual([]);
  });

  it("do not make their row taller, as words that lie level do", async () => {
    const file = await table("Low tide at six or ten", 6.3, 4, 1.2);
    expect(readFileSync(slidePath(file, 1), "utf8")).not.toMatch(/foot runs|upright/u);
  });

  it("ask no width of their column for a word that has its room along them", async () => {
    const file = await table("Chrysanthemums", 1.5, 1.4, 4.4);
    // "Boats" under it does: the width it needs is its own.
    expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(/⚑ column 1 breaks "Boats" inside the word, which needs a column 0\.85 in wide/u);
  });
});
