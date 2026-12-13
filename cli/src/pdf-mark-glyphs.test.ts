// A mark covers the quoted characters: each is placed by its own glyph, as its font's widths set it, not by an even
// share of its run of text, so in a proportional font a mark after wide letters neither starts nor stops mid-word.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** Helvetica's advance widths, in thousandths of the size (its AFM), for the characters the line holds. */
const WIDTH: Readonly<Record<string, number>> = { W: 944, M: 833, i: 222, l: 222, " ": 278 };
const SIZE = 12;
const LEFT = 72;
const BASE = 700;
/** Wide capitals, then narrow letters: an even share of the line puts the narrow word well left of where it is. */
const LINE = "WWMMWW MWWM illil";
const QUOTE = "illil";

/** Where the quoted characters run in the page's space, from their advance widths. */
function quoteAt(): { x0: number; x1: number } {
  const at = LINE.indexOf(QUOTE);
  const width = (s: string): number =>
    [...s].reduce((sum, c) => sum + (WIDTH[c] ?? 0), 0) * (SIZE / 1000);
  const x0 = LEFT + width(LINE.slice(0, at));
  return { x0, x1: x0 + width(QUOTE) };
}

/** Each highlight's quads in the saved file, as their left and right ends. */
function quads(file: string): { x0: number; x1: number }[] {
  const body = /\/Subtype\s*\/Highlight\b[\s\S]*?endobj/u.exec(readFileSync(file, "latin1"))?.[0];
  const q = (/\/QuadPoints\s*\[([^\]]*)\]/u.exec(body ?? "")?.[1] ?? "").trim().split(/\s+/u);
  const n = q.map(Number);
  const out = [];
  for (let i = 0; i + 7 < n.length; i += 8) {
    const xs = [n[i], n[i + 2], n[i + 4], n[i + 6]].map((v) => v ?? 0);
    out.push({ x0: Math.min(...xs), x1: Math.max(...xs) });
  }
  return out;
}

/** A glyph's ink sits a little inside its advance: a mark's end may fall this far within the quote's. */
const INSIDE = 1.5;

it("covers the quoted characters' own glyphs in a proportional font, not a share of the line", async () => {
  const file = written(
    "Wide.pdf",
    letterPage([`0 g BT /F1 ${SIZE} Tf ${LEFT} ${BASE} Td (${LINE}) Tj ET`]),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [`on page 1 "${QUOTE}": Check these letters.`]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const want = quoteAt();
  const got = quads(file);
  expect(got).toHaveLength(1);
  const q = got[0] ?? { x0: 0, x1: 0 };
  expect({
    starts: q.x0 >= want.x0 - 0.5 && q.x0 <= want.x0 + INSIDE,
    ends: q.x1 <= want.x1 + 0.5 && q.x1 >= want.x1 - INSIDE,
  }).toEqual({ starts: true, ends: true });
});
