// A table's column narrower than a word in it breaks the word inside itself. A save names the column, the word and the
// width the word needs, with what to write on the table's line for every word to stay whole, and that line does it. ao's
// own columns for a new table keep each word whole, at a smaller text size where the words need one.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck whose slide 2 is these lines under its title, saved: the file and the receipt. */
async function saved(name: string, lines: readonly string[]): Promise<{ file: string; text: string }> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const slide = ['# slide · layout "Title Only"', "title: Flower beds", ...lines, ""];
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), slide.join("\n"));
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  return { file, text: s.text };
}

const FIVE = [
  "  | Chrysanthemums | Delphiniums | Snapdragons | Honeysuckle | Rhododendrons |",
  "  | March | April | May | June | July |",
];
const TABLE = / table \d/u;
const BROKEN = /inside the word/u;
/** What the ⚑ says to write on the table's line, its facts in order. */
const asked = (text: string): string[] =>
  [...(/⚑ column [^\n]*? in(?: wide)?: ([^\n]*) on the table's line/u.exec(text)?.[1] ?? "").matchAll(/`([^`]+)`/gu)].map(
    (m) => m[1] ?? "",
  );
/** The table's line with each fact in place of its own of the kind, or at its end. */
const withFacts = (line: string, facts: readonly string[]): string =>
  facts.reduce((l, f) => {
    const own = f.startsWith("widths ") ? / · widths [^·]* in\b/u : / · text [\d.]+ pt/u;
    return own.test(l) ? l.replace(own, ` · ${f}`) : `${l} · ${f}`;
  }, line);

it("names the word a typed width breaks and the widths that keep it whole, which do", async () => {
  const { file, text } = await saved("beds one.pptx", [
    "table · x 1.00 y 3.00 w 5.00 h 1.20 · widths 0.60, 4.40 in",
    "  | Chrysanthemums | Bed |",
    "  | March | Wall |",
  ]);
  expect(text).toMatch(
    /⚑ column 1 breaks "Chrysanthemums" inside the word, which needs a column (\d\.\d\d) in wide: `widths \1, \d\.\d\d in` on the table's line keeps every word whole$/mu,
  );
  expect(text).not.toMatch(/"Chrysanthemums" takes/u);
  const [widths = ""] = asked(text);
  const [a, b] = [...widths.matchAll(/\d\.\d\d/gu)].map((m) => Number(m[0]));
  expect((a ?? 0) + (b ?? 0)).toBeCloseTo(5);
  edit(file, 2, TABLE, (l) => withFacts(l, [widths]));
  const now = await ao("save", file);
  expect(now.text).toContain(`columns set to ${widths.slice("widths ".length)}`);
  expect(now.text).not.toMatch(BROKEN);
});

it("breaks no word in the columns it chooses itself", async () => {
  const { text } = await saved("beds two.pptx", [
    "table · x 1.00 y 3.00 w 9.00 h 1.20",
    "  | Chrysanthemums | Delphiniums | Snapdragons | Work |",
    "  | March | April | May | Lift the old clumps, split them by hand and set the outer pieces a foot apart by the wall |",
  ]);
  expect(text).not.toMatch(/"(?:Chrysanthemums|Delphiniums|Snapdragons)" takes 2 lines/u);
  expect(text).not.toMatch(BROKEN);
});

it("sets a new table's text smaller where its words need it to stand side by side, and says so", async () => {
  const { file, text } = await saved("beds three.pptx", ["table · x 1.00 y 3.00 w 7.00 h 1.20", ...FIVE]);
  const pt = /its text at (\d\d) pt, as a larger size breaks a word inside its column/u.exec(text)?.[1];
  expect(Number(pt)).toBeGreaterThanOrEqual(12);
  expect(Number(pt)).toBeLessThan(18);
  expect(text).not.toMatch(BROKEN);
  edit(file, 2, TABLE, (l) => {
    expect(l).toContain(` · text ${pt} pt · `);
    return withFacts(l, ["text 18 pt"]);
  });
  const larger = (await ao("save", file)).text;
  expect(larger).toMatch(/⚑ column 1 breaks "Chrysanthemums" inside the word/u);
});

it("names a smaller size with widths where the piece beside the table leaves it no room", async () => {
  const { file, text } = await saved("beds four.pptx", [
    "table · x 1.00 y 3.00 w 7.00 h 1.20 · text 18 pt",
    ...FIVE,
    "text box · x 8.20 y 3.00 w 2.50 h 1.20: Along the wall",
  ]);
  const facts = asked(text);
  expect(facts).toEqual([expect.stringMatching(/^text \d\d pt$/u), expect.stringMatching(/^widths /u)]);
  edit(file, 2, TABLE, (l) => withFacts(l, facts));
  const now = await ao("save", file);
  expect(now.exit).toBe(0);
  expect(now.text).not.toMatch(BROKEN);
});

it("asks for a wider table or a second slide where no size a room reads keeps them whole", async () => {
  const { text } = await saved("beds five.pptx", [
    "table · x 1.00 y 3.00 w 3.50 h 1.20",
    ...FIVE,
    "text box · x 4.70 y 3.00 w 2.50 h 1.20: Along the wall",
  ]);
  expect(text).toMatch(
    /: no text size of 12 pt or more keeps every word whole in 3\.50 in: a wider table does, or its columns on two slides$/mu,
  );
});

it("names no word of a column the deck came with", async () => {
  const { file: made } = await saved("beds six.pptx", [
    "table · x 1.00 y 3.00 w 5.00 h 1.20 · widths 0.60, 4.40 in",
    "  | Chrysanthemums | Bed |",
    "  | March | Wall |",
  ]);
  const file = copied(made, "beds seven.pptx");
  await ao("open", file);
  edit(file, 2, / Wall /u, (l) => l.replace(" Wall ", " Gate "));
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  expect(text).not.toMatch(BROKEN);
});
