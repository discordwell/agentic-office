// A row or cell of a table that a save fills in a colour its words are hard to read on has a ⚑ with the `cell text`
// entry that mends it, beside the entries its line has; deck.md names such cells of the deck, a save's or not. A table
// that came so has no ⚑, and one whose words read on its fills is named nowhere.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TABLE = / content · table 4 × 3 · /u;

/** A new deck whose slide 2 holds a table of four rows of dark words, two of them on no fill of their own. */
async function lanterns(): Promise<string> {
  const file = written("Lanterns.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const rows = ["Lantern | Wick | Glaze", "Pewter | Braided | Clear", "Enamel | Woven | Amber", "Copper | Plaited | Clear"];
  const lines = rows.map((l) => `  | ${l} |`);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    ['# slide · layout "Title and Content"', "title: Lanterns", "content:", ...lines, ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

const linesOf = (file: string): string[] => readFileSync(slidePath(file, 2), "utf8").split("\n");
const flagsOf = (file: string): string[] => linesOf(file).filter((l) => l.includes("⚑"));
const deckSays = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "deck.md"), "utf8").split("\n").filter((l) => /hard to read/u.test(l));
/** The anchor of the cell that holds `words`, as an entry of the table's line names it. */
const cell = (file: string, words: string): string =>
  linesOf(file).map((l) => new RegExp(`(\\{[a-z0-9]+\\}) ${words} \\|`, "u").exec(l)?.[1]).find((a) => a !== undefined) ?? "";
/** The save's answer after the facts of the table's line are changed. */
async function saved(file: string, to: (line: string) => string): Promise<string> {
  edit(file, 2, TABLE, to);
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  return text;
}

it("names a row filled dark under dark words, with the entry that turns its words light", async () => {
  const file = await lanterns();
  const text = await saved(file, (l) => `${l} · cell fills row 3 1F3A5F`);
  const flags = flagsOf(file);
  expect(flags).toHaveLength(1);
  expect(flags[0]).toMatch(
    /^ {2}⚑ the words of row 3 \([0-9A-F]{6} on 1F3A5F, 1\.\d to 1\) are hard to read on their fill, .*: write `cell text row 3 bg1` in its line$/u,
  );
  expect(text).toContain(flags[0]?.trim());
  expect(deckSays(file).join("\n")).toMatch(/: table cells [0-9A-F]{6} on 1F3A5F \(1\.\d to 1\) on slide 2\. /u);
  await saved(file, (l) => `${l} · cell text row 3 bg1`);
  expect({ flags: flagsOf(file), deck: deckSays(file) }).toEqual({ flags: [], deck: [] });
});

it("names each cell of its own fill, beside the colours the line gives other cells", async () => {
  const file = await lanterns();
  const [enamel, pewter] = [cell(file, "Enamel"), cell(file, "Pewter")];
  await saved(file, (l) => `${l} · cell fills ${enamel} 1F3A5F · cell text ${pewter} 7A2E1D`);
  expect(flagsOf(file).map((l) => /write `([^`]*)`/u.exec(l)?.[1])).toEqual([`cell text ${pewter} 7A2E1D, ${enamel} bg1`]);
});

it("names no words that read on their fill, and gives a table that came so no ⚑", async () => {
  const file = await lanterns();
  await saved(file, (l) => `${l} · cell fills row 2 F4E3C1, row 3 1F3A5F · cell text row 3 bg1`);
  expect({ flags: flagsOf(file), deck: deckSays(file) }).toEqual({ flags: [], deck: [] });
  await saved(file, (l) => l.replace("row 2 F4E3C1", "row 2 1F3A5F"));
  expect(flagsOf(file)).toHaveLength(1);
  const came = copied(file, "Lanterns came.pptx");
  await ao("open", came);
  expect(flagsOf(came)).toEqual([]);
  expect(deckSays(came)).toHaveLength(1);
});
