// The words of a table's cells are judged on the fill the table's style gives a cell that has none of its own, and on
// what is behind the table where neither gives one: a save that colours words so that they are hard to read there gets
// the `cell text` entry that mends them. A style the file does not hold, or a gradient, is judged on nothing.
import type { PartName } from "@agentic-office/types";
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TABLE = / content · table 4 × 3 · /u;

/** A new deck whose slide 2 holds a table of four rows with no fill or colour of its cells' own. */
async function floats(): Promise<string> {
  const file = written("Floats.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const rows = ["Float | Cord | Paint", "Cork | Hemp | Red", "Glass | Cotton | Green", "Balsa | Nylon | White"];
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    ['# slide · layout "Title and Content"', "title: Floats", "content:", ...rows.map((l) => `  | ${l} |`), ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

const linesOf = (file: string): string[] => readFileSync(slidePath(file, 2), "utf8").split("\n");
const flagsOf = (file: string): string[] => linesOf(file).filter((l) => l.includes("⚑"));
const deckSays = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "deck.md"), "utf8").split("\n").filter((l) => /hard to read/u.test(l));
/** The save's answer after the facts of the table's line are changed. */
async function saved(file: string, to: (line: string) => string): Promise<string> {
  edit(file, 2, TABLE, to);
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  return text;
}

it("names a row whose words are given a colour near the fill its table's style gives it", async () => {
  const file = await floats();
  expect({ flags: flagsOf(file), deck: deckSays(file) }).toEqual({ flags: [], deck: [] });
  const text = await saved(file, (l) => `${l} · cell text row 2 A6A6A6`);
  const flags = flagsOf(file);
  expect(flags).toHaveLength(1);
  expect(flags[0]).toMatch(
    /^ {2}⚑ the words of row 2 \(A6A6A6 on FFFFFF, 2\.4 to 1\) are hard to read on their fill, .*: write `cell text row 2 tx1` in its line$/u,
  );
  expect(text).toContain(flags[0]?.trim());
  expect(deckSays(file).join("\n")).toMatch(/: table cells A6A6A6 on FFFFFF \(2\.4 to 1\) on slide 2\. /u);
  await saved(file, (l) => `${l} · cell text row 2 tx1`);
  expect({ flags: flagsOf(file), deck: deckSays(file) }).toEqual({ flags: [], deck: [] });
});

it("names a header row whose words are made white on the pale band its table's style gives it", async () => {
  const file = await floats();
  await saved(file, (l) => `${l} · cell text row 1 FFFFFF`);
  const flags = flagsOf(file);
  expect(flags).toHaveLength(1);
  expect(flags[0]).toMatch(/ the words of row 1 \(FFFFFF on [0-9A-F]{6}, 1\.\d to 1\) are hard to read on their fill, .*: write `cell text row 1 tx1` in its line$/u);
});

it("judges cells with no fill on what the slide draws behind the table", async () => {
  const file = await floats();
  await saved(file, (l) => `${l} · cell fills row 3 none, row 4 none`);
  expect(flagsOf(file)).toEqual([]);
  await saved(file, (l) => `${l} · cell text row 3 F2F2F2`);
  const flags = flagsOf(file);
  expect(flags).toHaveLength(1);
  expect(flags[0]).toMatch(/ the words of row 3 \(F2F2F2 on FFFFFF, 1\.1 to 1\) are hard to read on what is behind them, .*: write `cell text row 3 tx1` in its line$/u);
});

const [SLIDE, STYLES] = ["/ppt/slides/slide2.xml" as PartName, "/ppt/tableStyles.xml" as PartName];

/** The deck with a part rewritten, open anew. */
async function reopened(file: string, part: PartName, to: (xml: string) => string): Promise<void> {
  await ao("close", file);
  writeFileSync(file, partsRewritten(readFileSync(file), () => [part], to));
  expect((await ao("open", file)).exit).toBe(0);
}

it("names a row whose fill is taken off its table on a dark slide, where its words are the table's dark ones", async () => {
  const file = await floats();
  const dark = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="14213D"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>';
  await reopened(file, SLIDE, (xml) => xml.replace(/<p:cSld\b[^>]*>/u, (m) => m + dark));
  const ofCells = (): string[] => flagsOf(file).filter((l) => l.includes("the words of "));
  expect(ofCells()).toEqual([]);
  await saved(file, (l) => `${l} · cell fills row 3 none`);
  const flags = ofCells();
  expect(flags).toHaveLength(1);
  expect(flags[0]).toMatch(/ the words of row 3 \([0-9A-F]{6} on 14213D, 1\.\d to 1\) are hard to read on what is behind them, .*: write `cell text row 3 bg1` in its line$/u);
});

it.each([
  ["a gradient", STYLES, (xml: string) => xml.replace(/(<a:wholeTbl>.*?<a:fill>).*?(<\/a:fill>)/su, `$1<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="EEEEEE"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>$2`)],
  ["a style the file does not hold", SLIDE, (xml: string) => xml.replace(/(<a:tableStyleId>)[^<]*/u, "$1{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}")],
])("says nothing of words on %s", async (_, part, to) => {
  const file = await floats();
  await reopened(file, part, to);
  await saved(file, (l) => `${l} · cell text row 3 F2F2F2`);
  expect({ flags: flagsOf(file), deck: deckSays(file) }).toEqual({ flags: [], deck: [] });
});

it("judges no header words by a style the file does not hold, which may well draw them light, and a body row's as before", async () => {
  const file = await floats();
  await reopened(file, SLIDE, (xml) => xml.replace(/(<a:tableStyleId>)[^<]*/u, "$1{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"));
  await saved(file, (l) => `${l} · cell fills row 1 14213D, row 3 14213D`);
  expect(flagsOf(file).map((l) => /the words of (row \d+)[^,]*, [^,]*\) are/u.exec(l)?.[1])).toEqual(["row 3"]);
});

it("gives a table that came so no ⚑, and names its cells in deck.md", async () => {
  const file = await floats();
  await saved(file, (l) => `${l} · cell text row 2 A6A6A6`);
  const came = copied(file, "Floats came.pptx");
  await ao("open", came);
  expect(flagsOf(came)).toEqual([]);
  expect(deckSays(came)).toHaveLength(1);
});
