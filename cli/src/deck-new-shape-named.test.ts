// A new shape is a line in the form a standing one is shown in, `rectangle · x … y … w … h …: Taken`, on a slide that
// stands and on a new one, though no slide shows a shape of its kind; and arrows that join new boxes in a chain all go
// in with the save that makes the boxes, each box named by its words.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { chartOpened, connectorsIn, lineIn, step } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const CHAIN = [
  "rectangle · x 1.00 y 2.50 w 2.50 h 1.00: Carded",
  "rounded rectangle · x 5.00 y 2.50 w 2.50 h 1.00 · fill 1F4E79: Felted",
  "oval · x 9.00 y 2.50 w 2.50 h 1.00 · words 7A3B12 on FBE9D7 · text 16 pt: Rolled",
  'arrow from "Carded" to "Felted"',
  'arrow from "Felted" to "Rolled": by noon',
].join("\n");

/** What each of the chain's lines is in the file read anew. */
const chainIn = async (file: string, n: number): Promise<string[]> =>
  (await reread(file, n)).split("\n").filter((l) => /: (?:Carded|Felted|Rolled|by noon)$| arrow from /u.test(l));

it("makes shapes by the names a slide's lines have, and the arrows that chain them, in one save", async () => {
  const file = await chartOpened([]);
  pieceAdded(file, 1, CHAIN);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/Not written|@(?:piece|new|name)/u);
  expect(text).toContain('an arrow added from "Felted" to "Rolled", with "by noon" beside it');
  expect(exit).toBe(0);
  const lines = await chainIn(file, 1);
  expect(lines).toHaveLength(6);
  expect(lines[0]).toMatch(/\} rectangle · x 1\.00 y 2\.50 w 2\.50 h 1\.00 · fits .*centered.*: Carded$/u);
  // Words on a dark fill the line gives are in the colour that reads there.
  expect(lines[1]).toMatch(/\} rounded rectangle · .*words bg1 on 1F4E79.*: Felted$/u);
  expect(lines[2]).toMatch(/\} oval · .*text 16 pt.*words 7A3B12 on FBE9D7.*: Rolled$/u);
  expect(connectorsIn(file)).toHaveLength(2);
  expect(deckPart(file, "/ppt/slides/slide1.xml")).toContain('prst="ellipse"');
});

it("makes them on a new slide too", async () => {
  const file = await chartOpened([]);
  writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `# slide · layout "Title Only"\ntitle: How felt is made\n${CHAIN}\n`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/Not written|@(?:piece|new|name)/u);
  expect(exit).toBe(0);
  expect(await chainIn(file, 2)).toHaveLength(6);
});

it("gives a shape of another kind the look of the slide's own boxes, drawn where its line stands", async () => {
  const file = await chartOpened([step("card the wool", 1, 2), step("lay the batt", 7, 2)]);
  const before = await lineIn(file, /: card the wool$/u);
  pieceAdded(file, 1, "diamond · x 4.00 y 1.80 w 2.00 h 1.20: Dry?");
  const { exit, text } = await ao("save", file);
  expect(text).not.toContain("Not written");
  expect(exit).toBe(0);
  const facts = (l: string): string[] => l.split(" · ").slice(2).filter((f) => !/^(?:fits|line breaks)/u.test(f)).map((f) => f.replace(/: .*$/u, ""));
  expect(facts(await lineIn(file, /: Dry\?$/u))).toEqual(facts(before));
  expect(deckPart(file, "/ppt/slides/slide1.xml")).toMatch(/prst="diamond"><a:avLst\/>/u);
});

it("puts one where its line says on a slide whose pieces leave no place free", async () => {
  const panel: GPiece = { kind: "shape", name: "Panel", geom: "rect", fill: { rgb: "E8F0E4" }, box: box(0.1, 1.2, 13.1, 6.2) };
  const file = await chartOpened([panel]);
  pieceAdded(file, 1, "oval · x 5.00 y 3.00 w 2.50 h 1.00: Carded");
  const { exit, text } = await ao("save", file);
  expect(text).not.toContain("Not written");
  expect(exit).toBe(0);
  expect(await lineIn(file, /: Carded$/u)).toContain("oval · x 5.00 y 3.00 w 2.50 h 1.00");
});

it("keeps an empty placeholder it stands clear of", async () => {
  const file = await chartOpened([]);
  writeFileSync(join(`${file}.ao`, "slides", "02a.md"), '# slide · layout "Title and Content"\ntitle: How felt is made\n');
  expect((await ao("save", file)).exit).toBe(0);
  const open = /^\{\w+\} content\b/mu;
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(open);
  pieceAdded(file, 2, "rectangle · x 0.20 y 0.10 w 1.00 h 0.40: Draft");
  expect((await ao("save", file)).exit).toBe(0);
  expect(await reread(file, 2)).toMatch(open);
});

it("gives one among a group's members the look of the member above it", async () => {
  const file = await chartOpened([
    { kind: "group", name: "Chart", box: box(1, 2, 7.6, 0.8), children: [step("card the wool", 1, 2), step("lay the batt", 7, 2)] },
  ]);
  edit(file, 1, /: card the wool$/u, (l) => `${l}\n  diamond · x 4.00 y 1.80 w 2.00 h 1.20: Dry?`);
  const { exit, text } = await ao("save", file);
  expect(text).toMatch(/takes a diamond in the look of \{\w+\} at x 4\.00 y 1\.80 w 2\.00 h 1\.20: "Dry\?"/u);
  expect(exit).toBe(0);
  expect(await reread(file, 1)).toMatch(/^ {2}\{\w+\} diamond · x 4\.00 y 1\.80 w 2\.00 h 1\.20 .*text 12 pt.*: Dry\?$/mu);
});

it("names what a new shape's line lacks, and calls a piece not made no inner name", async () => {
  const file = await chartOpened([]);
  pieceAdded(file, 1, 'hexagon: Carded\nrectangle · x 5.00 y 2.50 w 2.50 h 1.00 · widths 2.00, 3.00 in: Felted\narrow from "Carded" to "Felted"');
  const before = readFileSync(slidePath(file, 1), "utf8");
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(1);
  expect(text).toContain("a new hexagon gives its box: `hexagon · x 1.00 y 2.00 w 2.50 h 1.00: words`");
  expect(text).toContain('"widths 2.00, 3.00 in" is no fact a new rectangle takes');
  expect(text).not.toMatch(/@(?:piece|new|name)/u);
  expect(readFileSync(slidePath(file, 1), "utf8")).toBe(before);
});
