// A line or an arrow that joins nothing, typed by its box as a slide's file shows one, `line · x … y … w … h 0.00`, is
// drawn there, a connector glued to no piece as PowerPoint draws one: a rule under a heading, a time axis, an arrow at a
// word. A slide's line says which way one runs where it is not to the right and down.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { anchorAt, chartOpened, step } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** Each connector of a slide: its preset, turns, box in inches, heads, dash, width in points and colour; and its ends' pieces. */
const linesIn = (file: string, n: number): string[] =>
  (deckPart(file, `/ppt/slides/slide${n}.xml`).match(/<p:cxnSp>[^]*?<\/p:cxnSp>/gu) ?? []).map((x) => {
    const at = (re: RegExp): string => re.exec(x)?.[1] ?? "";
    const inch = (re: RegExp): string => (Number(at(re)) / 914_400).toFixed(2);
    const box = [/<a:off x="(-?\d+)"/u, /<a:off [^>]*y="(-?\d+)"/u, /<a:ext cx="(\d+)"/u, /<a:ext [^>]*cy="(\d+)"/u].map(inch).join(" ");
    const flags = ["flipH", "flipV", "headEnd", "tailEnd", "prstDash", "stCxn", "endCxn"].filter((f) => x.includes(f));
    const width = Number(at(/<a:ln [^>]*w="(\d+)"/u)) / 12_700;
    return [at(/prst="(\w+)"/u), box, ...flags, width, at(/<a:ln\b[^]*?val="(\w+)"/u)].join(" ");
  });

const LINES = [
  "line · x 1.00 y 2.00 w 8.00 h 0.00 · outline 1.5 pt 808080",
  "arrow · x 1.00 y 3.00 w 3.00 h 0.00 · outline 2 pt accent2",
  "arrow · x 5.00 y 3.00 w 3.00 h 1.00 · points up and left · outline 2 pt accent2",
  "double arrow · x 9.00 y 3.00 w 0.00 h 2.00 · outline 1 pt 404040",
  "line · x 1.00 y 5.00 w 2.00 h 1.00 · rising · dashed · outline 1 pt 404040",
  "connector · x 1.00 y 6.50 w 8.00 h 0.02 · fill 808080",
].join("\n");
const DRAWN = [
  "line 1.00 2.00 8.00 0.00 1.5 808080",
  "straightConnector1 1.00 3.00 3.00 0.00 tailEnd 2 accent2",
  "straightConnector1 5.00 3.00 3.00 1.00 flipH flipV tailEnd 2 accent2",
  "straightConnector1 9.00 3.00 0.00 2.00 headEnd tailEnd 1 404040",
  "line 1.00 5.00 2.00 1.00 flipV prstDash 1 404040",
  "line 1.00 6.50 8.00 0.00 1 808080",
];
/** The lines of a slide's file that name a connector, anchors taken off. */
const shown = (text: string): string[] =>
  text.split("\n").map((l) => l.replace(/^\{\w+\} /u, "")).filter((l) => /^(?:line|arrow|double arrow|connector)\b/u.test(l));
const SHOWN = LINES.split("\n").with(5, "line · x 1.00 y 6.50 w 8.00 h 0.00 · outline 1 pt 808080");

it("draws lines and arrows by their boxes on a slide that stands, and shows them as they were typed", async () => {
  const file = await chartOpened([step("Card the wool", 10, 1)]);
  pieceAdded(file, 1, LINES);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  expect(linesIn(file, 1)).toEqual(DRAWN);
  expect(shown(await reread(file, 1))).toEqual(SHOWN);
});

it("draws them on a new slide", async () => {
  const file = await chartOpened([]);
  writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `# slide · layout "Title Only"\ntitle: How felt is made\n${LINES}\n`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  expect(linesIn(file, 2)).toEqual(DRAWN);
});

it("draws a deck's first line, arrow and joined arrow 2 points wide, in the accent or in the ink where that does not show", async () => {
  const file = await chartOpened([]);
  const body = [
    "rectangle · x 1.00 y 2.00 w 2.00 h 0.80: Card the wool",
    "rectangle · x 5.00 y 2.00 w 2.00 h 0.80: Wet the felt",
    "arrow from Card the wool to Wet the felt",
    "line · x 1.00 y 4.00 w 6.00 h 0.00",
    "arrow · x 1.00 y 5.00 w 3.00 h 0.00",
    "line · x 1.00 y 6.00 w 6.00 h 0.00 · outline 0.5 pt 808080",
  ].join("\n");
  for (const [name, ground] of [["02a", ""], ["02b", " · background 0C2340"]] as const)
    writeFileSync(join(`${file}.ao`, "slides", `${name}.md`), `# slide · layout "Title Only"${ground}\ntitle: How felt is made\n${body}\n`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  const looks = [2, 3].map((n) =>
    (deckPart(file, `/ppt/slides/slide${n}.xml`).match(/<p:cxnSp>[^]*?<\/p:cxnSp>/gu) ?? []).map((x) =>
      [/<a:ln [^>]*w="(\d+)"/u, /<a:(tailEnd) type="triangle"/u, /<a:ln(?:Ref)? [^]*?<a:s(?:chemeClr|rgbClr) val="(\w+)"/u].map((re) => re.exec(x)?.[1] ?? "").filter((v) => v !== "").join(" "),
    ),
  );
  const drawn = (colour: string): string[] => [`25400 ${colour}`, `25400 tailEnd ${colour}`, "6350 808080", `25400 tailEnd ${colour}`];
  expect(looks.map((l) => l.toSorted())).toEqual([drawn("accent1").toSorted(), drawn("bg1").toSorted()]);
});

it("turns one that stands, moves it and gives it a head, from its own line", async () => {
  const file = await chartOpened([]);
  pieceAdded(file, 1, "line · x 1.00 y 2.00 w 3.00 h 1.00 · outline 1 pt 404040");
  expect((await ao("save", file)).exit).toBe(0);
  edit(file, 1, /\} line · /u, (l) => l.replace("line · x 1.00 y 2.00", "arrow · x 2.00 y 4.00").replace(" · outline", " · points down and left · outline"));
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  expect(linesIn(file, 1)).toEqual(["line 2.00 4.00 3.00 1.00 flipH tailEnd 1 404040"]);
  expect(shown(await reread(file, 1))).toEqual(["arrow · x 2.00 y 4.00 w 3.00 h 1.00 · points down and left · outline 1 pt 404040"]);
  edit(file, 1, /\} arrow · /u, (l) => l.replace(" · points down and left", ""));
  expect((await ao("save", file)).exit).toBe(0);
  expect(linesIn(file, 1)).toEqual(["line 2.00 4.00 3.00 1.00 tailEnd 1 404040"]);
});

it("joins the two boxes a line typed by its box runs between, so that it goes where they go", async () => {
  const file = await chartOpened([step("Card the wool", 1, 2), step("Wet the felt", 5, 2), step("Roll the mat", 5, 5)]);
  pieceAdded(
    file,
    1,
    [
      "arrow · x 2.65 y 2.42 w 2.30 h 0.00 · outline 1 pt 404040",
      "line · x 5.80 y 2.80 w 0.00 h 2.20 · outline 1 pt 404040",
      "arrow · x 1.80 y 2.80 w 0.00 h 1.50 · outline 1 pt 404040",
    ].join("\n"),
  );
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  const [card, wet, roll] = [/: Card the wool/u, /: Wet the felt/u, /: Roll the mat/u].map((l) => anchorAt(file, l));
  expect(shown(await reread(file, 1))).toEqual([
    `arrow from ${card} right to ${wet} left · x 2.60 y 2.40 w 2.40 h 0.00 · outline 1 pt 404040`,
    `line from ${wet} bottom to ${roll} top · x 5.80 y 2.80 w 0.00 h 2.20 · outline 1 pt 404040`,
    "arrow · x 1.80 y 2.80 w 0.00 h 1.50 · outline 1 pt 404040",
  ]);
});

it("joins two boxes of a new slide whose lines stand under the arrow's, and draws it behind them", async () => {
  const file = await chartOpened([]);
  const under = "arrow · x 3.00 y 2.40 w 2.00 h 0.00\nrectangle · x 1.00 y 2.00 w 2.00 h 0.80: Card the wool\nrectangle · x 5.00 y 2.00 w 2.00 h 0.80: Wet the felt";
  writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `# slide · layout "Title Only"\ntitle: How felt is made\n${under}\n`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  expect(shown(await reread(file, 2))).toEqual([expect.stringMatching(/^arrow from \{\w+\} right to \{\w+\} left · x 3\.00 y 2\.40 w 2\.00 h 0\.00/u)]);
  const tree = deckPart(file, "/ppt/slides/slide2.xml");
  expect(tree.indexOf("<p:cxnSp>")).toBeLessThan(tree.indexOf("Card the wool"));
});

it("names the line to write for words on one that joins nothing, and for one with no box", async () => {
  const file = await chartOpened([]);
  pieceAdded(file, 1, "line · x 1.00 y 2.00 w 3.00 h 0.00: Comb it\narrow · outline 1 pt 404040");
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(1);
  expect(text).toContain('a line that joins nothing holds no words: write "Comb it" as a `text box` of its own beside it');
  expect(text).toContain("one that joins nothing gives its box, `arrow · x 1.00 y 2.00 w 5.00 h 0.00`");
  expect(linesIn(file, 1)).toEqual([]);
});
