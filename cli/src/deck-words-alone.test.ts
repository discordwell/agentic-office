// A line's `words 7A3B12` or `words tx1` colours the words and nothing else, `fill none` or `no fill` takes the fill of
// a piece off, on a new piece as on one that stands, and a table's line takes both for all its cells. What ao says to
// write for words that are hard to read is the words' colour alone, so it fills no box.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { chartOpened, step } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const colourIn = (xml: string): string =>
  /<a:noFill\/>/u.test(xml) ? "none" : (/<a:solidFill><a:\w+ val="(\w+)"/u.exec(xml)?.[1] ?? "");
const slideXml = (file: string, n: number): string => deckPart(file, `/ppt/slides/slide${n}.xml`);

/** The fill of the shape that holds `words` on slide n, and its words' colour. */
function lookOf(file: string, n: number, words: string): string {
  const sp = slideXml(file, n).split("<p:sp>").find((s) => s.includes(`<a:t>${words}</a:t>`)) ?? "";
  const own = /<p:spPr\b[^>]*>[^]*?<\/p:spPr>/u.exec(sp)?.[0].replace(/<a:ln\b[^]*?<\/a:ln>/u, "") ?? "";
  return `${colourIn(own)} ${colourIn(/<a:rPr\b[^>]*>[^]*?<\/a:rPr>/u.exec(sp)?.[0] ?? "")}`.trim();
}

/** Each cell of slide 1's table: its words, its fill and its words' colour. */
const cellsOf = (file: string): string[] =>
  [...slideXml(file, 1).matchAll(/<a:tc>[^]*?<\/a:tc>/gu)].map(([tc]) =>
    [
      /<a:t>([^<]*)/u.exec(tc)?.[1] ?? "",
      colourIn(/<a:tcPr\b[^>]*>[^]*?<\/a:tcPr>/u.exec(tc)?.[0].replace(/<a:ln\w\b[^]*?<\/a:ln\w>/gu, "") ?? "") || "as its style",
      colourIn(/<a:rPr\b[^>]*>[^]*?<\/a:rPr>/u.exec(tc)?.[0] ?? "") || "as its style",
    ].join(" "),
  );

async function saved(file: string): Promise<string> {
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not (?:written|saved)|leave out stay/iu);
  expect(exit).toBe(0);
  return text;
}

const lineOf = (text: string, words: string): string => text.split("\n").find((l) => l.endsWith(`: ${words}`)) ?? "";

const LINES = [
  "text box · x 1.00 y 2.00 w 4.00 h 0.50 · words 7A3B12: Card the wool",
  "text box · x 1.00 y 2.60 w 4.00 h 0.50 · words tx2: Wet the felt",
  "text box · x 1.00 y 3.20 w 4.00 h 0.50 · words 7A3B12 · fill none: Roll the mat",
  "text box · x 1.00 y 3.80 w 4.00 h 0.50 · no fill: Trim the edge",
  "rectangle · x 6.00 y 2.00 w 4.00 h 0.80 · words 7A3B12 · no fill: Dry it flat",
].join("\n");
const LOOKS = { "Card the wool": "none 7A3B12", "Wet the felt": "none tx2", "Roll the mat": "none 7A3B12", "Trim the edge": "none", "Dry it flat": "none 7A3B12" };
const looksOn = (file: string, n: number): Record<string, string> =>
  Object.fromEntries(Object.keys(LOOKS).map((w) => [w, lookOf(file, n, w)]));

it("colours the words of a new piece and gives it no fill", async () => {
  const file = await chartOpened([]);
  pieceAdded(file, 1, LINES);
  await saved(file);
  expect(looksOn(file, 1)).toEqual(LOOKS);
});

it("does so on a new slide, its title's words too", async () => {
  const file = await chartOpened([]);
  writeFileSync(
    join(`${file}.ao`, "slides", "02a.md"),
    `# slide · layout "Title Only"\ntitle · words 7A3B12 · no fill: How felt is made\n${LINES}\n`,
  );
  await saved(file);
  expect({ ...looksOn(file, 2), title: lookOf(file, 2, "How felt is made") }).toEqual({ ...LOOKS, title: "7A3B12" });
});

it("takes the fill of a piece that stands off, and leaves its words their colour", async () => {
  const file = await chartOpened([1, 2, 3, 4, 5].map((i) => step(`Pass ${i}`, 2 * i - 1, 6)));
  pieceAdded(
    file,
    1,
    ["Card the wool", "Wet the felt", "Roll the mat"]
      .map((w, i) => `text box · x 1.00 y ${2 + i}.00 w 4.00 h 0.60 · words 7A3B12 on FBE9D7: ${w}`)
      .join("\n"),
  );
  await saved(file);
  edit(file, 1, /: Card the wool$/u, (l) => l.replace("words 7A3B12 on FBE9D7", "fill none"));
  edit(file, 1, /: Wet the felt$/u, (l) => l.replace("words 7A3B12 on FBE9D7", "words tx2 · no fill"));
  edit(file, 1, /: Roll the mat$/u, (l) => l.replace(": Roll", " · no fill: Roll"));
  await saved(file);
  const looks = ["Card the wool", "Wet the felt", "Roll the mat"].map((w) => lookOf(file, 1, w));
  expect(looks).toEqual(["none 7A3B12", "none tx2", "none 7A3B12"]);
  expect(readFileSync(slidePath(file, 1), "utf8")).not.toMatch(/ on FBE9D7|fill none/u);
});

it("fills a piece of words that stands by `fill` alone", async () => {
  const file = await chartOpened([]);
  pieceAdded(file, 1, "text box · x 1.00 y 2.00 w 4.00 h 0.50 · words 7A3B12: Card the wool");
  await saved(file);
  edit(file, 1, /: Card the wool$/u, (l) => l.replace(": Card", " · fill FBE9D7: Card"));
  await saved(file);
  expect(lookOf(file, 1, "Card the wool")).toBe("FBE9D7 7A3B12");
  expect(lineOf(await reread(file, 1), "Card the wool")).toContain("words 7A3B12 on FBE9D7");
});

const ROWS = "\n  | Wool | Kilos |\n  | Grey | 4 |";

it("colours the words of a new table's cells, and those of one that stands", async () => {
  const file = await chartOpened([]);
  pieceAdded(file, 1, `table · x 1.00 y 2.00 w 5.00 h 0.80 · words 7A3B12 · fill FBE9D7${ROWS}`);
  expect(await saved(file)).toMatch(/line \d+: all its cells' words set to 7A3B12$/mu);
  expect(cellsOf(file)).toEqual(["Wool FBE9D7 7A3B12", "Kilos FBE9D7 7A3B12", "Grey FBE9D7 7A3B12", "4 FBE9D7 7A3B12"]);
  edit(file, 1, /\} table\b/u, (l) => `${l.replace(/ · cell (?:fills|text) [^·]*/gu, "")} · words tx2 · no fill`);
  await saved(file);
  expect(cellsOf(file)).toEqual(["Wool none tx2", "Kilos none tx2", "Grey none tx2", "4 none tx2"]);
});

it("colours all cells but those the line names", async () => {
  const file = await chartOpened([]);
  pieceAdded(file, 1, `table · x 1.00 y 2.00 w 5.00 h 0.80 · cell text 7A3B12, row 1 tx2${ROWS}`);
  await saved(file);
  expect(cellsOf(file).map((c) => c.split(" ").at(-1))).toEqual(["tx2", "tx2", "7A3B12", "7A3B12"]);
});

it("says the words' colour alone for words that are hard to read, which fills no box", async () => {
  const file = await chartOpened([]);
  pieceAdded(
    file,
    1,
    [
      "text box · x 1.00 y 2.00 w 4.00 h 0.50 · words F0F0F0: Card the wool",
      "text box · x 1.00 y 3.00 w 4.00 h 0.50 · words B0B0B0: Wet the felt",
    ].join("\n"),
  );
  const said = await ao("save", file);
  const told = [...said.text.matchAll(/hard(?:ly)? (?:to )?read[^\n]*: write `([^`]+)` in its line/gu)].map((m) => m[1]);
  expect(told).toEqual(["words tx1", "words tx1"]);
  edit(file, 1, /: Card the wool$/u, (l) => l.replace(/words F0F0F0[^:·]*/u, "words tx1"));
  edit(file, 1, /: Wet the felt$/u, (l) => l.replace(/words B0B0B0[^:·]*/u, "words tx1"));
  await saved(file);
  expect([lookOf(file, 1, "Card the wool"), lookOf(file, 1, "Wet the felt")]).toEqual(["none tx1", "none tx1"]);
});
