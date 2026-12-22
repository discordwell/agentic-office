// What a piece is given on lines of its own, a table's rows, a chart's title, categories and series, a drawing's shapes
// and the `alt:` of each, typed at the left edge, two spaces in or deeper, one way or mixed: on a new slide and on one
// that stands each is its piece's, a chart's title never the slide's, and a line no piece takes is laid back under the
// piece it was typed under, so that the next save writes it on no other.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const PIECES: readonly (readonly [line: string, own: readonly string[]])[] = [
  ["table · x 0.60 y 2.00 w 5.00 h 1.60", ["| Bed | Moss |", "| East | 12 |", "alt: Moss in each bed"]],
  ["chart column · x 6.20 y 2.00 w 6.00 h 2.00", ["title: Moss by bed", "categories: East · West", 'series "Moss": 12 · 9', "legend: bottom", "alt: East has more moss"]],
  ["picture · x 0.60 y 4.40 w 2.00 h 1.00: fern.png", ["alt: A fern by the wall"]],
  ['drawing "Beds" · x 6.20 y 4.40 w 6.00 h 1.60', ['<rect x="10" y="10" width="90" height="60" fill="accent1"/>', '<circle cx="200" cy="50" r="30" fill="accent2"/>', "alt: Two beds side by side"]],
];
const NOTE = "text box · x 0.60 y 6.10 w 5.00 h 0.50: Count them in spring";
const ALTS = ["Moss in each bed", "East has more moss", "A fern by the wall", "Two beds side by side"];

/** The four pieces' lines, their own lines behind `edge` and the last of each, its `alt:`, behind `alt`. */
const typed = (edge: string, alt: string): string[] =>
  [...PIECES.flatMap(([line, own]) => [line, ...own.slice(0, -1).map((l) => edge + l), `${alt}${own.at(-1) ?? ""}`]), NOTE];

async function walls(): Promise<string> {
  const file = written("Walls.pptx", smallDeck("Walls", [{ layout: "Title Only", pieces: [titleOf("Walls")] }]));
  writeFileSync(join(dirname(file), "fern.png"), bandPng(80, 40, 0, 40));
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}
/** Lines put on the slide that stands, or on a new one after it; the slide's number. */
function put(file: string, where: string, lines: readonly string[]): number {
  if (where === "a slide that stands") {
    pieceAdded(file, 1, lines.join("\n"));
    return 1;
  }
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), ['# slide · layout "Title Only"', "title: Beds", ...lines, ""].join("\n"));
  return 2;
}
const slideOf = (file: string, n: number): string => deckPart(file, `/ppt/slides/slide${n}.xml`);
/** Each piece's alternative text, in the slide's order. */
const altsOf = (xml: string): string[] =>
  [...xml.matchAll(/<p:cNvPr [^>]*descr="([^"]+)"/gu)].map((m) => m[1] ?? "").filter((x) => x !== "");
const titleIn = (xml: string): string =>
  [...(/<p:sp>(?:(?!<\/p:sp>).)*type="title".*?<\/p:sp>/su.exec(xml)?.[0] ?? "").matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "").join(" / ");

describe.each(["a new slide", "a slide that stands"])("on %s", (where) => {
  it.each([
    ["at the left edge", "", ""],
    ["at the left edge, the alt text indented", "", "  "],
    ["indented, the alt text at the left edge", "  ", ""],
    ["indented, the alt text deeper", "  ", "    "],
    ["all deeper", "    ", "    "],
  ])("each piece holds its own lines typed %s", async (_, edge, alt) => {
    const file = await walls();
    const n = put(file, where, typed(edge, alt));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).not.toMatch(/ot written/u);
    expect([...altsOf(slideOf(file, n))].sort()).toEqual([...ALTS].sort());
    expect(titleIn(slideOf(file, n))).toBe(n === 1 ? "Walls" : "Beds");
    expect(deckPart(file, "/ppt/charts/chart1.xml")).toContain("<a:t>Moss by bed</a:t>");
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

it("lays a line that is none of its table's back under the table, and the next save writes it nowhere", async () => {
  const file = await walls();
  put(file, "a new slide", ["table · x 0.60 y 2.00 w 5.00 h 1.60", "| Bed | Moss |", "| East | 12 |", "Shade all day", NOTE]);
  const s = await ao("save", file);
  expect(s.exit).toBe(1);
  expect(s.text).toMatch(/words among the rows of the `table` line above are in no cell/u);
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  const [table, stray, note] = [/^\{\w+\} table /u, /^ +Shade all day$/u, /^\{\w+\} text box /u].map((re) => lines.findIndex((l) => re.test(l)));
  expect(stray).toBeGreaterThan(table ?? -1);
  expect(stray).toBeLessThan(note ?? -1);
  const was = slideOf(file, 2);
  const again = await ao("save", file);
  expect(again.exit).toBe(1);
  expect(again.text).toMatch(/words among the rows of \{\w+\} table/u);
  expect(slideOf(file, 2)).toBe(was);
});

it("a slide's title typed after a chart that has its own is the slide's", async () => {
  const file = await walls();
  const chart = ["chart column · x 6.20 y 2.00 w 6.00 h 2.00", "title: Moss by bed", "categories: East · West", 'series "Moss": 12 · 9', "alt: East has more moss"];
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), ['# slide · layout "Title Only"', ...chart, "title: Beds", ""].join("\n"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(titleIn(slideOf(file, 2))).toBe("Beds");
  expect(deckPart(file, "/ppt/charts/chart1.xml")).toContain("<a:t>Moss by bed</a:t>");
});
