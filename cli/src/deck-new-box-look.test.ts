// A new text box or shape takes the look its line gives in any of the ways a person writes it: a fill, an outline, its
// words' colour alone, `outline none`, a colour with its #. Words on a fill whose line names no colour for them are in
// the colour that reads there.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { chartOpened, step } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** The XML of the shape that holds `words` on a slide. */
const shapeOf = (file: string, n: number, words: string): string =>
  deckPart(file, `/ppt/slides/slide${n}.xml`).split("<p:sp>").find((s) => s.includes(`<a:t>${words}</a:t>`)) ?? "";
/** Its own fill, outline and words' colour. */
function lookOf(file: string, n: number, words: string): { fill?: string; line?: string; ink?: string } {
  const sp = shapeOf(file, n, words);
  const own = /<p:spPr>[^]*?<\/p:spPr>/u.exec(sp)?.[0] ?? "";
  const ln = /<a:ln\b[^>]*\/>|<a:ln\b[^]*?<\/a:ln>/u.exec(own)?.[0] ?? "";
  const colour = (s: string): string => /<a:noFill\/>/u.test(s) ? "none" : (/<a:solidFill><a:\w+ val="(\w+)"/u.exec(s)?.[1] ?? "");
  return {
    fill: colour(own.replace(ln, "")),
    line: `${/\bw="(\d+)"/u.exec(ln)?.[1] ?? ""} ${colour(ln)}`.trim(),
    ink: colour(/<a:rPr\b[^]*?<\/a:rPr>/u.exec(sp)?.[0] ?? ""),
  };
}

const LINES = [
  "text box · x 1.00 y 2.00 w 4.00 h 0.80 · fill 1B4332 · outline 2 pt accent2: Card the wool",
  "text box · x 1.00 y 3.00 w 4.00 h 0.80 · fill #DDEBF7 · outline #404040: Wet the felt",
  "text box · x 1.00 y 4.00 w 4.00 h 0.80 · words 7A3B12 · fill FBE9D7: Roll the mat",
  "rounded rectangle · x 6.00 y 2.00 w 4.00 h 0.80 · fill 1B4332 · words FFE9A8 · outline none: Dry it flat",
  "text box · x 6.00 y 3.00 w 4.00 h 0.80 · words 7A3B12: Trim the edge",
].join("\n");

const LOOKS = {
  "Card the wool": { fill: "1B4332", line: "25400 accent2", ink: "lt1" },
  "Wet the felt": { fill: "DDEBF7", line: "12700 404040", ink: "dk1" },
  "Roll the mat": { fill: "FBE9D7", line: "", ink: "7A3B12" },
  "Dry it flat": { fill: "1B4332", line: "none", ink: "FFE9A8" },
  "Trim the edge": { fill: "none", line: "", ink: "7A3B12" },
};
const looksOn = (file: string, n: number): Record<string, unknown> =>
  Object.fromEntries(Object.keys(LOOKS).map((w) => [w, lookOf(file, n, w)]));

it("writes the fill, outline and words' colour a new box's line gives on a slide that stands", async () => {
  const file = await chartOpened([]);
  pieceAdded(file, 1, LINES);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  expect(looksOn(file, 1)).toEqual(LOOKS);
});

it("writes them on a new slide too", async () => {
  const file = await chartOpened([]);
  writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `# slide · layout "Title Only"\ntitle: How felt is made\n${LINES}\n`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  expect(looksOn(file, 2)).toEqual(LOOKS);
});

it("keeps the height a box with a fill or an outline is given, its words in from its edge", async () => {
  const file = await chartOpened([]);
  const left = /\{\w+\} title · x ([\d.]+)/u.exec(await reread(file, 1))?.[1] ?? "0.92";
  pieceAdded(
    file,
    1,
    [
      `text box · x ${left} y 2.00 w 4.00 h 1.60 · fill 1B4332: Card the wool`,
      `text box · x ${left} y 4.00 w 4.00 h 1.60 · outline 1 pt 404040: Wet the felt`,
      `text box · x ${left} y 6.00 w 4.00 h 0.50: Trim the edge`,
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const held = (words: string): string[] => {
    const sp = shapeOf(file, 1, words);
    return [/<a:ext [^>]*cy="(\d+)"/u.exec(sp)?.[1] ?? "", /<a:(\w+[aA]uto[fF]it)\/>/u.exec(sp)?.[1] ?? "as drawn", /lIns="(\d+)"/u.exec(sp)?.[1] ?? "its own"];
  };
  expect(held("Card the wool")).toEqual(["1463040", "as drawn", "its own"]);
  expect(held("Wet the felt")).toEqual(["1463040", "as drawn", "its own"]);
  expect(held("Trim the edge")[1]).toBe("spAutoFit");
});

it("sets the typeface a new shape's line gives, made afresh or as a copy of one that stands", async () => {
  const file = await chartOpened([]);
  const shape = (y: number, words: string): string => `rectangle · x 1.00 y ${y}.00 w 4.00 h 0.80 · font Georgia: ${words}`;
  pieceAdded(file, 1, shape(2, "Card the wool"));
  expect((await ao("save", file)).exit).toBe(0);
  pieceAdded(file, 1, shape(3, "Wet the felt").replace("Georgia", "Verdana"));
  expect((await ao("save", file)).exit).toBe(0);
  const face = (words: string): string => /<a:latin typeface="([^"]+)"/u.exec(shapeOf(file, 1, words))?.[1] ?? "";
  expect(["Card the wool", "Wet the felt"].map(face)).toEqual(["Georgia", "Verdana"]);
});

it("reads the same ways of writing a look on a line that stands", async () => {
  const file = await chartOpened([step("card the wool", 1, 2)]);
  edit(file, 1, /: card the wool$/u, (l) => l.replace(": card", " · words FFE9A8 · fill #1B4332 · outline 404040: card"));
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  expect(lookOf(file, 1, "card the wool")).toEqual({ fill: "1B4332", line: "12700 404040", ink: "FFE9A8" });
  edit(file, 1, /: card the wool$/u, (l) => l.replace(/words \w+ on \w+/u, "words FFFFFF"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(await reread(file, 1)).toMatch(/words (?:FFFFFF|bg1|lt1) on 1B4332.*: card the wool$/mu);
});
