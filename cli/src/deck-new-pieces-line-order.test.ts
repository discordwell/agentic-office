// The pieces a save adds to a slide are drawn in the order of their lines, a later line's piece in front, whatever
// their kinds, on a new slide and between the pieces that stand; the save after writes nothing.
import { rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** The lines of one new piece of each kind, and the mark its part of the slide's XML is told by. */
const NEW = {
  picture: ["picture · x 1.00 y 2.50 w 4.00 h 3.00: hinge.png", "  alt: A garden hinge"],
  words: ["text box · x 1.20 y 4.90 w 2.00 h 0.40: The left hinge"],
  table: ["table · x 1.10 y 2.60 w 3.00 h 0.80", "  | Hinge | Linseed |", "  | Left | Twice |"],
  chart: [
    "chart column · x 1.30 y 2.70 w 3.50 h 2.60",
    "  title: Linseed by hinge",
    "  categories: Left · Right",
    '  series "Times": 1 · 2',
    "  alt: Linseed by hinge",
  ],
  drawing: [
    'drawing "Bolt" · x 1.40 y 2.80 w 2.00 h 1.00',
    '  <rect x="0" y="0" width="144" height="72" fill="accent1"/>',
    "  alt: A bolt",
  ],
  shape: ["oval · x 1.10 y 4.60 w 3.00 h 1.00 · fill accent1"],
  pieces: ["pieces · row · x 1.00 y 3.00 w 6.00 h 1.60", "  - heading: Scrape", "  - heading: Grease"],
};
type Kind = keyof typeof NEW;
const MARKS: readonly (readonly [string, RegExp])[] = [
  ["title", /type="(?:ctrT|t)itle"/u],
  ["picture", /<p:pic>/u],
  ["words", /The left hinge/u],
  ["table", /<a:tbl>/u],
  ["chart", /<c:chart /u],
  ["drawing", /name="Bolt"/u],
  ["shape", /prst="ellipse"/u],
  ["pieces", /Scrape/u],
  ["old words", /Oiled in May/u],
];

/** A new deck beside a picture, whose slide 2 holds a title and a line of text. */
async function hinges(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(join(dirname(file), "hinge.png"), bandPng(300, 300, 0, 300));
  slide(file, "01a.md", ["title: Sills", "text box · x 1.00 y 5.60 w 3.00 h 0.40: Oiled in May"]);
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}
const slide = (file: string, name: string, lines: readonly string[]): void =>
  writeFileSync(join(`${file}.ao`, "slides", name), `${['# slide · layout "Title Only"', ...lines].join("\n")}\n`);

/** What slide n draws, back to front, by the top level pieces of its XML. */
function drawn(file: string, n: number): string[] {
  const xml = deckPart(file, `ppt/slides/slide${n}.xml`);
  const whole = /<p:(grpSp|sp|pic|graphicFrame|cxnSp)>[\s\S]*?<\/p:\1>/gu;
  return [...xml.matchAll(whole)].flatMap((m) => MARKS.filter(([, mark]) => mark.test(m[0])).map(([k]) => k));
}

describe("the pieces a save adds are drawn in the order of their lines", () => {
  const orders: Kind[][] = [
    ["picture", "words"],
    ["shape", "words"],
    ["words", "shape"],
    ["words", "table", "drawing", "picture", "chart", "pieces"],
    ["pieces", "chart", "picture", "drawing", "table", "words"],
  ];
  it.each(orders.map((o) => [o.join(", "), o] as const))("on a new slide: %s", async (_, kinds) => {
    const file = await hinges("Hinges.pptx");
    slide(file, "02a.md", ["title: The hinges", ...kinds.flatMap((k) => NEW[k])]);
    expect((await ao("save", file)).exit).toBe(0);
    expect(drawn(file, 3)).toEqual(["title", ...kinds]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("a picture typed before the title of a new slide, behind the title", async () => {
    const file = await hinges("Linseed.pptx");
    slide(file, "02a.md", [...NEW.picture, "title: The hinges", ...NEW.words]);
    expect((await ao("save", file)).exit).toBe(0);
    expect(drawn(file, 3)).toEqual(["picture", "title", "words"]);
  });

  it.each([
    ["shape", "words"],
    ["words", "shape"],
  ] as const)("on a slide that stands: %s, %s", async (behind, front) => {
    const file = await hinges("Paint.pptx");
    edit(file, 2, /Oiled in May/u, (l) => [l, ...NEW[behind], ...NEW[front]].join("\n"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(drawn(file, 2)).toEqual(["title", "old words", behind, front]);
  });

  it("pieces typed above a line that stands, behind its piece", async () => {
    const file = await hinges("Sills.pptx");
    const above = [...NEW.drawing, ...NEW.picture].join("\n");
    edit(file, 2, /Oiled in May/u, (l) => `${above}\n${l}`);
    expect((await ao("save", file)).exit).toBe(0);
    expect(drawn(file, 2)).toEqual(["title", "drawing", "picture", "old words"]);
    const lines = await reread(file, 2);
    const at = ["A bolt", "A garden hinge", "Oiled in May"].map((words) => lines.indexOf(words));
    expect(at).toEqual([...at].sort((a, b) => a - b));
    expect(at[0]).toBeGreaterThan(0);
  });
});
