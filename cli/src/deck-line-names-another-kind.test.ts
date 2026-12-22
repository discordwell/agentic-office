// A standing piece's line typed over, its anchor kept, with another kind of piece and that kind's lines under it: the
// content as cards or a table, a table as a chart and back. One save puts the new piece in its place and takes the old
// one off; the kind's word and the cards' lines are no words of the slide, and no row goes before the new piece is in.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const HELD = {
  words: ['# slide · layout "Title and Content"', "title: Leek rows", "content:", "  • By the hedge", "  • Hoe in May"],
  table: ['# slide · layout "Title Only"', "title: Leek rows", "table · x 0.60 y 1.85 w 6.00 h 1.60", "  | Bed | Leeks |", "  | Hedge | 41 |", "  | Wall | 36 |"],
  chart: ['# slide · layout "Title Only"', "title: Leek rows", "chart column · x 0.60 y 1.85 w 6.00 h 3.50", "  categories: Hedge · Wall", '  series "Leeks": 41 · 36'],
};
const CARDS = ["  - heading: Sow", "    text: Two rows", "  - heading: Weed", "    text: Hoe in June"];
const ROWS = ["  | Job | When |", "  | Sow | April |"];
const SERIES = ["  categories: Hedge · Wall", '  series "Beans": 12 · 30'];

/** A deck whose slide 2 holds the piece. */
async function plots(held: keyof typeof HELD): Promise<string> {
  const file = written("Plots.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${HELD[held].join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

const read = (file: string): string => readFileSync(slidePath(file, 2), "utf8");
const FIND = { words: /^\{\w+\} content/u, table: /^\{\w+\} table/u, chart: /^\{\w+\} chart/u };

/** The piece's block replaced by `head`, given its anchor and its line, and `under`; then a save. */
async function over(
  file: string,
  held: keyof typeof HELD,
  head: (anchor: string, line: string) => string,
  under: readonly string[],
): Promise<{ readonly exit: number; readonly text: string }> {
  const lines = read(file).split("\n");
  const at = lines.findIndex((l) => FIND[held].test(l));
  const end = lines.findIndex((l, i) => i > at && !/^\s+\S/u.test(l));
  const line = lines[at] ?? "";
  writeFileSync(slidePath(file, 2), [...lines.slice(0, at), head(line.slice(0, 8), line), ...under, ...lines.slice(end)].join("\n"));
  return ao("save", file);
}

const xml = (file: string): string => deckPart(file, "/ppt/slides/slide2.xml");
const words = (file: string): string[] => [...xml(file).matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "");
const text = async (file: string): Promise<string> => (await ao("save", file)).text;

describe("a standing piece's line that names another kind", () => {
  it.each([
    ["its place's name", (a: string) => `${a} content: pieces · row`],
    ["the kind alone", (a: string) => `${a} pieces · row`],
  ])("puts cards in the place of the content, by %s", async (_, head) => {
    const file = await plots("words");
    const s = await over(file, "words", head, CARDS);
    expect(s.exit, s.text).toBe(0);
    expect(words(file)).toEqual(expect.arrayContaining(["Leek rows", "Sow", "Two rows", "Weed", "Hoe in June"]));
    expect(words(file).join(" ")).not.toMatch(/heading|pieces|hedge|May/u);
    expect(s.text).toMatch(/now names another kind of piece: new pieces are written in its place/u);
    expect(await text(file)).toMatch(/^Nothing to save/u);
  });

  it.each([
    ["with the word", (a: string) => `${a} content: table`],
    ["with its line as it was", (_: string, line: string) => line],
    ["by the kind alone", (a: string) => `${a} table`],
  ])("puts a table in the place of the content, %s", async (_, head) => {
    const file = await plots("words");
    const s = await over(file, "words", head, ROWS);
    expect(s.exit, s.text).toBe(0);
    expect(xml(file).match(/<a:tbl>/gu)).toHaveLength(1);
    expect(words(file)).toEqual(expect.arrayContaining(["Leek rows", "Job", "April"]));
    expect(words(file).join(" ")).not.toMatch(/table|hedge|May/u);
    expect(await text(file)).toMatch(/^Nothing to save/u);
  });

  it("puts a chart in the box of a table", async () => {
    const file = await plots("table");
    const s = await over(file, "table", (a) => `${a} chart column`, SERIES);
    expect(s.exit, s.text).toBe(0);
    expect(xml(file)).not.toContain("<a:tbl>");
    expect(read(file)).toMatch(/^\{\w+\} chart, clustered column\b.* · x 0\.60 y 1\.85 w 6\.00 h /mu);
    expect(await text(file)).toMatch(/^Nothing to save/u);
  });

  it("puts a table in the box of a chart", async () => {
    const file = await plots("chart");
    const s = await over(file, "chart", (a) => `${a} table`, ROWS);
    expect(s.exit, s.text).toBe(0);
    expect(read(file)).not.toMatch(/ chart/u);
    expect(read(file)).toMatch(/^\{\w+\} table 2 × 2 · x 0\.60 y 1\.85 w 6\.00 /mu);
  });

  it("takes no row off a table whose line names a kind with none of its lines", async () => {
    const file = await plots("table");
    const s = await over(file, "table", (a) => `${a} chart column`, []);
    expect(s.exit, s.text).toBe(1);
    expect(s.text).toMatch(/a save does not make it "chart column"/u);
    expect(words(file)).toEqual(expect.arrayContaining(["Bed", "Leeks", "Hedge", "41", "Wall", "36"]));
  });

  it("writes the words of a content that says table and holds no rows", async () => {
    const file = await plots("words");
    const s = await over(file, "words", (a) => `${a} content: table`, []);
    expect(s.exit, s.text).toBe(0);
    expect(words(file)).toContain("table");
  });
});
