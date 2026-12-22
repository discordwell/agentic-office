// A new piece's line whose box, colours or block are typed as people type them, `text box at x 1in, y 2in, w 5in, h 0.6in`,
// `white text`, `blue fill`, `cards` over `- ` items: each is that piece, on a new slide and on one that stands, where such
// a line under a slide's notes went into the speaker notes and the others were refused.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, notesOf, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function opened(): Promise<string> {
  const file = written("Osier.pptx", smallDeck("Osier", [{ layout: "Title Only", pieces: [titleOf("Willow to basket")] }]));
  await ao("open", file);
  return file;
}

/** The first slide's part. */
function slideXml(file: string): string {
  let xml = "";
  partsRewritten(new Uint8Array(readFileSync(file)), (d) => (d.slides[0] === undefined ? [] : [d.slides[0].part]), (x) => `${(xml = x)} `);
  return xml;
}

const WORDS = / text box · x 1\.00 y 2\.00 w 5\.00 h 0\.60 [^\n]*: Cut in winter/u;
const LINES: readonly (readonly [string, RegExp])[] = [
  ["text box at x 1.00 y 2.00 w 5.00 h 0.60: Cut in winter", WORDS],
  ["text box (x 1.00 y 2.00 w 5.00 h 0.60): Cut in winter", WORDS],
  ["text box · x: 1.00 · y: 2.00 · w: 5.00 · h: 0.60: Cut in winter", WORDS],
  ["text box · x 1in, y 2in, w 5in, h 0.6in: Cut in winter", WORDS],
  ["text box · x 2.54cm y 5.08cm w 12.7cm h 1.524cm: Cut in winter", WORDS],
  ["text box, left=1, top=2, width=5, height=0.6: Cut in winter", WORDS],
  ["divider · x 1.00 y 3.00 w 8.00", / line · x 1\.00 y 3\.00 w 8\.00 h 0\.00/u],
  ["rectangle · x 1.00 y 2.00 w 3.00 h 1.00 · fill navy · white text: Soak", / rectangle · x 1\.00 [^\n]*words FFFFFF on 000080: Soak/u],
  ["rectangle · x 1.00 y 2.00 w 3.00 h 1.00 · yellow fill · no border: Soak", / rectangle · x 1\.00 [^\n]* on FFFF00: Soak/u],
  ["rectangle · x 1.00 y 2.00 w 3.00 h 1.00 · background DDEBF7 · dark red text: Soak", / rectangle · x 1\.00 [^\n]*words 8B0000 on DDEBF7: Soak/u],
  ["cards\n  - heading: Cut\n    text: In winter\n  - heading: Soak\n    text: For a week", / group "Pieces" · [^]*Cut[^]*In winter[^]*Soak[^]*For a week/u],
  ["| Rod | Days |\n|---|---|\n| Willow | 7 |", / table 2 × 2 · [^]*Rod \| [^]*Days \|[^]*Willow \| [^]*7 \|/u],
  ["pieces · 2 columns\n  - heading: Cut\n  - heading: Soak", /Cut[^]*Soak/u],
  ["pieces · row\n  - Cut\n  - Soak\n  - Weave", / group "Pieces" · [^]*Cut[^]*Soak[^]*Weave/u],
];

describe("a new piece typed as people type one", () => {
  it.each(LINES)("%s", async (line, shown) => {
    const file = await opened();
    pieceAdded(file, 1, line);
    const stands = await ao("save", file);
    expect(stands.text).not.toMatch(/not written|Not written|not saved/iu);
    expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(shown);
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `# slide · layout "Title Only"\ntitle: Weaving\n${line}\n`);
    const added = await ao("save", file);
    expect(added.text).not.toMatch(/not written|Not written|not saved/iu);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(shown);
  });

  it("an outline with a colour and no width is one point wide", async () => {
    const file = await opened();
    pieceAdded(file, 1, "rectangle · x 1.00 y 2.00 w 3.00 h 1.00 · fill FFFFFF · blue border: Soak");
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(slideXml(file)).toMatch(/<a:ln w="12700"[^>]*><a:solidFill><a:srgbClr val="0000FF"\/>/u);
  });

  it("is a piece under the slide's notes too, and none of the words said there", async () => {
    const file = await opened();
    const path = slidePath(file, 1);
    const typed = "text box at x 1.00 y 2.00 w 5.00 h 0.60: Cut in winter\ncards\n  - heading: Soak\n    text: For a week\n| Rod | Days |\n|---|---|\n| Ash | 7 |";
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\nnotes: Rods on the table\n${typed}\n`);
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    const now = readFileSync(path, "utf8");
    expect(now).toMatch(WORDS);
    expect(now).toMatch(/ group "Pieces" · [^]*Soak/u);
    expect(now).toMatch(/ table 2 × 2 · [^]*Ash \|/u);
    expect(notesOf(now)).toContain("Rods on the table");
    expect(notesOf(now)).not.toMatch(/Cut in winter|Soak|Ash/u);
  });

  it("is words where its line has them before its figures", async () => {
    const file = await opened();
    const path = slidePath(file, 1);
    const said = "Say: the rack stands at x 1 y 2 w 5 h 6 on the plan";
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\nnotes: Rods on the table\n${said}\n`);
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(notesOf(readFileSync(path, "utf8"))).toContain(said);
  });

  it("a chart by its kind first is that chart, and its lines are no notes", async () => {
    const file = await opened();
    const path = slidePath(file, 1);
    const was = readFileSync(path, "utf8").trimEnd();
    writeFileSync(path, `${was}\nnotes: Rods on the table\nbar chart:\n  title: Rods cut\n  categories: May · June\n  series "Rods": 40 · 60\n  alt: Rods cut in May and June\n`);
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    const now = readFileSync(path, "utf8");
    expect(now).toMatch(/ chart, [^\n]*bar/u);
    expect(notesOf(now)).not.toContain("40");
  });
});
