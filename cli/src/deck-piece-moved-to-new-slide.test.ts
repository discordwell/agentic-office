// A slide split in two, or laid out anew: a piece's lines cut from its slide's file and put on the file of a slide the
// save adds, with their anchors or without. One save adds the slide, copies the piece there whole and takes it from its
// own slide, whose file may be deleted, and says of none of it that it was not written. Where the new slide is not
// added the piece stays where it was, its line back.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A picture of one blue dot. */
const DOT = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPj/HwADBwIAMCbHYQAAAABJRU5ErkJggg==",
  "base64",
);

const PIECES = {
  cards: ["pieces · row · join arrow · x 0.60 y 1.85 w 12.00 h 1.80", "  - heading: Sow", "    text: Two rows", "  - heading: Weed", "    text: Hoe in May"],
  table: ["table · x 0.60 y 1.85 w 6.00 h 1.20", "  | Row | Leeks |", "  | Hedge | 41 |", "  | Wall | 36 |"],
  "text box": ["text box · x 0.60 y 1.85 w 6.00 h 0.80 · text 20 pt: Hedge by the wall"],
  picture: ["picture · x 9.00 y 1.85 w 2.00 h 2.00: dot.png", "  alt: A blue dot"],
};
const KINDS = Object.keys(PIECES) as (keyof typeof PIECES)[];
const NOTE = "text box · x 0.60 y 5.60 w 6.00 h 0.50: Count them in spring";

/** A deck whose slide 2 holds the pieces and a note. */
async function plots(...pieces: (keyof typeof PIECES)[]): Promise<string> {
  const file = written("Plots.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "..", "dot.png"), DOT);
  const lines = ['# slide · layout "Title Only"', "title: Leek rows", ...pieces.flatMap((k) => PIECES[k]), NOTE];
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

const HEAD = /^\{\w+\} (?:group|table|text box|picture)\b/u;

/** The lines of slide 2's piece at `n` among its pieces, taken out of its file, `as` they are to read. */
function cut(file: string, as: (line: string) => string, n = 0): string[] {
  const from = slidePath(file, 2);
  const all = readFileSync(from, "utf8").split("\n");
  const at = all.flatMap((l, i) => (HEAD.test(l) ? [i] : []))[n] ?? -1;
  const end = all.findIndex((l, i) => i > at && !l.startsWith("  "));
  writeFileSync(from, [...all.slice(0, at), ...all.slice(end)].join("\n"));
  return all.slice(at, end).filter((l) => !/^\s*⚑/u.test(l)).map(as);
}

const newSlide = (file: string, name: string, title: string, lines: readonly string[], layout = "Title Only"): void =>
  writeFileSync(join(`${file}.ao`, "slides", name), `${[`# slide · layout "${layout}"`, `title: ${title}`, ...lines].join("\n")}\n`);

const slideXml = (file: string, n: number): string => deckPart(file, `/ppt/slides/slide${n}.xml`);
/** The slide's pieces but its placeholders: each one's XML without its ids and its slide's relationships. */
const drawn = (xml: string): string[] =>
  [...xml.matchAll(/<p:(sp|pic|graphicFrame|cxnSp)>.*?<\/p:\1>/gsu)]
    .map((m) => m[0])
    .filter((x) => !x.includes("<p:ph "))
    .map((x) => x.replace(/ (?:id|idx|r:embed|val)="[^"]*"/gu, "").replace(/<(p:nv\w+Pr|a:ext uri)>?.*?<\/(?:p:nv\w+Pr|a:ext)>/gsu, ""));

const kept = (l: string): string => l;
const bare = (l: string): string => l.replace(/\{\w+\} ?/gu, "");

describe.each([
  ["with their anchors", kept],
  ["without their anchors", bare],
] as const)("a piece's lines cut and put on a new slide's file %s", (_, as) => {
  it.each(KINDS)("move it there in one save: %s", async (kind) => {
    const file = await plots(kind);
    const was = drawn(slideXml(file, 2));
    newSlide(file, "02a.md", "More leeks", cut(file, as));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).not.toContain("Not written");
    expect(drawn(slideXml(file, 3))).toEqual(was.slice(0, -1));
    expect(drawn(slideXml(file, 2))).toEqual(was.slice(-1));
    expect((await ao("save", file)).text).toMatch(/^Nothing to/u);
  });
});

it("copies a text box whose lines stand on both slides, its look with it", async () => {
  const file = await plots("text box");
  const was = drawn(slideXml(file, 2));
  const own = readFileSync(slidePath(file, 2), "utf8");
  newSlide(file, "02a.md", "More leeks", cut(file, kept));
  writeFileSync(slidePath(file, 2), own);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(drawn(slideXml(file, 3))).toEqual(was.slice(0, -1));
  expect(drawn(slideXml(file, 2))).toEqual(was);
});

it("writes what the moved lines change", async () => {
  const file = await plots("cards");
  newSlide(file, "02a.md", "More leeks", cut(file, (l) => l.replace("Hoe in May", "Hoe in June")));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(slideXml(file, 3)).toContain("Hoe in June");
  expect(slideXml(file, 2)).not.toContain("Hoe in");
});

describe.each([
  ["with their anchors", kept],
  ["without their anchors", bare],
] as const)("a slide whose pieces go to two new slides %s", (_, as) => {
  it("is deleted once they stand there", async () => {
    const file = await plots("cards", "table");
    const was = drawn(slideXml(file, 2));
    const [cards, table] = [cut(file, as), cut(file, as)];
    rmSync(slidePath(file, 2));
    newSlide(file, "02a.md", "Work", cards);
    newSlide(file, "02b.md", "Count", table);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).not.toContain("Not written");
    expect(s.text).toMatch(/slide \{\w+\} deleted: Leek rows$/mu);
    const all = ["slide3", "slide4"].map((n) => drawn(deckPart(file, `/ppt/slides/${n}.xml`)));
    expect(all.flat()).toEqual(was.slice(0, -1));
    expect((await ao("save", file)).text).toMatch(/^Nothing to/u);
  });
});

it("keeps it on a slide written anew in its own file", async () => {
  const file = await plots("cards");
  const lines = cut(file, kept);
  const own = slidePath(file, 2).split("/").at(-1) ?? "";
  newSlide(file, own, "Work", lines);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(slideXml(file, 2)).toContain("Hoe in May");
  expect(slideXml(file, 2)).toContain("Work");
});

it("leaves it on its slide, its line back, where the new slide is not added", async () => {
  const file = await plots("cards");
  const was = slideXml(file, 2);
  newSlide(file, "02a.md", "More leeks", cut(file, kept), "Leeks and beans");
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(1);
  expect(slideXml(file, 2)).toBe(was);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^\{\w+\} group "Pieces"/mu);
});

it("keeps a copy's colours where the new slide's own shapes change which colours are the deck's usual ones", async () => {
  const file = await plots("cards");
  const [own, was] = [readFileSync(slidePath(file, 2), "utf8"), drawn(slideXml(file, 2))];
  const cards = cut(file, kept);
  writeFileSync(slidePath(file, 2), own);
  const row = [0, 1, 2, 3, 4, 5, 6, 7].map((k) => `rectangle · x ${(0.6 + 1.5 * k).toFixed(2)} y 5.00 w 1.40 h 0.80 · fill accent1 · words bg1 · text 16 pt: Row ${k + 1}`);
  newSlide(file, "02a.md", "More leeks", [...cards, ...row]);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(s.text).not.toContain("the usual");
  expect(drawn(slideXml(file, 3)).filter((x) => /Sow|Weed/u.test(x))).toEqual(was.filter((x) => /Sow|Weed/u.test(x)));
});
