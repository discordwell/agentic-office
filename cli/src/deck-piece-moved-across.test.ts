// A piece's lines cut from its slide's file and put on another slide's, with their anchors as the folder shows them or
// without: the piece is there after one save, its look, its picture and its joins with it, with what its lines change,
// and gone from its own slide, whose file may be deleted in the same save. It is gone only once it stands there.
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

/** A deck whose slide 2 holds the piece, slide 3 a title alone. */
async function plots(piece: keyof typeof PIECES): Promise<string> {
  const file = written("Plots.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "..", "dot.png"), DOT);
  const slides = { "01a.md": ["title: Leek rows", ...PIECES[piece]], "01b.md": ["title: Bean rows"] };
  for (const [f, lines] of Object.entries(slides))
    writeFileSync(join(`${file}.ao`, "slides", f), `${['# slide · layout "Title Only"', ...lines].join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

/** Slide 2's piece cut from its file, `as` its lines are to read, put on slide 3's before its notes. */
function moved(file: string, as: (line: string) => string): void {
  const [from, to] = [slidePath(file, 2), slidePath(file, 3)];
  const all = readFileSync(from, "utf8").split("\n");
  const at = all.findIndex((l) => /^\{\w+\} (?:group|table|text box|picture)\b/u.test(l));
  const end = all.findIndex((l, i) => i > at && !l.startsWith("  "));
  writeFileSync(from, [...all.slice(0, at), ...all.slice(end)].join("\n"));
  const lines = all.slice(at, end).filter((l) => !/^\s*⚑/u.test(l)).map(as);
  writeFileSync(to, readFileSync(to, "utf8").replace(/^notes \{/mu, () => `${lines.join("\n")}\nnotes {`));
}

const slideXml = (file: string, n: number): string => deckPart(file, `/ppt/slides/slide${n}.xml`);
/** The slide's pieces but its title and number: each one's XML without its ids, its place and its slide's relationships. */
const drawn = (xml: string): string[] =>
  [...xml.matchAll(/<p:(sp|pic|graphicFrame|cxnSp)>.*?<\/p:\1>/gsu)]
    .map((m) => m[0])
    .filter((x) => !x.includes("<p:ph "))
    .map((x) => x.replace(/ (?:id|idx|r:embed|val)="[^"]*"/gu, "").replace(/<(p:nv\w+Pr|a:ext uri)>?.*?<\/(?:p:nv\w+Pr|a:ext)>/gsu, ""));

const KINDS = Object.keys(PIECES) as (keyof typeof PIECES)[];

describe.each([
  ["with their anchors", (l: string) => l],
  ["without their anchors", (l: string) => l.replace(/\{\w+\} ?/gu, "")],
] as const)("a piece's lines cut and put on another slide %s", (_, as) => {
  it.each(KINDS)("move it there in one save: %s", async (kind) => {
    const file = await plots(kind);
    const was = drawn(slideXml(file, 2));
    expect(was.length).toBeGreaterThan(0);
    moved(file, as);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(drawn(slideXml(file, 3))).toEqual(was);
    expect(drawn(slideXml(file, 2))).toEqual([]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to/u);
  });
});

it("writes what the moved lines change", async () => {
  const file = await plots("cards");
  moved(file, (l) => l.replace("Hoe in May", "Hoe in June"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(slideXml(file, 3)).toContain("Hoe in June");
  expect(slideXml(file, 2)).not.toContain("Hoe in");
});

it("moves it from a slide whose file goes with it", async () => {
  const file = await plots("table");
  const was = drawn(slideXml(file, 2));
  moved(file, (l) => l);
  rmSync(slidePath(file, 2));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(s.text).toMatch(/slide \{\w+\} deleted: Leek rows$/mu);
  expect(drawn(slideXml(file, 3))).toEqual(was);
});

it("leaves it on its slide where its line there is not written", async () => {
  const file = await plots("text box");
  const was = slideXml(file, 2);
  moved(file, (l) => l.replace(/ x [\d.]+/u, " x 99999.00"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(1);
  expect(slideXml(file, 2)).toBe(was);
  expect(slideXml(file, 3)).not.toContain("Hedge by the wall");
});
