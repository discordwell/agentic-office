// A new slide's title, subtitle or other placeholder written with nothing after its name holds nothing else of the
// slide back: everything typed is made, and the slide has no placeholder there for a viewer to find empty. So it is
// with a title or subtitle no line names, with any place no line names beside a text box, on the title slide ao new
// gives a deck, and on a copied slide whose title is cleared. The slides made with no title are named once, in one line
// at the save's end.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideOf } from "./testing/new-deck.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

const BOX = "text box · x 6.00 y 2.00 w 5.00 h 1.00: Loaded at the north quay";
const LOW = "text box · x 0.60 y 6.20 w 5.00 h 0.40 · text 14 pt: Tide at six";
const PICTURE = "picture · x 1.00 y 2.00 w 4.00 h 3.00: barge.png\n  alt: The barge at the lock";

const FOOT = ["sldNum", "ftr", "dt"];

/** What slide n holds but its number: its placeholders by type, how many are empty, its other pieces and all its words. */
function held(file: string, n: number): { readonly full: string[]; readonly empty: number; readonly others: string[]; readonly words: string } {
  const pieces = slideOf(file, n).slide.pieces.filter((p) => !FOOT.includes(p.placeholder?.type ?? ""));
  const wordsIn = (p: (typeof pieces)[number]): string =>
    (p.text?.paragraphs ?? []).map((x) => x.runs.map((r) => ("text" in r ? r.text : "")).join("")).join(" / ");
  const own = pieces.filter((p) => p.placeholder !== null);
  const isFull = (p: (typeof pieces)[number]): boolean => p.kind !== "text" && p.kind !== "shape" ? true : wordsIn(p).trim() !== "";
  return {
    full: own.filter(isFull).map((p) => (p.placeholder?.type ?? "").replace("ctrTitle", "title")),
    empty: own.filter((p) => !isFull(p)).length,
    others: pieces.filter((p) => p.placeholder === null).map((p) => p.kind),
    words: pieces.map(wordsIn).filter((w) => w !== "").join(" | "),
  };
}

/** The lines that say slides have no title: a ⚑ a slide, or the deck's one. */
const untitled = (text: string): string[] => text.split("\n").filter((l) => /ha(?:s|ve) no title/u.test(l));

describe("a new slide", () => {
  it.each([
    ["title", `# slide · layout "Title Only"\ntitle:\n${BOX}`, { full: [], others: ["text"], words: "Loaded at the north quay" }],
    ["title over a list", '# slide · layout "Title and Content"\ntitle: \ncontent:\n  • Two locks\n  • Three crews', { full: ["obj"], others: [], words: "Two locks / Three crews" }],
    ["subtitle", `# slide · layout "Title Slide"\nkicker: Lock crew\ntitle: Barge log\nsubtitle:\n${BOX}`, { full: ["body", "title"], others: ["text"], words: "Lock crew | Barge log | Loaded at the north quay" }],
    ["right side", '# slide · layout "Two Content"\ntitle: Quays\nleft:\n  • North\nright:', { full: ["title", "obj"], others: [], words: "Quays | North" }],
    ["title no line names", `# slide · layout "Title Only"\n${BOX}`, { full: [], others: ["text"], words: "Loaded at the north quay" }],
    ["content", `# slide · layout "Title and Content"\ntitle: Quays\ncontent:\n${BOX}`, { full: ["title"], others: ["text"], words: "Quays | Loaded at the north quay" }],
    ["content no line names", `# slide · layout "Title and Content"\ntitle: Quays\n${BOX}\n${LOW}`, { full: ["title"], others: ["text", "text"], words: "Quays | Loaded at the north quay | Tide at six" }],
    ["side no line names", `# slide · layout "Two Content"\ntitle: Quays\nleft:\n  • North\n${BOX}`, { full: ["title", "obj"], others: ["text"], words: "Quays | North | Loaded at the north quay" }],
    ["side beside a table that takes the other", `# slide · layout "Two Content"\ntitle: Quays\ntable\n  | Quay | Depth |\n  | North | 2.1 m |\n${LOW}`, { full: ["title", "obj"], others: ["text"], words: "Quays | Tide at six" }],
  ])("with an empty %s is made with the rest, and without that placeholder", async (_, slide, now) => {
    const { file, saved } = await newDeck(slide);
    expect(saved).not.toMatch(/ot written/u);
    expect(held(file, 2)).toEqual({ ...now, empty: 0 });
  });

  it("with words for its title alone keeps its content's place for a later save", async () => {
    const { file } = await newDeck('# slide · layout "Title and Content"\ntitle: Quays');
    expect(held(file, 2)).toEqual({ full: ["title"], empty: 1, others: [], words: "Quays" });
  });

  it("with an empty title keeps its cards, its table and its picture, and can be hidden", async () => {
    const { file, saved } = await newDeck(
      '# slide · layout "Title and Content" · hidden\ntitle:\ncontent: pieces · row\n  - heading: May\n    text: 40 crates\n  - heading: June\n    text: 60 crates',
      '# slide · layout "Title and Content"\ntitle:\ntable\n  | Quay | Depth |\n  | North | 2.1 m |',
    );
    expect(saved).not.toMatch(/ot written/u);
    expect([held(file, 2), held(file, 3)].map((h) => [h.empty, h.full.includes("title")])).toEqual([[0, false], [0, false]]);
    expect(slideOf(file, 2).slide.hidden).toBe(true);
    expect(held(file, 2).others).toEqual(["group"]);
  });

  it("names the slides with no title in one line, whatever their number", async () => {
    const slides = Array.from({ length: 10 }, (_, i) => `# slide · layout "Title Only"\ntitle:${i === 4 ? " Quay list" : ""}\n${BOX} ${i + 1}`);
    const { file, saved } = await newDeck(...slides);
    expect(saved).not.toMatch(/ot written/u);
    expect(Array.from({ length: 10 }, (_, i) => held(file, i + 2).words.endsWith(`quay ${i + 1}`))).toEqual(slides.map(() => true));
    expect(untitled(saved)).toEqual([expect.stringMatching(/^Slides 2-5, 7-11 have no title/u)]);
    expect(saved).not.toContain("still to answer");
    const again = await ao("save", file);
    expect(untitled(again.text)).toEqual([]);
  });
});

it("fills the title slide of a new deck in part, with a picture and a text box, and leaves its empty places out", async () => {
  const { file } = await newDeck();
  writeFileSync(join(dirname(file), "barge.png"), framedSquarePng(60, 10, 50));
  const path = slidePath(file, 1);
  const typed = readFileSync(path, "utf8")
    .replace(/^(\{\w+\} title · [^\n]*: )$/mu, "$1Barge log")
    .replace(/^notes/mu, `${BOX}\n${PICTURE}\nnotes`);
  writeFileSync(path, typed);
  const { exit, text } = await ao("save", file);
  expect([exit, /ot written/u.test(text)]).toEqual([0, false]);
  const now = held(file, 1);
  expect({ ...now, others: [...now.others].sort() }).toEqual({
    full: ["title"],
    empty: 0,
    others: ["picture", "text"],
    words: "Barge log | Loaded at the north quay",
  });
  expect(untitled(text)).toEqual([]);
  expect(text.match(/\{\w+\} (?:kicker|subtitle) left out, as it is empty$/gmu)).toHaveLength(2);
});

it.each([
  ["its words deleted", (s: string) => s.replace(/^(\{\w+\} title · [^\n]*)\n {2}\{\w+\} Crews$/mu, "$1:")],
  ["written with nothing", (s: string) => s.replace(/^\{\w+\} title · [^\n]*\n {2}\{\w+\} Crews$/mu, "title:")],
])("copies a slide with its title cleared, %s, and all else it changes", async (_, cleared) => {
  const { file } = await newDeck('# slide · layout "Title and Content"\ntitle: Crews\ncontent:\n  • Three crews\n  • Two locks');
  const text = readFileSync(slidePath(file, 2), "utf8");
  const copy = cleared(text).replace("Three crews", "Four crews").replace(/^notes/mu, `${BOX}\nnotes`);
  expect(copy).not.toContain("Crews");
  writeFileSync(join(`${file}.ao`, "slides/02a.md"), copy);
  const { exit, text: saved } = await ao("save", file);
  expect([exit, /ot written/u.test(saved)]).toEqual([0, false]);
  expect(held(file, 2).words).toBe("Crews | Three crews / Two locks");
  expect(held(file, 3)).toEqual({ full: ["obj"], empty: 0, others: ["text"], words: "Four crews / Two locks | Loaded at the north quay" });
  expect(untitled(saved)).toEqual([expect.stringMatching(/^Slide 3 has no title/u)]);
  expect(saved).not.toContain("took out of the file");
});
