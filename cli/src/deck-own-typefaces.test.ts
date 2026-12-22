// A deck's own typefaces, those its titles, card heads and card texts have throughout though the theme names others,
// are said once in deck.md and flagged on no piece; a typeface on one or two boxes, and a title in another face than
// the deck's titles, stand apart and keep their ⚑.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { openedAsMade, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** What a slide shows: its title's face, its cards' heads' and texts' (none: the theme's), and one more box's. */
interface Faces {
  /** false: the slide has no cards. */
  readonly cards?: false;
  readonly title?: string;
  readonly head?: string;
  readonly text?: string;
  readonly odd?: string;
  /** Its content placeholder in place of cards: a line in this face over one in the theme's. */
  readonly lead?: string;
}

const textBox = (x: number, y: number, words: string, size: number, font?: string): GPiece => ({
  kind: "shape",
  name: "Card",
  textBox: true,
  box: box(x, y, 3.6, 0.6),
  body: { paras: [{ runs: [{ text: words, size, ...(font === undefined ? {} : { font }) }] }] },
});

const slide = (f: Faces, n: number): GSlide => ({
  layout: f.lead === undefined ? "Title Only" : "Title and Content",
  pieces: [
    {
      kind: "shape",
      name: "Title 1",
      ph: { type: "title", idx: 0 },
      body: {
        paras: [{ runs: [{ text: `Part ${n}`, ...(f.title === undefined ? {} : { font: f.title }) }] }],
      },
    },
    ...(f.cards === false ? [] : [0, 1, 2]).flatMap((k) => [
      textBox(0.9 + 3.9 * k, 2.2, "Lending floats", 16, f.head),
      textBox(0.9 + 3.9 * k, 2.9, "Open from six until nine", 12, f.text),
    ]),
    ...(f.lead === undefined
      ? []
      : [
          {
            kind: "shape" as const,
            name: "Content 2",
            ph: { type: "obj" as const, idx: 1 },
            body: {
              paras: [
                { runs: [{ text: "Lending floats", font: f.lead }] },
                { runs: [{ text: "Open from six until nine" }] },
              ],
            },
          },
        ]),
    ...(f.odd === undefined ? [] : [textBox(0.9, 5, "Ask at the desk", 12, f.odd)]),
  ],
});

/** Each slide's ⚑ lines of a typeface, and deck.md, as ao open lays the deck out; its theme's fonts are Cambria and Calibri. */
async function opened(slides: readonly Faces[]): Promise<{ flags: string[][]; deckMd: string }> {
  const bytes = writePptx({
    title: "Pool notes",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Cambria",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: slides.map((f, i) => slide(f, i + 1)),
    charts: [],
    media: [],
  });
  const file = written("Pool notes.pptx", bytes);
  const open = await openedAsMade(file);
  expect(open.exit, open.text).toBe(0);
  const flags = slides.map((_, i) =>
    readFileSync(slidePath(file, i + 1), "utf8")
      .split("\n")
      .filter((l) => l.includes("⚑ font ")),
  );
  return { flags, deckMd: readFileSync(join(`${file}.ao`, "deck.md"), "utf8") };
}

const HOUSE: Faces = { title: "Candara", head: "Candara", text: "Verdana" };
const ownFaces = (deckMd: string): string[] =>
  deckMd.split("\n").filter((l) => l.startsWith("The deck's own typefaces: "));

describe("typefaces a deck uses throughout that are not its theme's", () => {
  it("are said once in deck.md, with what is in each and the theme's fonts, and flagged on no piece", async () => {
    const { flags, deckMd } = await opened([HOUSE, HOUSE, HOUSE, HOUSE, HOUSE, HOUSE]);
    expect(flags.flat()).toEqual([]);
    expect(ownFaces(deckMd)).toEqual([
      "The deck's own typefaces: Candara in titles and text boxes of 16 pt; Verdana in text boxes of 12 pt. The theme's fonts are Cambria and Calibri.",
    ]);
  });

  it("flag no card text left in the theme's own font beside heads in the deck's", async () => {
    const mixed: Faces = { title: "Candara", head: "Candara" };
    const { flags, deckMd } = await opened([mixed, mixed, mixed, mixed, mixed, mixed]);
    expect(flags.flat()).toEqual([]);
    expect(ownFaces(deckMd)).toEqual([
      "The deck's own typefaces: Candara in titles and text boxes of 16 pt. The theme's fonts are Cambria and Calibri.",
    ]);
  });

  it("flag neither a head line in the deck's nor the line under it in the theme's, in one placeholder", async () => {
    const led: Faces = { title: "Candara", cards: false, lead: "Candara" };
    const { flags, deckMd } = await opened([led, led, led, led]);
    expect(flags.flat()).toEqual([]);
    expect(ownFaces(deckMd)).toEqual([
      "The deck's own typefaces: Candara in titles and body text. The theme's fonts are Cambria and Calibri.",
    ]);
  });

  it("hold for cards on a few of the slides, each kind of box in one face throughout", async () => {
    const plain = [1, 2, 3, 4, 5, 6, 7, 8].map((): Faces => ({ cards: false }));
    const cards: Faces = { head: "Candara", text: "Verdana" };
    const { flags, deckMd } = await opened([...plain, cards, cards, cards]);
    expect(flags.flat()).toEqual([]);
    expect(ownFaces(deckMd)).toEqual([
      "The deck's own typefaces: Candara in text boxes of 16 pt; Verdana in text boxes of 12 pt. The theme's fonts are Cambria and Calibri.",
    ]);
  });
});

describe("a typeface that stands apart", () => {
  it("keeps its ⚑ on the one box or two that have it", async () => {
    const { flags, deckMd } = await opened([
      HOUSE,
      { ...HOUSE, odd: "Tahoma" },
      HOUSE,
      { ...HOUSE, odd: "Tahoma" },
      HOUSE,
      HOUSE,
    ]);
    expect(flags.map((x) => x.length)).toEqual([0, 1, 0, 1, 0, 0]);
    expect(flags[1]?.[0]).toMatch(/⚑ font Tahoma, not a theme font/u);
    expect(ownFaces(deckMd).join()).not.toContain("Tahoma");
  });

  it("keeps its ⚑ on a title in the face of the deck's card texts", async () => {
    const { flags } = await opened([HOUSE, HOUSE, { ...HOUSE, title: "Verdana" }, HOUSE, HOUSE, HOUSE]);
    expect(flags.map((x) => x.length)).toEqual([0, 0, 1, 0, 0, 0]);
    expect(flags[2]?.[0]).toMatch(/⚑ font Verdana/u);
  });

  it("says no line of the deck's own typefaces where all its words are in the theme's fonts", async () => {
    const { flags, deckMd } = await opened([{}, {}, { odd: "Tahoma" }, {}]);
    expect(flags.map((x) => x.length)).toEqual([0, 0, 1, 0]);
    expect(ownFaces(deckMd)).toEqual([]);
  });
});
