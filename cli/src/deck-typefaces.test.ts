// A typeface or a colour the whole deck has is its own look, said once in deck.md, and a piece is asked back only to
// a look it had.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, type GSlide, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});

describe("the deck's own typefaces", () => {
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
    const open = await ao("open", file);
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

    it("flag neither a head line in the deck's nor the line under it in the theme's, in one placeholder", async () => {
      const led: Faces = { title: "Candara", cards: false, lead: "Candara" };
      const { flags, deckMd } = await opened([led, led, led, led]);
      expect(flags.flat()).toEqual([]);
      expect(ownFaces(deckMd)).toEqual([
        "The deck's own typefaces: Candara in titles and body text. The theme's fonts are Cambria and Calibri.",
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
  });
});

describe("a theme's colour written in digits", () => {
  /** Three slides of a 28 pt text box in the theme's text colour, then a filled tile whose words are `rgb`. */
  const survey = (rgb: string): Uint8Array => {
    const counts: GSlide[] = [2, 3, 4].map((n) => ({
      layout: "Title Only",
      pieces: [
        title(`Sheet ${n} of the strandline count`),
        {
          kind: "shape",
          name: "TextBox 2",
          textBox: true,
          box: box(0.9, 2.6, 11.5, 1.0),
          body: { paras: [{ runs: [{ text: `Groyne count ${n}1 at the far bank`, size: 28 }] }] },
        },
      ],
    }));
    return writePptx({
      title: "Strandline",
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
        major: "Calibri Light",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        ...counts,
        {
          layout: "Title Only",
          pieces: [
            title("Driftwood tally"),
            {
              kind: "shape",
              name: "Rounded Rectangle 2",
              geom: "roundRect",
              fill: { slot: "accent1" },
              box: box(7.4, 2.4, 4.4, 2.6),
              body: {
                paras: [{ runs: [{ text: "4.7 crates per barrow", size: 28, bold: true, color: { rgb } }] }],
              },
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });
  };

  it("names no off-theme ⚑ at open for words whose hex is the theme's own white", async () => {
    const file = written("Strandline.pptx", survey("FFFFFF"));
    expect((await ao("open", file)).exit).toBe(0);
    const opened = readFileSync(slidePath(file, 4), "utf8");
    expect(opened).not.toMatch(/⚑ colour FFFFFF, not a theme colour/u);
    // White on the card's accent1 reads: no departure from the class's dark words is named.
    expect(opened).not.toMatch(/⚑ in colour FFFFFF where the deck's .* in colour tx1$/mu);
  });

  it("still names words whose hex is no theme colour", async () => {
    const file = written("Strandline two.pptx", survey("FEFEFA"));
    expect((await ao("open", file)).exit).toBe(0);
    expect(readFileSync(slidePath(file, 4), "utf8")).toMatch(/⚑ colour FEFEFA, not a theme colour/u);
  });
});

describe("a look the piece never had", () => {
  const BACK = "(delete this line to put it back)";

  const THEME = {
    name: "Office",
    colors: {
      dk1: "000000",
      lt1: "FFFFFF",
      dk2: "44546A",
      lt2: "E7E6E6",
      accent1: "1F5C8A",
      accent2: "ED7D31",
      accent3: "A5A5A5",
      accent4: "FFC000",
      accent5: "5B9BD5",
      accent6: "70AD47",
      hlink: "0563C1",
      folHlink: "954F72",
    },
    major: "Calibri Light",
    minor: "Calibri",
  } as const;

  const caption = (text: string): GSlide => ({
    layout: "Title Only",
    pieces: [
      title(`Sheet of the quartz tally, ${text}`),
      {
        kind: "shape",
        name: "TextBox 2",
        textBox: true,
        box: box(0.9, 2.6, 11.5, 1.0),
        body: { paras: [{ runs: [{ text: `Barrow count at ${text}`, size: 28 }] }] },
      },
    ],
  });

  /** Three slides of dark captions, then a dark tile whose words are white by hex. */
  const tiles = (): Uint8Array =>
    writePptx({
      title: "Tilework",
      theme: THEME,
      sectionTitleSize: 40,
      slides: [
        caption("the north pit"),
        caption("the east pit"),
        caption("the south pit"),
        {
          layout: "Title Only",
          pieces: [
            title("Quartz per barrow"),
            {
              kind: "shape",
              name: "Rounded Rectangle 2",
              geom: "roundRect",
              box: box(7.4, 2.4, 4.4, 2.6),
              fill: { slot: "accent1" },
              body: { paras: [{ runs: [{ text: "4.7 crates", size: 28, color: { rgb: "FFFFFF" } }] }] },
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  it("offers no put back to the class's colour of words that were white before the save set them", async () => {
    const file = written("Tilework.pptx", tiles());
    expect((await ao("open", file)).exit).toBe(0);
    const path = slidePath(file, 4);
    const opened = readFileSync(path, "utf8");
    expect(opened).toMatch(/ words FFFFFF on accent1: 4\.7 crates$/mu);
    writeFileSync(path, opened.replace(/ words FFFFFF on accent1: 4\.7/u, " words lt1 on accent1: 4.7"));
    expect((await ao("save", file)).exit).toBeLessThanOrEqual(1);
    const set = readFileSync(path, "utf8");
    const flags = set.split("\n").filter((l) => l.trim().startsWith("⚑ colour"));
    expect({ flags: flags.length > 0, offers: flags.filter((l) => l.endsWith(BACK)) }).toEqual({
      flags: false,
      offers: [],
    });
    writeFileSync(path, set.split("\n").filter((l) => !l.trim().startsWith("⚑ colour")).join("\n"));
    const s = await ao("save", file);
    expect(s.text).not.toContain("put back");
    expect(readFileSync(path, "utf8")).toMatch(/ words lt1 on accent1[^:]*: 4\.7 crates$/mu);
  });
});

describe("a colour two of the theme's places share", () => {
  /** The theme colour or hex each run of the slide's paragraph that holds `words` is written in. */
  function runColours(file: string, words: string): string[] {
    const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const x = o.ok ? partXml(o.doc, "/ppt/slides/slide1.xml") : undefined;
    const xml = x?.ok === true ? x.xml.text : "";
    const para = [...xml.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((m) => m[0]).find((p) => p.includes(words)) ?? "";
    return [...para.matchAll(/<a:solidFill><a:(?:schemeClr|srgbClr) val="(\w+)"/gu)].map((m) => m[1] ?? "");
  }

  /** A starter deck's cover with a kicker (its class colour accent2), then accent1 and accent2 set to one hex. */
  async function rebranded(kicker: string): Promise<string> {
    const file = written("Wintering list.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    edit(file, 1, /^\{[a-z0-9]+\} kicker · /u, (l) => `${l.trimEnd()} Oarsmen's notice`);
    edit(file, 1, /^\{[a-z0-9]+\} title · /u, (l) => `${l.trimEnd()} Wintering list`);
    expect((await ao("save", file)).exit).toBe(0);
    const theme = join(`${file}.ao`, "theme.md");
    writeFileSync(
      theme,
      readFileSync(theme, "utf8").replace("accent1 1F5C8A", "accent1 C05A1F").replace("accent2 E08A2E", "accent2 C05A1F"),
    );
    edit(file, 1, /^\{[a-z0-9]+\} kicker · /u, (l) => l.replace(/ · fits/u, ` · fits · words ${kicker} on 14304A`));
    expect((await ao("save", file)).text).not.toContain("Not written");
    return file;
  }

  it("writes a hex its class's theme colour shares as that colour, with no departure named", async () => {
    const file = await rebranded("C05A1F");
    // The class's accent2, stated or left to the class.
    expect(runColours(file, "notice").filter((c) => c !== "accent2")).toEqual([]);
    expect(await reread(file, 1)).not.toMatch(/⚑ in colour accent1 where/u);
  });
});
