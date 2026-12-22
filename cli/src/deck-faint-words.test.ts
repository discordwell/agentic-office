// Words too close in colour to what is behind them are named with a colour that reads, on a slide's fill, a table's
// style or a see-through piece.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, type GSlide, writePptx } from "@agentic-office/bench/generator/pptx";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { freeFile } from "./testing/like-deck.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const TABLE = / content · table 4 × 3 · /u;

const linesOf = (file: string): string[] => readFileSync(slidePath(file, 2), "utf8").split("\n");

const flagsOf = (file: string): string[] => linesOf(file).filter((l) => l.includes("⚑"));

const deckSays = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "deck.md"), "utf8").split("\n").filter((l) => /hard to read/u.test(l));

describe("on a slide", () => {
  const TEAL = "22AC9F";

  const HARD = /hard to read/u;

  const title = (text: string): GPiece => ({
    kind: "shape",
    name: "Title 1",
    ph: { type: "title", idx: 0 },
    body: { paras: [{ runs: [{ text }] }] },
  });

  /** The slide's number in white, 12 pt, on a chip in the titles' colour. */
  const number = (n: number): GPiece[] => [
    { kind: "shape", name: "Chip 8", box: box(12.2, 6.9, 0.6, 0.4), fill: { slot: "tx2" } },
    {
      kind: "shape",
      name: "Number 9",
      ph: { type: "sldNum", idx: 12 },
      box: box(12.2, 6.9, 0.6, 0.4),
      body: { paras: [{ runs: [{ text: `${n}`, field: "slidenum", size: 12, color: { rgb: "FFFFFF" } }] }] },
    },
  ];

  const words = (text: string, y: number, color: string): GPiece => ({
    kind: "shape",
    name: "TextBox 4",
    textBox: true,
    box: box(0.92, y, 6, 0.6),
    body: { paras: [{ runs: [{ text, size: 20, color: { rgb: color } }] }] },
  });

  /** Three slides with teal titles from the master and white numbers on teal; white words on a pale picture on the last. */
  function deck(): string {
    const slide = (n: number, name: string, more: readonly GPiece[]): GSlide => ({
      layout: "Title Only",
      pieces: [title(name), ...more, ...number(n)],
    });
    return written(
      "Thwart.pptx",
      writePptx({
        title: "Thwart",
        theme: {
          name: "Office",
          colors: {
            dk1: "000000",
            lt1: "FFFFFF",
            dk2: TEAL,
            lt2: "E7E6E6",
            accent1: "1F4E79",
            accent2: "C55A11",
            accent3: "A5A5A5",
            accent4: "FFC000",
            accent5: "5B9BD5",
            accent6: "70AD47",
            hlink: "0563C1",
            folHlink: "954F72",
          },
          major: "Calibri",
          minor: "Calibri",
        },
        sectionTitleSize: 40,
        slides: [
          slide(1, "Thwart by thwart", [words("Rowers sit on the third", 2.4, "000000")]),
          slide(2, "Rowlock wear", [words("Oars rub at the pin", 2.4, "000000")]),
          slide(3, "Bilge water", [
            { kind: "picture", name: "Picture 3", box: box(0.92, 2.2, 8, 3), media: 0, alt: "a pale wall" },
            words("Lamps lit from six", 3, "FFFFFF"),
          ]),
        ],
        charts: [],
        media: [{ w: 80, h: 30, bands: ["F0F0F0"] }],
      }),
    );
  }

  const flagsOn = (file: string, n: number): string[] =>
    readFileSync(slidePath(file, n), "utf8").split("\n").filter((l) => HARD.test(l)).map((l) => l.trim());

  it("flags a piece a save colours so, with the line that mends it", async () => {
    const file = deck();
    await ao("open", file);
    edit(file, 1, /Rowers sit/u, (l) => l.replace(/ · words \S+ on [^\s:]+|(?=: Rowers)/u, " · words tx2 on FFFFFF"));
    pieceAdded(file, 2, "text box · x 0.92 y 4.00 w 6.00 h 0.60 · words lt1 on tx2: Jackets hang by the door");
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    const flag =
      "⚑ these words are hard to read, at 2.8 to 1 against what is behind them where 3 to 1 is the least for words this " +
      "large: write `words tx1` in its line";
    expect([1, 2].map((n) => flagsOn(file, n))).toEqual([[flag], [flag]]);
    expect(saved.text.split("\n").filter((l) => HARD.test(l)).length).toBe(2);
    edit(file, 1, /Rowers sit/u, (l) => l.replace(/words \S+(?=:)/u, "words tx1"));
    edit(file, 2, /Jackets hang/u, (l) => l.replace(/words \S+ on [^\s:]+/u, "words tx1"));
    expect((await ao("save", file)).exit).toBe(0);
    expect([1, 2].flatMap((n) => flagsOn(file, n))).toEqual([]);
  });

  it("says in the answer which words a theme's new colours leave hard to read", async () => {
    const file = deck();
    await ao("open", file);
    const theme = join(`${file}.ao`, "theme.md");
    const recoloured = readFileSync(theme, "utf8").replace(`dk2 ${TEAL}`, "dk2 F4C430");
    writeFileSync(theme, recoloured);
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    const line = recoloured.split("\n").findIndex((l) => l.startsWith("colours: ")) + 1;
    expect(saved.text.split("\n").filter((l) => HARD.test(l))).toEqual([
      `- theme.md line ${line}: ⚑ in these colours some words are hard to read, at under 3 to 1 against what is behind them, or ` +
        "4.5 to 1 where they are small: titles F4C430 on FFFFFF (1.6 to 1) on slides 1-3; slide numbers FFFFFF on F4C430 (1.6 to 1) " +
        "on slides 1-3: write a colour here that stands out more, or, where it must stay, `words tx1` in those pieces' lines",
    ]);
    expect(saved.text).not.toContain("No fault new since ao open");
  });
});

describe("in a row a save fills", () => {
  /** A new deck whose slide 2 holds a table of four rows of dark words, two of them on no fill of their own. */
  async function lanterns(): Promise<string> {
    const file = written("Lanterns.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const rows = ["Lantern | Wick | Glaze", "Pewter | Braided | Clear", "Enamel | Woven | Amber", "Copper | Plaited | Clear"];
    const lines = rows.map((l) => `  | ${l} |`);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      ['# slide · layout "Title and Content"', "title: Lanterns", "content:", ...lines, ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** The save's answer after the facts of the table's line are changed. */
  async function saved(file: string, to: (line: string) => string): Promise<string> {
    edit(file, 2, TABLE, to);
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(0);
    return text;
  }

  it("names a row filled dark under dark words, with the entry that turns its words light", async () => {
    const file = await lanterns();
    const text = await saved(file, (l) => `${l} · cell fills row 3 1F3A5F`);
    const flags = flagsOf(file);
    expect(flags).toHaveLength(1);
    expect(flags[0]).toMatch(
      /^ {2}⚑ the words of row 3 \([0-9A-F]{6} on 1F3A5F, 1\.\d to 1\) are hard to read on their fill, .*: write `cell text row 3 bg1` in its line$/u,
    );
    expect(text).toContain(flags[0]?.trim());
    expect(deckSays(file).join("\n")).toMatch(/: table cells [0-9A-F]{6} on 1F3A5F \(1\.\d to 1\) on slide 2\. /u);
    await saved(file, (l) => `${l} · cell text row 3 bg1`);
    expect({ flags: flagsOf(file), deck: deckSays(file) }).toEqual({ flags: [], deck: [] });
  });
});

describe("on a fill the table's style gives", () => {
  /** A new deck whose slide 2 holds a table of four rows with no fill or colour of its cells' own. */
  async function floats(): Promise<string> {
    const file = written("Floats.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const rows = ["Float | Cord | Paint", "Cork | Hemp | Red", "Glass | Cotton | Green", "Balsa | Nylon | White"];
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      ['# slide · layout "Title and Content"', "title: Floats", "content:", ...rows.map((l) => `  | ${l} |`), ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** The save's answer after the facts of the table's line are changed. */
  async function saved(file: string, to: (line: string) => string): Promise<string> {
    edit(file, 2, TABLE, to);
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    return text;
  }

  it("names a row whose words are given a colour near the fill its table's style gives it", async () => {
    const file = await floats();
    expect({ flags: flagsOf(file), deck: deckSays(file) }).toEqual({ flags: [], deck: [] });
    const text = await saved(file, (l) => `${l} · cell text row 2 A6A6A6`);
    const flags = flagsOf(file);
    expect(flags).toHaveLength(1);
    expect(flags[0]).toMatch(
      /^ {2}⚑ the words of row 2 \(A6A6A6 on FFFFFF, 2\.4 to 1\) are hard to read on their fill, .*: write `cell text row 2 tx1` in its line$/u,
    );
    expect(text).toContain(flags[0]?.trim());
    expect(deckSays(file).join("\n")).toMatch(/: table cells A6A6A6 on FFFFFF \(2\.4 to 1\) on slide 2\. /u);
    await saved(file, (l) => `${l} · cell text row 2 tx1`);
    expect({ flags: flagsOf(file), deck: deckSays(file) }).toEqual({ flags: [], deck: [] });
  });

  const SLIDE = "/ppt/slides/slide2.xml" as PartName;

  /** The deck with a part rewritten, open anew. */
  async function reopened(file: string, part: PartName, to: (xml: string) => string): Promise<void> {
    await ao("close", file);
    writeFileSync(file, partsRewritten(readFileSync(file), () => [part], to));
    expect((await ao("open", file)).exit).toBe(0);
  }

  it("names a row whose fill is taken off its table on a dark slide, where its words are the table's dark ones", async () => {
    const file = await floats();
    const dark = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="14213D"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>';
    await reopened(file, SLIDE, (xml) => xml.replace(/<p:cSld\b[^>]*>/u, (m) => m + dark));
    const ofCells = (): string[] => flagsOf(file).filter((l) => l.includes("the words of "));
    expect(ofCells()).toEqual([]);
    await saved(file, (l) => `${l} · cell fills row 3 none`);
    const flags = ofCells();
    expect(flags).toHaveLength(1);
    expect(flags[0]).toMatch(/ the words of row 3 \([0-9A-F]{6} on 14213D, 1\.\d to 1\) are hard to read on what is behind them, .*: write `cell text row 3 bg1` in its line$/u);
  });

  it("judges no header words by a style the file does not hold, which may well draw them light, and a body row's as before", async () => {
    const file = await floats();
    await reopened(file, SLIDE, (xml) => xml.replace(/(<a:tableStyleId>)[^<]*/u, "$1{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"));
    await saved(file, (l) => `${l} · cell fills row 1 14213D, row 3 14213D`);
    expect(flagsOf(file).map((l) => /the words of (row \d+)[^,]*, [^,]*\) are/u.exec(l)?.[1])).toEqual(["row 3"]);
  });
});

describe("numbers and bullets", () => {
  const slide = (title: string, ...lines: string[]): string =>
    ['# slide · layout "Title and Content"', `title: ${title}`, "content:", ...lines.map((l) => `  ${l}`)].join("\n");

  /** What deck.md says of faint words in a deck of a numbered list and a bulleted one, their marks in `colour`. */
  async function saidOf(colour: string): Promise<string> {
    const { file } = await newDeck(
      slide("The order of loading", "1. Load the shelves", "2. Close the door"),
      slide("What to bring", "• Gloves", "• An apron"),
    );
    await ao("close", file);
    const master = "/ppt/slideMasters/slideMaster1.xml" as PartName;
    const marked = partsRewritten(new Uint8Array(readFileSync(file)), () => [master], (xml) =>
      xml.replace(/<a:buClr>.*?<\/a:buClr>/gu, colour),
    );
    writeFileSync(file, marked);
    await ao("open", file);
    return readFileSync(join(`${file}.ao`, "deck.md"), "utf8").split("\n").find((l) => l.startsWith("Words hard to read")) ?? "";
  }

  const own = (hex: string): string => `<a:buClr><a:srgbClr val="${hex}"/></a:buClr>`;

  it("names marks that vanish, and no more than the numbers of those that are only faint", async () => {
    expect(await saidOf(own("F0F0F0"))).toMatch(/list numbers F0F0F0 on FFFFFF \(1\.1 to 1\) on slide 2; list bullets F0F0F0 on FFFFFF \(1\.1 to 1\) on slide 3/u);
    const faint = await saidOf(own("A0A0A0"));
    expect(faint).toContain("list numbers A0A0A0 on FFFFFF (2.6 to 1) on slide 2");
    expect(faint).not.toContain("bullets");
  });
});

describe("made pale on purpose", () => {
  const [LIT, DIM, LOST] = ["24303C", "A9B2BA", "D9C9A0"];

  const words = (text: string, x: number, y: number, w: number, color: string, size = 20): GPiece => ({
    kind: "shape",
    name: "TextBox 4",
    textBox: true,
    box: box(x, y, w, 0.9),
    body: { paras: [{ runs: [{ text, size, color: { rgb: color } }] }] },
  });

  /** One half of a comparison: its name and what is said of it, all in one colour. */
  const half = (x: number, name: string, about: string, color: string): GPiece[] => [words(name, x, 1.6, 5, color, 28), words(about, x, 2.8, 5, color)];

  const slide = (...pieces: readonly GPiece[]): GSlide => ({ layout: "Blank", pieces });

  function deck(...more: readonly GPiece[]): string {
    return written(
      "Ferry.pptx",
      writePptx({
        title: "Ferry",
        theme: {
          name: "Office",
          colors: {
            ...{ dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31" },
            ...{ accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" },
          },
          major: "Calibri",
          minor: "Calibri",
        },
        sectionTitleSize: 40,
        charts: [],
        media: [],
        slides: [
          slide(words("Bridge or ferry", 0.9, 3, 9, LIT, 40)),
          slide(...half(0.9, "Bridge", "Open all year", LIT), ...half(7, "Ferry", "Stops for ice", DIM)),
          slide(...half(0.9, "Bridge", "Nine years to build", DIM), ...half(7, "Ferry", "Sails in spring", LIT), ...more),
        ],
      }),
    );
  }

  const about = (file: string): string[] => readFileSync(join(`${file}.ao`, "deck.md"), "utf8").split("\n").filter((l) => /hard to read|dimming/u.test(l));

  it("names what a deck dims beside a piece like it as its design, and only the other pale words as hard to read", async () => {
    const file = deck(words("Prices of last winter", 0.9, 6, 3, LOST));
    await ao("open", file);
    expect(about(file)).toEqual([
      `The deck sets the piece a slide speaks of apart by dimming those like it: text boxes ${LIT}, the dimmed ones ${DIM}, on slides 2-3.`,
      expect.stringMatching(new RegExp(`^Words hard to read [^:]*: text boxes ${LOST} on FFFFFF \\([\\d.]+ to 1\\) on slide 3\\. `, "u")),
    ]);
  });

  it("names none of the other deck's own pale words in a deck made in its look, and the new ones", async () => {
    const file = freeFile("Tunnel.pptx");
    expect(await ao("new", file, "--like", deck())).toMatchObject({ exit: 0 });
    const layout = /^- "([^"]+)": /mu.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
    const line = (text: string, x: number, colour: string): string => `text box · x ${x}.00 y 5.20 w 4.00 h 0.60 · text 20 pt · words ${colour} on FFFFFF: ${text}`;
    const save = async (...lines: readonly string[]): Promise<string[]> => {
      writeFileSync(join(`${file}.ao`, "slides", "01.md"), [`# slide · layout "${layout}"`, ...lines].join("\n"));
      const r = await ao("save", file);
      expect(r.text).toContain("Saved");
      return about(file);
    };
    expect(await save(line("Dug from both ends", 1, LIT), line("Closed in floods", 7, DIM))).toEqual([]);
    expect(await save(line("Lit all night", 1, LIT), line("Shut at noon", 7, LOST))).toEqual([expect.stringContaining(`${LOST} on FFFFFF`)]);
  });
});

describe("on a see-through fill", () => {
  /** Slide 2 with a drawing of these shapes: its text, and what the save said. */
  async function drawn(...shapes: readonly string[]) {
    const { file, saved } = await newDeck(
      [
        '# slide · layout "Title Only"',
        "title: Tides at the bar",
        'drawing "Tides" · x 1.00 y 2.00 w 8.00 h 4.00',
        ...shapes.map((s) => `  ${s}`),
        "  alt: The tides",
      ].join("\n"),
    );
    return { saved, lines: readFileSync(slidePath(file, 2), "utf8").split("\n") };
  }

  const label = (x: number, words: string, more = ""): string =>
    `<text x="${x}" y="30" font-size="14" text-anchor="middle" ${more}>${words}</text>`;

  it("words on a fill a person sees through stand on the colour seen there", async () => {
    const { saved, lines } = await drawn(
      '<rect x="0" y="0" width="150" height="50" fill="#102030" fill-opacity="0.1"/>',
      label(75, "Low water", 'fill="#102030"'),
      '<rect x="200" y="0" width="300" height="250" fill="#000000"/>',
      '<rect x="220" y="0" width="150" height="50" fill="#FFFFFF" opacity="0.2"/>',
      label(295, "High water", 'fill="#FFFFFF"'),
    );
    expect(saved).not.toMatch(/hard(?:ly)? (?:to )?read|its own fill colour/u);
    expect(lines.find((l) => l.endsWith(": Low water"))).toContain("words 102030 on E7E9EA");
    expect(lines.find((l) => l.endsWith(": High water"))).toContain(" on 333333");
  });

  it("words faded into the slide are named as hard to read, in the colour seen", async () => {
    const { saved, lines } = await drawn(label(200, "Slack water", 'fill="#102030" opacity="0.3"'));
    expect(lines.find((l) => l.includes(": Slack water"))).toContain("words B7BCC1: ");
    expect(saved).toMatch(/text box: ⚑ these words are hard to read, at 1\.9 to 1/u);
  });
});
