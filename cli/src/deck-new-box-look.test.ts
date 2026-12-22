// A new text box has the look its line gives, and for the rest that of the deck's words like it, in a colour that
// reads where it stands.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import {
  box,
  type GPara,
  type GPiece,
  type GRun,
  type GSlide,
  writePptx,
} from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import {
  type DeckModel,
  drawColor,
  effectivePara,
  effectiveRun,
  masterOf,
  readDeck,
} from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { chartOpened } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});

describe("the look typed", () => {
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

  it("writes them on a new slide too", async () => {
    const file = await chartOpened([]);
    writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `# slide · layout "Title Only"\ntitle: How felt is made\n${LINES}\n`);
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/not written/iu);
    expect(exit).toBe(0);
    expect(looksOn(file, 2)).toEqual(LOOKS);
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
});

describe("the look of words near its size", () => {
  const THEME = {
    name: "Office",
    colors: {
      dk1: "1C1C1C",
      lt1: "FFFFFF",
      dk2: "23404A",
      lt2: "EEEEEE",
      accent1: "2B6F5E",
      accent2: "C46A1B",
      accent3: "777777",
      accent4: "5A4B8A",
      accent5: "A33B3B",
      accent6: "3B7DA3",
      hlink: "0563C1",
      folHlink: "954F72",
    },
    major: "Cambria",
    minor: "Calibri",
  } as const;

  const textBox = (y: number, h: number, para: GPara): GPiece => ({
    kind: "shape",
    name: "TextBox",
    textBox: true,
    box: box(0.9, y, 11.5, h),
    body: { paras: [para] },
  });

  const words = (text: string, run: Omit<GRun, "text">, align?: "ctr" | "r"): GPara => ({
    runs: [{ ...run, text }],
    ...(align === undefined ? {} : { align }),
  });

  const figure = (text: string): GPiece =>
    textBox(1.9, 2.4, words(text, { size: 110, bold: true, color: { slot: "accent1" } }, "ctr"));

  const slide = (head: string, ...pieces: readonly GPiece[]): GSlide => ({
    layout: "Title Only",
    pieces: [
      {
        kind: "shape",
        name: "Title 1",
        ph: { type: "title", idx: 0 },
        body: { paras: [{ runs: [{ text: head }] }] },
      },
      ...pieces,
    ],
  });

  /** A deck of `slides`, opened, a line added to its first slide and saved: how the words of that line are drawn. */
  async function drawn(slides: readonly GSlide[], line: string): Promise<Record<string, unknown>> {
    const file = written(
      "Heronry.pptx",
      writePptx({ title: "Heronry", theme: THEME, sectionTitleSize: 40, slides, charts: [], media: [] }),
    );
    await ao("open", file);
    pieceAdded(file, 1, line);
    const save = await ao("save", file);
    expect(save.exit, save.text).toBe(0);
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const read = readDeck(opened.doc);
    const first = read.ok ? read.model.slides[0] : undefined;
    if (!read.ok || first === undefined) throw new Error("the deck does not read");
    const at = { piece: [first.pieces.length - 1] };
    const run = effectiveRun(read.model, first, at, 0, 0);
    return {
      pt: run.sizePt,
      bold: run.bold,
      colour: run.color.ref ?? run.color.rgb,
      rgb: run.color.rgb,
      side: effectivePara(read.model, first, at, 0).align,
    };
  }

  const FIGURES = [
    slide("Nests counted", figure("418")),
    slide("Nests lost", figure("17")),
    slide("Nests a tree", figure("6 to 4")),
    slide("Trees climbed", figure("61%")),
  ];

  it("writes a new big figure in the figures' look", async () => {
    const bare = [slide("Broods raised"), ...FIGURES];
    expect(await drawn(bare, "text box · x 0.90 y 1.90 w 11.50 h 2.20 · text 96 pt: 302")).toEqual({
      pt: 96,
      bold: true,
      colour: "accent1",
      rgb: "2B6F5E",
      side: "ctr",
    });
  });

  const NOTE = { size: 12, bold: true, color: { slot: "accent2" } } as const;

  it("gives a new note on a dark slide its text colour where the notes' own cannot be read there", async () => {
    const dim = { ...NOTE, color: { slot: "accent4" } } as const;
    const noted = FIGURES.map((s, i) =>
      i === 0
        ? { ...s, darkColorMap: true }
        : { ...s, pieces: [...s.pieces, textBox(6.0, 0.5, words(`From the climbers' log, week ${i}`, dim, "r"))] },
    );
    expect(await drawn(noted, "text box · x 0.90 y 6.00 w 11.50 h 0.50 · text 12 pt: From the climbers' log, week 4")).toEqual({
      pt: 12,
      bold: true,
      colour: "tx1",
      rgb: "FFFFFF",
      side: "r",
    });
  });
});

describe("in a deck of filled boxes", () => {
  const plate = (name: string, x: number, y: number, text: string): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(x, y, 3.8, 0.85),
    fill: { slot: "accent1" },
    body: { paras: [{ runs: [{ text, size: 16, color: { rgb: "FFFFFF" } }] }], autofit: "none" },
  });

  /** Two white slides of name plates: white words, each on its own accent1 fill. */
  const deck = (): Uint8Array =>
    writePptx({
      title: "Slipway crew",
      theme: {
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
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            title("Slipway crew"),
            plate("p1", 0.9, 2, "Odo Venn"),
            plate("p2", 4.9, 2, "Brin Jory"),
            plate("p3", 0.9, 3, "Sela Marrow"),
          ],
        },
        {
          layout: "Title Only",
          pieces: [title("Night crew"), plate("p4", 0.9, 2, "Keld Varrow"), plate("p5", 4.9, 2, "Wyn Dask")],
        },
      ],
      charts: [],
      media: [],
    });

  /** The fill, as drawn, of slide 1's piece that holds `words`; null for a piece with none. */
  function fillOf(file: string, words: string): string | null {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const deck = readDeck(opened.doc);
    if (!deck.ok) throw new Error("the deck does not read");
    const s = deck.model.slides[0];
    const master = s === undefined ? null : masterOf(deck.model, s);
    if (s === undefined || master === null) throw new Error("no slide 1");
    const p = s.pieces.find((x) =>
      x.text?.paragraphs.some((y) => y.runs.some((r) => r.kind === "text" && r.text === words)),
    );
    if (p === undefined) throw new Error(`no piece holds ${words}`);
    return typeof p.fill === "object" ? drawColor(p.fill, { theme: master.theme.colors, map: master.clrMap }).rgb : null;
  }

  it("fills a new text box whose line names the usual colours of a deck of filled boxes", async () => {
    const file = written("Slipway crew two.pptx", deck());
    expect((await ao("open", file)).exit).toBe(0);
    pieceAdded(file, 1, "text box · x 4.90 y 3.00 w 3.80 h 0.85 · text 16 pt · words FFFFFF on accent1: Mira Tolvan");
    const saved = await ao("save", file);
    expect(saved.text).toMatch(/: its words set to FFFFFF, filled with accent1$/mu);
    const line = readFileSync(slidePath(file, 1), "utf8")
      .split("\n")
      .find((l) => l.endsWith(": Mira Tolvan"));
    expect(line).toMatch(/ on accent1: Mira Tolvan$/u);
    expect(line).not.toContain("⚑");
    expect(readFileSync(slidePath(file, 1), "utf8")).not.toMatch(/a viewer can hardly read/u);
    expect(fillOf(file, "Mira Tolvan")).toBe(fillOf(file, "Sela Marrow"));
    expect(fillOf(file, "Mira Tolvan")).toBe("1F5C8A");
  });
});

describe("the theme's text colour", () => {
  const DARK = "1B1F2A";

  /** A rounded box filled with a theme colour, its two lines in white, centred. */
  const filled = (name: string, y: number, slot: string, lines: readonly string[]): GPiece => ({
    kind: "shape",
    name,
    geom: "roundRect",
    box: box(5.4, y, 3.8, 0.9),
    fill: { slot },
    body: {
      anchor: "ctr",
      paras: lines.map((text) => ({
        align: "ctr" as const,
        runs: [{ text, size: 15, color: { rgb: "FFFFFF" } }],
      })),
    },
  });

  /** Slides 2 to 4 each hold two filled boxes of white words; slide 2 also holds `extra`. */
  function crews(extra: readonly GPiece[]): Uint8Array {
    const chart = (k: number): GSlide => ({
      layout: "Title Only",
      pieces: [
        title(`Dock rota ${k}`),
        filled(`Box ${k}a`, 1.9, "accent1", ["Brisa Tolmer", "Netloft Byre"]),
        filled(`Box ${k}b`, 3.4, "tx2", ["Tolvar Ensby", "Sorrel Gate"]),
        ...(k === 2 ? extra : []),
      ],
    });
    return writePptx({
      title: "Dock rota",
      theme: {
        name: "Office",
        colors: {
          dk1: DARK,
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
      },
      sectionTitleSize: 40,
      slides: [{ layout: "Title Only", pieces: [title("Dock rota")] }, chart(2), chart(3), chart(4)],
      charts: [],
      media: [],
    });
  }

  function model(file: string): DeckModel {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const deck = readDeck(opened.doc);
    if (!deck.ok) throw new Error("the deck does not read");
    return deck.model;
  }

  /** The colour slide n draws the first words of its piece that holds `words` in. */
  function inkOf(file: string, n: number, words: string): string | null {
    const d = model(file);
    const s = d.slides[n - 1];
    const i = s?.pieces.findIndex((p) =>
      p.text?.paragraphs.some((x) => x.runs.some((r) => r.kind === "text" && r.text === words)),
    );
    if (s === undefined || i === undefined || i < 0) return null;
    return effectiveRun(d, s, { piece: [i] }, 0, 0).color.rgb.toUpperCase();
  }

  describe("a new text box in a deck whose filled boxes hold white words", () => {
    it("draws its words in the theme's text colour, not white", async () => {
      const file = written("Dock rota.pptx", crews([]));
      expect((await ao("open", file)).exit).toBe(0);
      pieceAdded(file, 3, "text box · x 5.40 y 5.45 w 3.80 h 0.85\n  Ebbe Marisk\n  Tamsel Ware");
      const save = await ao("save", file);
      expect(save.text).toMatch(/a text box added: "Ebbe Marisk \/ Tamsel Ware"/u);
      expect(inkOf(file, 3, "Ebbe Marisk")).toBe(DARK);
      expect(readFileSync(slidePath(file, 3), "utf8")).not.toMatch(/⚑ a viewer can hardly read/u);
    });
  });
});
