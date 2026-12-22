// Words over what the slide's master or another box draws are judged by where the ink of both is, not by their
// frames.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, type GSlide, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { masterPictureOn, wordsBoxOn } from "./testing/deck-ink.ts";
import { generatedDeck, masterBandOn, partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";
import { contentPdf, drawingPdf } from "./testing/toc.ts";

afterEach(removeCopies);

describe("over a band of the master", () => {
  const OVER =
    /^- slides\/02-[a-z0-9]+\.md (?:line \d+ )?\{[a-z0-9]+\} text box: words over the master's shape, where the inks meet at x \d+\.\d\d y 6\.60 w \d+\.\d\d h \d+\.\d\d, up \d+\.\d\d in clears it(?:, but [^(]*)?(?: \((.+)\))?$/u;

  const overs = (text: string): string[] =>
    text.split("\n").flatMap((l) => {
      const m = OVER.exec(l);
      return m === null ? [] : [m[1] ?? "unmarked"];
    });

  describe("words drawn over what the master draws", () => {
    it("names a text box over the master's band once in each save that touches its slide", async () => {
      const file = written("Deck.pptx", masterBandOn(generatedDeck("briefing.6")));
      await ao("open", file);
      const path = slidePath(file, 2);
      writeFileSync(
        path,
        readFileSync(path, "utf8").replace(
          /^notes \{/mu,
          "text box · x 1.00 y 6.40 w 6.00 h 0.60: Words near the foot\nnotes {",
        ),
      );
      const first = await ao("save", file);
      edit(file, 2, /: Words near the foot$/u, (l) => l.replace(": Words", ": Other words"));
      const second = await ao("save", file);
      expect({
        first: overs(first.text),
        second: overs(second.text),
        shown: /text box · .*words over the master's shape, where the inks meet at /u.test(
          await reread(file, 2),
        ),
      }).toEqual({
        first: ["unmarked"],
        second: ["unmarked"],
        shown: true,
      });
    });
  });

  const FAULT =
    /^- slides\/0([12])-[a-z0-9]+\.md (?:line \d+ )?\{[a-z0-9]+\} text box: words over the master's shape, (.*)$/u;

  describe("words over a band, as a fault to clear", () => {
    it("says how much worse than at open a save made a fault the file had", async () => {
      const made = written("Deck.pptx", masterBandOn(generatedDeck("briefing.6")));
      await ao("open", made);
      pieceAdded(made, 1, "text box · x 1.00 y 6.40 w 6.00 h 0.60: Words near the foot");
      const first = await ao("save", made);
      const file = copied(made, "Deck that came.pptx");
      await ao("open", file);
      // The box moves 0.20 in down, so its words run 0.20 in further over the band.
      edit(file, 1, /: Words near the foot$/u, (l) => l.replace(" y 6.40 ", " y 6.60 "));
      const second = await ao("save", file);
      const fault = (text: string): string => text.split("\n").find((l) => FAULT.test(l)) ?? "";
      expect(fault(first.text)).not.toBe("");
      expect(/ \(([^()]*)\)$/u.exec(fault(second.text))?.[1]).toBe("0.20 in worse than at ao open");
    });
  });
});

describe("over a see-through picture of the master", () => {
  /** The facts on the line of slide n's text box at x, y. */
  function lineFacts(file: string, n: number, x: string, y: string): string[] {
    const line = readFileSync(slidePath(file, n), "utf8")
      .split("\n")
      .find((l) => l.includes(` · x ${x} y ${y} w 6.00 h 1.00`));
    if (line === undefined) throw new Error(`slide ${n} shows no text box at x ${x} y ${y}`);
    return (line.split(": ")[0] ?? "").split(" · ");
  }

  /** The facts about the master's picture on that line. */
  const factsOf = (file: string, n: number, x: string, y: string): string[] =>
    lineFacts(file, n, x, y).filter((f) => f.includes("the master's picture"));

  const PICTURE = "the master's picture";

  /** A fact with the width of the span it names left out: the words' own, which their font sets. */
  const unsized = (f: string): string => f.replace(/ w \d+\.\d\d /u, " w N ");

  describe("words against the ink a master's picture draws", () => {
    it("judges each line that holds words against the ink under it, PowerPoint's margin above it", async () => {
      let bytes = masterPictureOn(generatedDeck("briefing.6"), bandPng(200, 100, 40, 160));
      // A line from y 6.45 to 6.75 in: over the picture's see-through part only, 0.15 in above its band.
      bytes = wordsBoxOn(bytes, 1, { x: 1, y: 6.4 });
      // The same line moved right, so that its words reach over the mark from x 10.66 in.
      bytes = wordsBoxOn(bytes, 1, { x: 8, y: 6.4 }, 0, "Words by the band reaching the mark");
      // A line from 6.58 to 6.88 in: 0.02 in above the band, within the margin.
      bytes = wordsBoxOn(bytes, 2, { x: 1, y: 6.53 });
      // Slide 1's first line, with two empty paragraphs under it that reach to 7.35 in and draw nothing.
      bytes = wordsBoxOn(bytes, 2, { x: 7, y: 6.4 }, 2);
      const file = written("Deck.pptx", bytes);
      await ao("open", file);
      expect({
        clear: factsOf(file, 1, "1.00", "6.40"),
        // The move, whatever room the slide's other pieces leave for it.
        near: factsOf(file, 2, "1.00", "6.53").map((f) => unsized(f.split(", but ")[0] ?? "")),
        // Nor are they drawn near the slide's foot.
        empty: lineFacts(file, 2, "7.00", "6.40").filter((f) =>
          /master's picture|^words drawn/u.test(f),
        ),
        mark: factsOf(file, 1, "8.00", "6.40").map((f) => f.split(", where ")[0]),
      }).toEqual({
        clear: [],
        near: [
          `words 0.02 in above ${PICTURE}, its ink under them at x 1.10 y 6.90 w N h 0.60, nearer than the 0.03 in by which PowerPoint may draw a line lower than this folder puts it, up 0.01 in clears it`,
        ],
        empty: [],
        mark: [`words over ${PICTURE}`],
      });
    });
  });
});

describe("a caption over a headline's last line", () => {
  const HEADLINE = ["Two boats now, one", "if we must"] as const;

  const CAPTION = "The club keeps both boats until the slipway opens again in spring";

  /** The headline's box and the caption's, in inches: the caption's top is above the headline's foot. */
  const BIG = { x: 0.9, y: 2.1, w: 11.5, h: 3.4 };

  const SMALL = { x: 0.9, y: 5.2, w: 11.5, h: 0.6 };

  const textBox = (name: string, at: typeof BIG, text: string, size: number): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(at.x, at.y, at.w, at.h),
    body: { paras: [{ runs: [{ text, size }] }] },
  });

  const deck = (): Uint8Array =>
    writePptx({
      title: "Boat advice",
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: "22304A",
          lt2: "E7E6E6",
          accent1: "1F4E79",
          accent2: "C55A11",
          accent3: "70AD47",
          accent4: "FFC000",
          accent5: "5B9BD5",
          accent6: "A5A5A5",
          hlink: "0563C1",
          folHlink: "954F72",
        },
        major: "Cambria",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Blank",
          pieces: [
            textBox("Headline", BIG, HEADLINE.join(" "), 88),
            textBox("Caption", SMALL, CAPTION, 20),
          ],
        },
      ],
      charts: [],
      media: [],
      footerStyles: true,
    });

  /**
   * The slide drawn: its headline on two centred lines and then the caption, their baselines `down` inches from its top.
   * The caption's first words are left of the headline's last line, the rest under it.
   */
  function drawn(captionDown: number): Uint8Array {
    const at = (text: string, size: number, down: number, x: number): string =>
      `BT /F1 ${size} Tf ${x} ${540 - down * 72} Td (${text}) Tj ET`;
    const texts = [
      at(HEADLINE[0], 88, 3.4, 100),
      at(HEADLINE[1], 88, 5.35, 330),
      at(CAPTION, 20, captionDown, 72),
    ];
    return contentPdf([texts.join("\n")], "960 540");
  }

  /** What ao look says of the texts' places on the drawn slide, each piece by its name. */
  async function said(captionDown: number): Promise<string[]> {
    const file = written("Boat advice.pptx", deck());
    const open = await runAo(["open", file], {});
    expect(open.exit, open.text).toBe(0);
    const look = await runAo(["look", file], drawingPdf(drawn(captionDown)));
    expect(look.exit, look.text).toBe(0);
    return look.text.split("\n").filter((l) => /its box as drawn|drawn over each other/u.test(l));
  }

  describe("a caption drawn over a large headline's last line", () => {
    it("does not take the headline's ink for its own: no word of a box it runs above", async () => {
      // Its baseline is 0.27 in under its box's top, where 20 pt capitals are 0.2 in tall: its ink is inside its box.
      const notes = await said(5.47);
      expect(notes.filter((l) => l.includes("above its box"))).toEqual([]);
      expect(notes).toEqual([expect.stringContaining("are drawn over each other")]);
    });

    it("is still named where its own ink is above its box", async () => {
      const notes = await said(5.2);
      expect(notes).toContainEqual(expect.stringMatching(/runs 0\.5 cm \(0\.2 in\) above its box as drawn/u));
    });
  });
});

describe("over two drawings of the master", () => {
  const EMU = 914_400;

  const tile = (id: number, x: number, y: number, w: number, h: number): string =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Tile ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(x * EMU)}" y="${Math.round(y * EMU)}"/><a:ext cx="${Math.round(w * EMU)}" cy="${Math.round(h * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="2E75B6"/></a:solidFill></p:spPr></p:sp>`;

  /**
   * The master drawing two tiles, the first reaching higher; slide 2 with a text box at y 6.20 whose words run over
   * both, the first named first on its line.
   */
  function deck(): Uint8Array {
    const tiled = partsRewritten(
      generatedDeck("briefing.6"),
      (d) => [d.masters[0]?.part].filter((p) => p !== undefined),
      (xml) =>
        xml.replace(
          "</p:spTree>",
          `${tile(981, 2, 6.2, 1, 1)}${tile(982, 3.6, 6.45, 1, 0.55)}</p:spTree>`,
        ),
    );
    return wordsBoxOn(tiled, 2, { x: 1, y: 6.2 }, 0, "Plum carts over both tiles of the yard");
  }

  const BOX = /^\{[a-z0-9]+\} text box · /u;

  /** The moves that clear the box's stretches, as its line in a slide's file names them. */
  const movesOf = (text: string): number[] =>
    [...(text.split("\n").find((l) => BOX.test(l)) ?? "").matchAll(/up (\d+\.\d\d) in clears/gu)].map(
      (m) => Number(m[1]),
    );

  describe("a piece over two drawings", () => {
    it("is named on its line with each stretch, the larger first", async () => {
      const file = written("Plum yard.pptx", deck());
      await ao("open", file);
      const moves = movesOf(readFileSync(slidePath(file, 2), "utf8"));
      expect({ stretches: moves.length, larger: (moves[0] ?? 0) > (moves[1] ?? 0) }).toEqual({
        stretches: 2,
        larger: true,
      });
    });
  });
});

describe("over a band of the layout", () => {
  const FILL = '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>';

  /** The first shape of a part's drawing that is a title placeholder, with a fill in accent1. */
  const banded = (xml: string): string =>
    xml.replace(/(<p:ph type="title"[^>]*>[\s\S]*?<p:spPr>[\s\S]*?)(<\/p:spPr>)/u, `$1${FILL}$2`);

  const slides: readonly GSlide[] = ["Slipway one", "Slipway two"].map((text) => ({
    layout: "Title Only",
    pieces: [
      {
        kind: "shape",
        name: "Title 1",
        ph: { type: "title", idx: 0 },
        body: { paras: [{ runs: [{ text, color: { rgb: "FFFFFF" } }] }] },
      },
    ],
  }));

  it.each(["layout"] as const)("reads white titles on the band their %s's placeholder fills", async (whose) => {
    const plain = writePptx({
      title: "Slipway",
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: "44546A",
          lt2: "E7E6E6",
          accent1: "14304A",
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
      slides,
      charts: [],
      media: [],
    });
    const part = partsRewritten(plain, (d) => d.slides.slice(0, 1).map((s) => s[whose]), banded);
    const file = written("Slipway.pptx", part);
    await ao("open", file);
    const text = readFileSync(slidePath(file, 1), "utf8");
    expect(text).not.toContain("⚑ a viewer can hardly read these words");
    // A deck whose pieces are all in one pair of colours names it in deck.md, not on each line.
    expect(text + readFileSync(join(`${file}.ao`, "deck.md"), "utf8")).toMatch(/words (?:are )?FFFFFF on 14304A/u);
  });
});
