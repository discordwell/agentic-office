// Words a person could not read under another piece are named with a move that clears them, and none that are read
// through or beside it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { box, type GPiece, type GSlide, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng, framedSquarePng, interlacedStripPng, stripGif } from "./testing/png.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const WORDS = "Lanterns stay lit until the ferry docks";

describe("under a picture", () => {
  /**
   * A new deck whose second slide holds a text box at x 1.00 y 3.00 and, in front of it, the piece `front` drawn low on
   * the slide, clear of the words, given a fill of its own when `fill`; then the same piece moved up to y 2.90, its
   * right edge at x 1.13: the last save's receipt, and the anchors of the text box and the piece in front.
   */
  async function moved(
    front: string,
    fill = false,
  ): Promise<{ text: string; box: string; over: string }> {
    const file = written("Covered.pptx", new Uint8Array());
    rmSync(file);
    writeFileSync(join(dirname(file), "solid.png"), framedSquarePng(40, 10, 29));
    writeFileSync(join(dirname(file), "clear.png"), bandPng(40, 40, 36, 40));
    // Dark on their left three quarters; the quarter over the words' start is see-through.
    writeFileSync(join(dirname(file), "strip.png"), interlacedStripPng(40, 30));
    writeFileSync(join(dirname(file), "strip.gif"), stripGif(40, 30));
    writeFileSync(join(dirname(file), "unread.gif"), stripGif(40, 30, 12));
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      `# slide · layout "Title Only"\ntitle: Evening\ntext box · x 1.00 y 3.00 w 6.00 h 0.60: ${WORDS}\n${front}\n`,
    );
    const first = await ao("save", file);
    if (first.exit !== 0) throw new Error(first.text);
    if (fill) {
      edit(file, 2, / y 5\.80 w 1\.13 h 1\.13/u, (l) =>
        l.replace(" · fits", " · fits · words FFFFFF on 1F4E79"),
      );
      const filled = await ao("save", file);
      if (filled.exit !== 0) throw new Error(filled.text);
    }
    edit(file, 2, / y 5\.80 w 1\.13 h 1\.13/u, (l) => l.replace(" y 5.80 ", " y 2.90 "));
    const second = await ao("save", file);
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const anchor = (find: RegExp): string =>
      /^\{([a-z0-9]+)\}/u.exec(lines.find((l) => find.test(l)) ?? "")?.[1] ?? "";
    return {
      text: second.text,
      box: anchor(new RegExp(WORDS, "u")),
      over: anchor(/ y 2\.90 w 1\.13 /u),
    };
  }

  /** The receipt's lines that name words under another piece. */
  const under = (text: string): string[] => text.split("\n").filter((l) => / words under /u.test(l));

  describe("words a piece drawn in front of them covers", () => {
    it("are named after the save that moved a picture over them, with the three ways to clear it", async () => {
      const r = await moved("picture · x 0.00 y 5.80 w 1.13 h 1.13: solid.png\n  alt: A square code");
      const named = under(r.text);
      const fault = `{${r.box}} text box: words under {${r.over}}, drawn in front of them at x 1.10`;
      expect({
        once: named.length === 1 && (named[0] ?? "").includes(fault),
        behind: named.every((l) =>
          l.includes(`the line of {${r.over}} moved above this one draws it behind them`),
        ),
        narrow: named.every((l) => l.includes("narrowing this box 0.13 in from the left")),
        move: named.every((l) => l.includes(`moving {${r.over}} left 0.03 in clears it`)),
      }).toEqual({ once: true, behind: true, narrow: true, move: true });
    });

    it("are not named under the see-through part of an interlaced PNG or a GIF, nor under a picture ao cannot read", async () => {
      const named = async (picture: string): Promise<{ over: boolean; named: string[] }> => {
        const r = await moved(`picture · x 0.00 y 5.80 w 1.13 h 1.13: ${picture}\n  alt: A mark`);
        return { over: r.over !== "", named: under(r.text) };
      };
      const none = { over: true, named: [] };
      expect({
        interlaced: await named("strip.png"),
        gif: await named("strip.gif"),
        unread: await named("unread.gif"),
      }).toEqual({ interlaced: none, gif: none, unread: none });
    });
  });
});

describe("under a turned piece", () => {
  const THEME = {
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
    major: "Calibri",
    minor: "Calibri",
  };

  const title = (text: string): GPiece => ({
    kind: "shape",
    name: "Title 1",
    ph: { type: "title", idx: 0 },
    body: { paras: [{ runs: [{ text }] }] },
  });

  /** A text box at x, its words from x + 0.10 in, at y 3.00. */
  const words = (x: number, size: number): GPiece => ({
    kind: "shape",
    name: "Words",
    textBox: true,
    box: box(x, 3, 6, 0.6),
    body: { paras: [{ runs: [{ text: WORDS, size }] }], autofit: "none" },
  });

  const square = (name: string, x: number, y: number, side: number): GPiece => ({
    kind: "shape",
    name,
    box: box(x, y, side, side),
    geom: "rect",
    fill: { rgb: "1F4E79" },
  });

  const SLIDES: readonly GSlide[] = [
    {
      // A group turned 45°: its square's box ends 0.03 in into the words; the square's corner is level with the
      // group's middle, 0.45 in above the words' top, and at their top it is left of x 1.68.
      layout: "Title Only",
      pieces: [
        title("Turned group"),
        words(2, 20),
        {
          kind: "group",
          name: "Group",
          box: box(0.9229, 2.1, 1, 1),
          rot: 45,
          children: [square("Square", 0.9229, 2.1, 1)],
        },
      ],
    },
    {
      // A square turned 45° by itself (turned below): its corner 0.04 in into the 14 pt words, level with their middle.
      layout: "Title Only",
      pieces: [title("Turned square"), words(2, 14), square("Tilted", 1.4157, 2.8667, 0.6)],
    },
    {
      // A group in front, its one member 0.03 in into the words.
      layout: "Title Only",
      pieces: [
        title("Group in front"),
        words(1, 20),
        {
          kind: "group",
          name: "Group",
          box: box(0, 2.9, 1.13, 1.13),
          children: [square("Block", 0, 2.9, 1.13)],
        },
      ],
    },
  ];

  /** The generator's deck of SLIDES, its second slide's square turned 45°, opened as a folder. */
  async function opened(): Promise<string> {
    const bytes = partsRewritten(
      writePptx({
        title: "Fronts",
        theme: THEME,
        sectionTitleSize: 40,
        slides: SLIDES,
        charts: [],
        media: [],
      }),
      (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
      (xml) => xml.replace(/(name="Tilted"[\s\S]*?<a:xfrm)>/u, '$1 rot="2700000">'),
    );
    const file = written("Fronts.pptx", bytes);
    if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
    return file;
  }

  const lineOf = (text: string, find: RegExp): string =>
    text.split("\n").find((l) => find.test(l)) ?? "";

  const anchorOf = (line: string): string => /\{([a-z0-9]+)\}/u.exec(line)?.[1] ?? "";

  const TEXT_BOX = /^\{[a-z0-9]+\} text box · /u;

  /** The slide file with the line of `a` and the lines indented under it moved above the line `above` matches. */
  function movedAbove(text: string, a: string, above: RegExp): string {
    const lines = text.split("\n");
    const indent = (l: string): number => l.length - l.trimStart().length;
    const k = lines.findIndex((l) => l.trimStart().startsWith(`{${a}} `));
    if (k < 0) throw new Error(`no line of {${a}}`);
    const own = indent(lines[k] ?? "");
    let end = k + 1;
    while (end < lines.length && (lines[end] ?? "") !== "" && indent(lines[end] ?? "") > own) end++;
    const block = lines.splice(k, end - k).map((l) => l.slice(own));
    const at = lines.findIndex((l) => above.test(l));
    lines.splice(at, 0, ...block);
    return lines.join("\n");
  }

  describe("words under a turned piece", () => {
    it("are named where the corner of a square turned by itself reaches into them", async () => {
      const file = await opened();
      const slide = readFileSync(slidePath(file, 2), "utf8");
      const tilted = anchorOf(lineOf(slide, /^\{[a-z0-9]+\} rectangle\b/u));
      expect({
        tilted: tilted !== "",
        named: lineOf(slide, TEXT_BOX).includes(`words under {${tilted}}`),
      }).toEqual({ tilted: true, named: true });
    });
  });

  describe("words under a member of a group", () => {
    it("name the group's line to move above theirs, and moving it so clears the cover", async () => {
      const file = await opened();
      const path = slidePath(file, 3);
      const before = readFileSync(path, "utf8");
      const group = anchorOf(lineOf(before, /^\{[a-z0-9]+\} group "Group"/u));
      const member = anchorOf(lineOf(before, /^ +\{[a-z0-9]+\} rectangle\b/u));
      const fact = lineOf(before, TEXT_BOX);
      // The fault's own advice, followed as written: the line it names moved above the words' line.
      const named = /the line of \{([a-z0-9]+)\}/u.exec(fact)?.[1] ?? "";
      writeFileSync(path, movedAbove(before, named, TEXT_BOX));
      const saved = await ao("save", file);
      const after = readFileSync(slidePath(file, 3), "utf8");
      expect({
        advice:
          fact.includes(`words under {${member}}, drawn in front of them at x 1.10 `) &&
          fact.includes(
            `; the line of {${group}}, the group that holds {${member}}, moved above this one draws it behind them`,
          ),
        saved: saved.exit,
        covered: lineOf(after, TEXT_BOX).includes("words under"),
        behind: after.indexOf(`{${group}} group`) < after.search(/^\{[a-z0-9]+\} text box · /mu),
      }).toEqual({ advice: true, saved: 0, covered: false, behind: true });
    });
  });
});

describe("the move that clears them", () => {
  const shape = (name: string, b: readonly [number, number, number, number], text: string | null, filled = true): GPiece => ({
    kind: "shape",
    name,
    geom: "rect",
    box: box(...b),
    ...(filled ? { fill: { rgb: "DDE3EA" } } : {}),
    ...(text === null ? {} : { body: { paras: [{ runs: [{ text }] }] } }),
  });

  /** Slide 1 of a deck with `front`, whose line stands above the note's: saved with its line moved under it. */
  async function covered(front: GPiece): Promise<{ file: string; text: string; line: string }> {
    const file = written("Trug.pptx", smallDeck("Trug", [{ layout: "Title Only", pieces: [titleOf("Trug"), front, boxOf("Note 3", 3, "Willow soaked")] }]));
    await ao("open", file);
    const path = slidePath(file, 1);
    const lines = readFileSync(path, "utf8").split("\n");
    const at = lines.findIndex((l) => l.includes("} rectangle"));
    const line = lines.splice(at, 1)[0] ?? "";
    lines.splice(lines.findIndex((l) => l.includes("Willow soaked")) + 1, 0, line);
    writeFileSync(path, lines.join("\n"));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toMatch(/in front of text box/u);
    return { file, text: saved.text, line };
  }

  const MOVE = /in front of text box.*; moving it (up|down|left|right) ([\d.]+) in clears it/u;

  it.each([
    ["a card that covers a note end to end", [0.5, 2, 9, 3]],
  ] as const)("%s goes the whole way out", async (_, at) => {
    const { file, text } = await covered(shape("Card 2", at, "Osier"));
    const [, side = "", by = "0"] = MOVE.exec(text) ?? [];
    const [x, y] = [at[0], at[1]];
    const to = { up: [x, y - +by], down: [x, y + +by], left: [x - +by, y], right: [x + +by, y] }[side] ?? [x, y];
    edit(file, 1, /\} rectangle/u, (l) => l.replace(/x [\d.-]+ y [\d.-]+/u, `x ${to[0]?.toFixed(2)} y ${to[1]?.toFixed(2)}`));
    expect((await ao("save", file)).text).not.toMatch(/in front of text box/u);
  });

  it("a shape with no fill whose words run past its box is told no less than the length the two share", async () => {
    const words = "Osier cut in January and laid out to dry on the north side of the shed until the frost is gone";
    const { text } = await covered(shape("Card 2", [1.2, 2.8, 1.4, 0.25], words, false));
    const [, h = "", , by = ""] = /overlapping it by [\d.]+ × ([\d.]+) in.*?; moving it (up|down) (-?[\d.]+) in clears it/u.exec(text) ?? [];
    expect(Number(h), text).toBeGreaterThan(0);
    expect(Number(by), text).toBeGreaterThanOrEqual(Number(h));
  });
});

describe("covered more than before", () => {
  const note = (name: string, x: number, y: number, text: string, fill: string): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(x, y, 3, 1),
    fill: { rgb: fill },
    body: { paras: [{ runs: [{ text, size: 16 }] }], autofit: "none" },
  });

  /** One slide: a box at x 2.00 y 3.00 and one in front of it at x 4.70 y 3.50, each 3.00 x 1.00 in: 0.30 x 0.50 in over. */
  const deck = (): Uint8Array =>
    writePptx({
      title: "Weir notes",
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
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Weir notes" }] }] },
            },
            note("behind", 2, 3, "Sluice greased", "DDE8F0"),
            note("front", 4.7, 3.5, "Boards stacked", "F0E4D0"),
          ],
        },
      ],
      charts: [],
      media: [],
    });

  /** The deck opened, one box's line moved from `from` to `to`, saved: the save's text. */
  async function moved(name: string, from: string, to: string): Promise<string> {
    const file = written(name, deck());
    expect((await ao("open", file)).exit).toBe(0);
    edit(file, 1, new RegExp(` ${from.replaceAll(".", "\\.")} `, "u"), (l) => l.replace(` ${from} `, ` ${to} `));
    return (await ao("save", file)).text;
  }

  const SINCE_OPEN =
    /^Faults new since ao open that the file still has[^\n]*\n- [^\n]*overlapping it by 0\.90 × 0\.50 in; moving it down 0\.50 in clears it \(0\.20 in worse than at ao open\)$/mu;

  it("says a move of the front box across the side that cleared it made the overlap worse", async () => {
    const text = await moved("Weir notes.pptx", "x 4.70 y 3.50", "x 4.10 y 3.50");
    expect(text).toMatch(SINCE_OPEN);
    expect(text).not.toMatch(/No fault new since ao open/u);
  });
});
