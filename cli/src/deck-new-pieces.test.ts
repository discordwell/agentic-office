// New pieces go where their lines say, one over another in the order of their lines, with the look and the facts
// typed for them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, dirname, join } from "node:path";
import { box, type GPiece, pngOf } from "@agentic-office/bench/generator/pptx";
import { versionAt } from "@agentic-office/host/door";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, rowGroupOn } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("under a group's member", () => {
  /** The group's members as the file holds them: kind, box and words. */
  const members = (text: string): string[] =>
    text.split("\n").flatMap((l) => {
      const m =
        /^ {2}\{[a-z0-9]+\} (rectangle)\b.*? · (x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+).*?(: .*)?$/u.exec(
          l,
        );
      return m === null ? [] : [`${m[1]} · ${m[2]}${m[3] ?? ""}`];
    });

  // rowGroupOn: a group of "One", "Two" and "Three", 1.50 × 0.50 in at x 1.00, 3.25 and 5.50, y 6.00; the group's box
  // is x 1.00 to 7.00.
  describe("a new line among a group's members with a box of its own", () => {
    it("is a copy of the member above it at that box, and no other member moves", async () => {
      const file = written("Deck.pptx", rowGroupOn(generatedDeck("briefing.6"), 2));
      await ao("open", file);
      edit(file, 2, /: One$/u, (l) => `${l}\n  rectangle · x 2.60 y 6.00 w 0.50 h 0.50: Four`);
      const saved = await ao("save", file);
      expect({ exit: saved.exit, members: members(await reread(file, 2)) }).toEqual({
        exit: 0,
        members: [
          "rectangle · x 1.00 y 6.00 w 1.50 h 0.50: One",
          "rectangle · x 2.60 y 6.00 w 0.50 h 0.50: Four",
          "rectangle · x 3.25 y 6.00 w 1.50 h 0.50: Two",
          "rectangle · x 5.50 y 6.00 w 1.50 h 0.50: Three",
        ],
      });
    });
  });
});

describe("in the middle of the slide", () => {
  /** A new deck, 13.33 × 7.50 in, with a slide 2 of `lines`. */
  async function deck(name: string, ...lines: string[]): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    writeFileSync(join(dirname(file), "square.png"), pngOf({ w: 24, h: 24, bands: ["1F4E79"] }));
    writeFileSync(
      join(`${file}.ao`, "slides", "01a.md"),
      ['# slide · layout "Title Only"', "title: Medlar jars", ...lines, ""].join("\n"),
    );
    return file;
  }

  const slide2 = (file: string): string => readFileSync(slidePath(file, 2), "utf8");

  const boxes = (file: string, label: RegExp): string[] =>
    [...slide2(file).matchAll(/^\{[a-z0-9]+\} (.*?) · (x \S+ y \S+ w \S+ h \S+)/gmu)].flatMap((m) =>
      label.test(m[1] ?? "") ? [m[2] ?? ""] : [],
    );

  const FORM = "`x 1.00 y 2.00 w 3.00 h 1.00`; `x center` and `y middle` centre the piece on the slide";

  describe("a new piece centred by its line", () => {
    it("puts pictures, text boxes and a chart in the slide's middle and says the figures", async () => {
      const file = await deck(
        "Medlar centred.pptx",
        "picture · x center y 2.00 w 1.00 h 1.00: square.png",
        "  alt: A square",
        "text box · x centre y 3.20 w 3.00 h 0.60: Wash first",
        "text box · x 0.60 y center w 2.00 h 0.60: Label later",
        "chart column · x middle y 4.50 w 6.00 h 2.20",
        "  categories: may · june",
        '  series "jars": 12 · 15',
      );
      const s = await ao("save", file);
      expect(s.exit).toBe(0);
      expect(boxes(file, /^picture/u)).toEqual(["x 6.17 y 2.00 w 1.00 h 1.00"]);
      expect(boxes(file, /^text box/u)).toEqual(["x 5.17 y 3.20 w 3.00 h 0.60", "x 0.60 y 3.45 w 2.00 h 0.60"]);
      expect(boxes(file, /^chart/u)).toEqual(["x 3.67 y 4.50 w 6.00 h 2.20"]);
      expect(s.text).toContain('a text box added, centred across the slide at x 5.17: "Wash first"');
      expect(s.text).toContain('a text box added, centred down the slide at y 3.45: "Label later"');
      expect(s.text).toContain("a column chart added, centred across the slide at x 3.67");
    });

    it("puts a table and composed pieces in the middle at the height they are made", async () => {
      const file = await deck("Medlar shelves.pptx");
      expect((await ao("save", file)).exit).toBe(0);
      pieceAdded(file, 2, "table · x center y middle w 5.00 h 3.00\n  | shelf | jars |\n  | top | 12 |");
      const s = await ao("save", file);
      expect(s.exit).toBe(0);
      expect(s.text).toContain("a table of 2 rows added, centred across the slide at x 4.17");
      const [x, y, , h] = (boxes(file, /^table/u)[0] ?? "").split(/ ?[xywh] /u).slice(1).map(Number);
      expect(x).toBe(4.17);
      expect((y ?? 0) + (h ?? 0) / 2).toBeCloseTo(3.75, 1);

      const other = await deck("Medlar steps.pptx", "pieces · row · x center y middle w 6.00 h 1.80", "  - heading: Fill", "  - heading: Label");
      expect((await ao("save", other)).exit).toBe(0);
      const [gx, gy, gw, gh] = (boxes(other, /^group/u)[0] ?? "").split(/ ?[xywh] /u).slice(1).map(Number);
      expect([gx, gw]).toEqual([3.67, 6]);
      expect((gy ?? 0) + (gh ?? 0) / 2).toBeCloseTo(3.75, 1);
    });
  });

  describe("a part of a line that is no box", () => {
    it("is refused with the form on a new piece's line, whose lines stay as written", async () => {
      const lines = ["table · x left y 2.00 w 5.00 h 1.00", "  | shelf | jars |", "  | top | 12 |", "picture · x 1.00 y 5.00 w 1.00: square.png", "  alt: A square"];
      const file = await deck("Medlar left.pptx", ...lines);
      const s = await ao("save", file);
      expect(s.exit).toBe(1);
      expect(s.text).toContain(`"x left y 2.00 w 5.00 h 1.00" is no box: a line gives its x, y, w and h in that order, as figures in inches from the slide's top left, ${FORM}`);
      expect(s.text).toContain('"x 1.00 y 5.00 w 1.00" is no box');
      expect(slide2(file)).toContain(lines.join("\n"));
    });
  });
});

describe("on a slide whose anchor is all digits", () => {
  /** An anchor of six digits whose last, the check character, is a digit too. */
  const DIGITS = "602070";

  /** A new deck whose one slide's placeholders hold words, so a text box may go beside them, opened with its slide's anchor `DIGITS`. */
  async function digitSlide(): Promise<string> {
    const file = written("Stoneware.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const words = ["stoneware fair", "the kiln yard", "firings from nine"];
    for (const [i, label] of ["kicker", "title", "subtitle"].entries())
      edit(file, 1, new RegExp(`^\\{[a-z0-9]+\\} ${label} .*: $`, "u"), (l) => `${l}${words[i]}`);
    await ao("save", file);
    // The map the save kept for the file's bytes outside the folder, which an open of a copy of them lays out from.
    const kept = join(tmpdir(), "ao-anchors", `${versionAt(file)}.json`);
    const slide = /^\d+-([a-z0-9]+)\.md$/u.exec(basename(slidePath(file, 1)))?.[1] ?? "";
    writeFileSync(kept, readFileSync(kept, "utf8").replaceAll(`"${slide}"`, `"${DIGITS}"`));
    const copy = copied(file, "Stoneware.pptx");
    await ao("open", copy);
    return copy;
  }

  it("writes a new chart's series colour and a new text box's size on a slide whose anchor is all digits", async () => {
    const file = await digitSlide();
    pieceAdded(
      file,
      1,
      [
        "chart column · x 8.80 y 1.40 w 4.00 h 3.00",
        "  title: Firings by week",
        "  categories: first · second · third",
        '  series "Firings": 4 · 7 · 5 · colour 2E7D32',
        "text box · x 0.90 y 6.20 w 7.88 h 0.50 · text 12 pt: glaze tests at four.",
      ].join("\n"),
    );
    const saved = await ao("save", file);
    const lines = saved.text.split("\n");
    expect({
      slide: basename(slidePath(file, 1)),
      colour: lines.filter((l) => l.includes(" coloured ")),
      size: lines.filter((l) => l.includes(" set to 12 pt")),
    }).toEqual({
      slide: `01-${DIGITS}.md`,
      colour: [expect.stringMatching(/: \{[a-z0-9]+\} series "Firings" coloured 2E7D32$/u) as unknown],
      size: [expect.stringMatching(/: its text set to 12 pt$/u) as unknown],
    });
  });
});

describe("with facts of its own", () => {
  /** A new deck with one slide after its cover, of these lines (a "Title Only" slide by default), saved: slide 2. */
  async function deckWith(title: string, lines = '# slide · layout "Title Only"'): Promise<string> {
    const file = written("Kelp rafts.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines}\ntitle: ${title}\n`);
    await ao("save", file);
    return file;
  }

  /** Slide n's file with `lines` right after the first line that holds `words`. */
  function addedAfter(file: string, n: number, words: string, lines: readonly string[]): void {
    const path = slidePath(file, n);
    const now = readFileSync(path, "utf8").split("\n");
    const k = now.findIndex((l) => l.includes(words));
    writeFileSync(path, [...now.slice(0, k + 1), ...lines, ...now.slice(k + 1)].join("\n"));
  }

  /** The lines of the block a piece's line heads in slide n's file: that line and the lines under it. */
  function blockOf(file: string, n: number, head: RegExp): string[] {
    const lines = readFileSync(slidePath(file, n), "utf8").split("\n");
    const k = lines.findIndex((l) => head.test(l));
    const end = lines.findIndex((l, i) => i > k && !l.startsWith(" "));
    return k < 0 ? [] : lines.slice(k, end < 0 ? undefined : end);
  }

  const linesWith = (file: string, n: number, words: string): string[] =>
    readFileSync(slidePath(file, n), "utf8")
      .split("\n")
      .filter((l) => l.includes(words));

  const head = (text: string): string => text.split("\n")[0] ?? "";

  describe("a new text box with a text size on its line", () => {
    it("whose size the save cannot read is made once, its line then that box's own", async () => {
      const file = await deckWith("Rafts at Lowmere");
      const words = "Nets go out at dawn.";
      pieceAdded(file, 2, `text box · x 0.80 y 5.10 w 11.50 h 0.80 · text 22 px: ${words}`);
      const first = await ao("save", file);
      const kept = linesWith(file, 2, words);
      const second = await ao("save", file);
      expect({
        first: head(first.text),
        kept: kept.map((l) => /^\{[a-z0-9]+\} text box · .* · text 22 px: /u.test(l)),
        second: head(second.text),
        boxes: linesWith(file, 2, words).length,
      }).toEqual({
        first: "Saved Kelp rafts.pptx: 1 change written, 1 not.",
        kept: [true],
        second: "Not saved: no line of the folder was written to Kelp rafts.pptx by this save; it keeps what the folder's earlier saves wrote.",
        boxes: 1,
      });
    });
  });

  const CHART = [
    "chart column",
    "  categories: Lowmere · Spratt · Cleave",
    '  series "2034": 14 · 22 · 9 · colour accent3',
    '  series "2035": 17 · 19 · 12 · colour accent5',
  ];

  describe("a new chart written under a slide's title", () => {
    it("keeps a line it cannot write under the chart, in place of the chart's own, never under the title", async () => {
      const file = await deckWith("Nets by quay");
      const lines = [...CHART, "  tick marks: outside"];
      lines[2] = '  series "2034": 14 · 22 · 9 · colour reddish';
      addedAfter(file, 2, "Nets by quay", lines);
      const first = await ao("save", file);
      const chart = blockOf(file, 2, /^\{[a-z0-9]+\} chart, /u);
      const second = await ao("save", file);
      expect({
        first: head(first.text),
        series: chart.filter((l) => l.startsWith("  series ")),
        kept: chart.filter((l) => l.includes("tick marks")),
        second: second.text.includes("Nets by quay"),
        title: blockOf(file, 2, /^\{[a-z0-9]+\} title /u).slice(1),
      }).toEqual({
        first: "Saved Kelp rafts.pptx: 2 changes written, 2 not.",
        series: [
          '  series "2034": 14 · 22 · 9 · colour reddish',
          '  series "2035": 17 · 19 · 12 · colour accent5',
        ],
        kept: ["  tick marks: outside"],
        second: false,
        title: [expect.stringMatching(/^ {2}\{[a-z0-9]+\} Nets by quay$/u)],
      });
    });
  });
});

describe("beside pieces that move", () => {
  const card = (name: string, x: number, text: string): GPiece => ({
    kind: "shape",
    name,
    geom: "roundRect",
    box: box(x, 4, 2.2, 1.2),
    fill: { rgb: "F2E6D9" },
    body: { paras: [{ runs: [{ text }] }] },
  });

  const pieces = [titleOf("Kiln"), boxOf("TextBox 2", 2, "Trug"), card("Card 3", 1, "Bisque"), card("Card 4", 4, "Raku")];

  const TEXT = "text box · x 8.00 y 3.00 w 3.00 h 0.60: Slip";

  const TABLE = "table · x 8.00 y 4.00 w 3.00 h 0.80\n  | Load | Day |\n  | Glaze | Friday |";

  const COPY = "rounded rectangle · x 8.00 y 5.50 w 2.20 h 1.20: Saggar";

  const CHART = 'chart column · x 7.00 y 2.00 w 5.00 h 3.00\n  title: Quern\n  categories: North · South\n  series "Loads": 3 · 5\n  alt: Loads';

  /** The first word of each of slide 1's pieces in the saved file, back to front; a chart's by its alt text. */
  const drawn = (file: string): string[] =>
    [...deckPart(file, "ppt/slides/slide1.xml").matchAll(/<p:(sp|graphicFrame)>.*?<\/p:\1>/gsu)].map(
      (m) => /<a:t>(\w+)/u.exec(m[0])?.[1] ?? /descr="(\w+)/u.exec(m[0])?.[1] ?? "",
    );

  /** Slide 1's piece lines put as `order` says: a word of a standing piece's line, or a new piece's lines. */
  async function put(...order: string[]): Promise<string> {
    const file = written("Kiln.pptx", smallDeck("Kiln", [{ layout: "Title Only", pieces }]));
    await ao("open", file);
    const path = slidePath(file, 1);
    const lines = readFileSync(path, "utf8").split("\n");
    const own = (word: string): string | undefined => lines.find((l) => l.startsWith("{") && l.endsWith(`: ${word}`));
    const from = lines.findIndex((l) => l.startsWith("{"));
    const to = lines.findLastIndex((l) => ["Kiln", "Trug", "Bisque", "Raku"].some((w) => own(w) === l));
    lines.splice(from, to - from + 1, ...order.map((x) => own(x) ?? x));
    writeFileSync(path, lines.join("\n"));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(0);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    return file;
  }

  it.each([
    ["a copied shape beside a line moved down", ["Kiln", "Bisque", COPY, "Raku", "Trug"], ["Kiln", "Bisque", "Saggar", "Raku", "Trug"]],
    ["a new chart, box, copy and table among lines moved", ["Kiln", CHART, "Raku", TEXT, COPY, "Trug", TABLE, "Bisque"], ["Kiln", "Loads", "Raku", "Slip", "Saggar", "Trug", "Load", "Bisque"]],
  ])("draws %s where its line stands", async (_, order, back) => {
    const file = await put(...order);
    expect(drawn(file)).toEqual(back);
  });
});

describe("in a box over the content place", () => {
  /** Slide 2 of the saved file: its empty content placeholders, its tables, and whether it holds `words`. */
  function slideTwo(file: string, words: string): { empty: number; tables: number; holds: boolean } {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    const shapes = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]);
    return {
      empty: shapes.filter((s) => /<p:ph [^>]*idx="1"/u.test(s) && !/<a:t>[^<]/u.test(s)).length,
      tables: (xml.match(/<a:tbl>/gu) ?? []).length,
      holds: xml.includes(words),
    };
  }

  it("writes `content: table` with a box and widths as a new table in that box", async () => {
    const file = written("Kite makers.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        `# slide · layout "${layout}"`,
        "title: Three makers",
        "content: table · x 0.60 y 1.85 w 12.13 h 2.50 · widths 4.00, 4.00, 4.13 in",
        "  | Maker | Price | Wait |",
        "  | Gherkin Sails | £140 | 3 weeks |",
        "  | Calabash Kites | £95 | 6 weeks |",
        "text box · x 0.60 y 5.40 w 12.13 h 0.60: Calabash Kites costs least and keeps you waiting longest.",
        "",
      ].join("\n"),
    );
    const s = await ao("save", file);
    const refused = s.text.split("\n").filter((l) => l.includes("not written") || l.includes("empty placeholder"));
    expect({ exit: s.exit, refused }).toEqual({ exit: 0, refused: [] });
    expect(slideTwo(file, "keeps you waiting")).toEqual({ empty: 0, tables: 1, holds: true });
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(
      /^\{[a-z0-9]+\} table 3 × 3 · x 0\.60 y 1\.85 w 12\.13 .* · widths 4\.00, 4\.00, 4\.13 in$/mu,
    );
  });
});
