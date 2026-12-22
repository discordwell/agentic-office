// A new block of cards, figures or dates is drawn in the room its slide has, with every part its lines name.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { fitSlide, packMetrics } from "@agentic-office/service/core/fit";
import { pieceAt, readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("each part of a card", () => {
  interface Read {
    readonly line: string;
    readonly paragraphs: string[];
  }

  /** Slide n's pieces as the folder reads them back: each piece's line and its paragraphs, their marks taken off. */
  function piecesOn(file: string, n: number): Read[] {
    const out: { line: string; paragraphs: string[] }[] = [];
    let depth = -1;
    for (const l of readFileSync(slidePath(file, n), "utf8").split("\n")) {
      const indent = l.length - l.trimStart().length;
      const m = /^\{[a-z0-9]+\} (.*)$/u.exec(l.trim());
      if (m !== null && / · x [\d.]+ y /u.test(l)) {
        out.push({ line: l, paragraphs: [] });
        depth = indent;
      } else if (m !== null && indent === depth + 2)
        out.at(-1)?.paragraphs.push((m[1] ?? "").replace(/\*/gu, ""));
    }
    return out;
  }

  /** A new deck with `slides` after its cover, saved whatever the save's exit: the deck and the save's receipt. */
  async function saved(
    slides: readonly string[],
    onto?: string,
  ): Promise<{ file: string; text: string }> {
    const file = written("Deck.pptx", onto === undefined ? new Uint8Array() : readFileSync(onto));
    if (onto === undefined) {
      rmSync(file);
      await ao("new", file);
    } else await ao("open", file);
    slides.forEach((s, i) =>
      writeFileSync(join(`${file}.ao`, `slides/9${"abcdefgh"[i] ?? "z"}.md`), s),
    );
    return { file, text: (await ao("save", file)).text };
  }

  const rowSlide = (
    title: string,
    items: readonly (readonly string[])[],
    layout = "Title and Content",
  ): string =>
    `# slide · layout "${layout}"\ntitle: ${title}\n${layout === "Title Only" ? "pieces · row\n" : "content: pieces · row\n"}${items.map((c) => `- ${c.join("\n  ")}`).join("\n")}\n`;

  /** Each card's line on the slide titled `title`: a rounded rectangle's. */
  function cardsOf(file: string, title: string): Read[] {
    for (let n = 1; ; n++) {
      const pieces = piecesOn(file, n);
      if (pieces.some((p) => p.line.includes(title) || p.paragraphs.includes(title)))
        return pieces.filter((p) => / rounded rectangle · /u.test(p.line));
    }
  }

  describe("a row of new cards", () => {
    it("of two parts side by side has one height, and every card's words fit", async () => {
      const long = [
        [
          "label: Shift lead time",
          "stat: $71,000",
          "text: Each shift lead spends about forty minutes a day copying paper checks",
        ],
        [
          "label: Write-offs",
          "stat: $99,000",
          "text: Avoided by catching a missed check within the hour",
        ],
      ];
      const short = [
        ["label: plants", "stat: 2"],
        ["label: chains", "stat: 3"],
        ["label: people", "stat: 410"],
      ];
      const slide = `${rowSlide("Two parts in a row", long, "Title Only")}pieces · row · beside\n${short.map((c) => `  - ${c.join("\n    ")}`).join("\n")}\n`;
      const { file } = await saved([slide]);
      const cards = cardsOf(file, "Two parts in a row");
      const heights = cards.map((c) => / h ([\d.]+)/u.exec(c.line)?.[1]);
      expect({
        cards: heights.length,
        heights: new Set(heights).size,
        fit: cards.every((c) => / · fits/u.test(c.line)),
      }).toEqual({ cards: 5, heights: 1, fit: true });
    });
  });

  describe("a new chip", () => {
    it("draws every part its piece is written with, and its words fit", async () => {
      const items = [
        ["chip: Pilot", "label: Label on a chip"],
        ["chip: Live", "text: Text on a chip"],
        ["chip: Planned"],
      ];
      const { file } = await saved([rowSlide("Chips with words", items)]);
      const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
      // A word drawn is on a piece's line, which an anchor starts; a line not written holds none.
      const drawn = (w: string): boolean =>
        lines.some((l) => /^\s*\{[a-z0-9]+\} /u.test(l) && l.includes(w));
      expect({
        words: ["Pilot", "Label on a chip", "Live", "Text on a chip", "Planned"].filter(
          (w) => !drawn(w),
        ),
        flags: lines.filter((l) => /⚑ (?:may )?overflow/u.test(l)),
      }).toEqual({ words: [], flags: [] });
    });
  });
});

describe("a card begun by a dash alone", () => {
  const CARDS = [
    "  -",
    "    icon: clock",
    "    stat: 71%",
    "    text: of pots glazed within a week",
    "  - ",
    "    icon: users",
    "    stat: 9",
    "    text: hours a week at the kiln",
  ];

  const wordsOf = (xml: string): string[] => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "");

  describe("a dash alone on its line", () => {
    it("is a card of the lines under it on a new slide", async () => {
      const { file, saved } = await newDeck(
        ['# slide · layout "Title and Content"', "title: Most pots are glazed in a week", "content: pieces · row", ...CARDS].join("\n"),
      );
      expect(saved).toContain("2 pieces composed on the slide");
      expect(saved).not.toContain("Not written");
      const words = wordsOf(slideXml(file, 2));
      expect(words).toEqual(expect.arrayContaining(["71%", "of pots glazed within a week", "9", "hours a week at the kiln"]));
      expect(words).not.toContain("-");
    });

    it("with nothing under it is refused with the line to write", async () => {
      const { saved } = await newDeck(
        ['# slide · layout "Title and Content"', "title: Most pots are glazed in a week", "content: pieces · row", "  - heading: Two hands", "  -"].join("\n"),
      );
      expect(saved).toContain("line 5: not written: a `-` with nothing under it: write the card's words, as `- heading: Words`, or delete the line");
    });
  });
});

describe("beside words that stand", () => {
  const PYTHON_PPTX = join(import.meta.dirname, "testing/python-pptx-notes.pptx");

  /** Slide 4 of the python-pptx deck: "Next steps", its body placeholder holding "Decide by 19 February" at its top. */
  const NEXT_STEPS = 4;

  /** A fault the save names of new pieces drawn over another piece, in its receipt or under a piece's line. */
  const OVER = /Words drawn over or under another piece|⚑ in front of/u;

  async function pythonPptx(): Promise<string> {
    const file = written("Deck.pptx", new Uint8Array(readFileSync(PYTHON_PPTX)));
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  describe("new pieces on a slide whose body holds a line at its top", () => {
    it("that do not fit under it are not written: the line is named with what to write, and the block kept", async () => {
      const file = await pythonPptx();
      const block = [
        "pieces · column",
        ...Array.from({ length: 12 }, (_, i) => [
          `  - heading: Step ${i + 1}`,
          "    text: Each cook checks the fridge and the hot hold every two hours and signs the tablet",
        ]).flat(),
      ];
      pieceAdded(file, NEXT_STEPS, block.join("\n"));
      const before = readFileSync(slidePath(file, NEXT_STEPS), "utf8").split("\n");
      const head = before.indexOf("pieces · column") + 1;
      const saved = await ao("save", file);
      const text = readFileSync(slidePath(file, NEXT_STEPS), "utf8");
      const named = new RegExp(
        `^- slides/\\S+ line ${head}: .*not written: .*free.*slide of their own`,
        "imu",
      );
      const kept = text.split("\n");
      const at = kept.indexOf("pieces · column");
      expect({
        named: named.test(saved.text),
        drawn: / group "Pieces"/u.test(text),
        over: OVER.test(saved.text),
        kept: kept.slice(at, at + block.length),
      }).toEqual({ named: true, drawn: false, over: false, kept: block });
    });
  });
});

describe("on a dark block of the layout", () => {
  const slide = (...lines: string[]): string =>
    ['# slide · layout "Big Number"', "title: The well is deep enough", ...lines, "takeaway: It held through August."].join("\n");

  /** The shapes of slide 2 that hold one of these words, and those that hold none and are drawn with a fill. */
  async function drawn(text: string, words: RegExp): Promise<{ saved: string; said: string[]; filled: string[] }> {
    const { file, saved } = await newDeck(text);
    const shapes = slideXml(file, 2).split(/<p:sp>/u).slice(1);
    const fill = (s: string): boolean => /<a:solidFill>/u.test(/<p:spPr>.*?<\/p:spPr>/su.exec(s)?.[0] ?? "");
    return { saved, said: shapes.filter((s) => words.test(s)), filled: shapes.filter(fill) };
  }

  const colours = (shapes: readonly string[]): string[] =>
    [...new Set(shapes.flatMap((s) => [...s.matchAll(/<a:rPr[^>]*>.*?<a:schemeClr val="(\w+)"/gsu)].map((m) => m[1] ?? "")))].sort();

  describe("pieces on a layout's dark block", () => {
    it("has a lone figure and its words light on the block, in no card", async () => {
      const d = await drawn(slide("content: pieces · row", "  - stat: 41 m", "    text: down to the water, measured in May"), /41 m|down to the water/u);
      expect(d.filled).toEqual([]);
      expect(colours(d.said)).toEqual(["accent2", "bg1"]);
      expect(d.saved).not.toContain("⚑");
    });
  });
});

describe("dates of a timeline", () => {
  /** Within this, 0.005 in, two lines start level. */
  const LEVEL = 4_572;

  interface Step {
    readonly lines: number;
    readonly broken: boolean;
    /** Where the words under the date start on the slide. */
    readonly under: number;
    readonly fits: boolean;
  }

  /** Each date's step in the saved deck's second slide, by the fit of its text box. */
  function stepsOf(file: string, dates: readonly string[]): Map<string, Step> {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const deck = readDeck(opened.doc);
    if (!deck.ok) throw new Error("the deck does not read");
    const slide = deck.model.slides[1];
    if (slide === undefined) throw new Error("no second slide");
    const out = new Map<string, Step>();
    for (const b of fitSlide(deck.model, slide, packMetrics()).bodies) {
      const first = pieceAt(slide.pieces, b.path)?.text?.paragraphs[0];
      const runs = first?.runs ?? [];
      const words = runs.map((r) => (r.kind === "text" ? r.text : " ")).join("");
      const date = dates.find((d) => words.replace(/\s+/gu, " ").trim() === d);
      const lines = b.layout.lines[0] ?? 0;
      if (date !== undefined)
        out.set(date, {
          lines,
          broken: runs.some((r) => r.kind === "break"),
          under: b.box.y + (b.layout.words[lines]?.y ?? Number.NaN),
          fits: b.layout.status === "fits",
        });
    }
    return out;
  }

  /** A new deck whose second slide is a timeline of `dates`, saved: the save's exit and each date's step. */
  async function timeline(dates: readonly string[]): Promise<{ saved: number; steps: Step[] }> {
    const file = written("Plan.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const steps = dates.map((d, i) => `  - heading: ${d}\n    text: Stage ${i + 1} opens`).join("\n");
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      `# slide · layout "Title Only"\ntitle: The stages\npieces · timeline\n${steps}\n`,
    );
    const saved = await ao("save", file);
    return { saved: saved.exit, steps: [...stepsOf(file, dates).values()] };
  }

  /** What a row of dates must show: each found, none broken, none cut, the words under them level. */
  function laidOut(r: { saved: number; steps: Step[] }, count: number) {
    const unders = r.steps.map((s) => s.under);
    return {
      saved: r.saved,
      dates: r.steps.length === count,
      broken: r.steps.filter((s) => s.broken).length,
      cut: r.steps.filter((s) => !s.fits).length,
      level: Math.max(...unders) - Math.min(...unders) <= LEVEL,
    };
  }

  describe("a new timeline", () => {
    it("whose dates do not all fit one line wraps each as its box does, the words under them level", async () => {
      const dates = [
        "4 May 2027",
        "18 September 2027",
        "2 June 2027",
        "27 November 2027",
        "9 July 2027",
        "21 December 2027",
        "1 March 2028",
        "30 September 2028",
      ];
      const r = await timeline(dates);
      expect({
        ...laidOut(r, dates.length),
        wraps: Math.max(...r.steps.map((s) => s.lines)) > 1,
      }).toEqual({
        saved: 0,
        dates: true,
        broken: 0,
        cut: 0,
        level: true,
        wraps: true,
      });
    });
  });
});
