// What stands on a new deck's slides starts on one line, fills the slide, and is of a size a room can read.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DECK_THEMES } from "@agentic-office/contracts";
import { pptxStarter } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, partOf, slideOf, slideXml, underTitle } from "./testing/new-deck.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const slide = (title: string, content: string, layout = "Title and Content"): string =>
  `# slide · layout "${layout}"\ntitle: ${title}\n${content}`;

describe("under a title of two lines", () => {
  const LONG = "The kiln at the lower yard fires twice as many pots a week as the old one did in a month of summer";

  const TABLE = `content:
  | Kiln | Pots | Fuel |
  | Lower yard | 240 | Gas |
  | Old barn | 60 | Wood |`;

  const CARDS = `content: pieces · row
  - icon: clock
    heading: Two days
    text: From raw to glazed
  - icon: users
    heading: Four hands
    text: One firing, one watch`;

  const CHART = `content: chart column
  categories: May · June
  series "Pots": 210 · 240
  alt: Pots rose from 210 in May to 240 in June`;

  describe("a title's lines and what stands under them", () => {
    it.each([
      ["a table", TABLE],
      ["cards", CARDS],
      ["a chart", CHART],
    ])("%s stands a quarter inch or more under two lines, and where the layout has it under one", async (_, content) => {
      const { file, saved } = await newDeck(slide(LONG, content), slide("Pots a week", content));
      expect(saved).not.toMatch(/^- .*(its place|chart .*⚑)/mu);
      expect(underTitle(file, 2)).toBeGreaterThanOrEqual(0.245);
      expect(underTitle(file, 3)).toBeGreaterThanOrEqual(0.245);
    });
  });
});

describe("a cover's title of two lines", () => {
  /** Seven words whose last line is one word on every starter's cover. */
  const TITLE = "How we cut delivery times in half";

  const OFFER = /a ↵ before "([^"]+)" would even its two lines/u;

  /** The cover's `label` line with `words` in place of what it holds. */
  const fill = (file: string, label: string, words: string): void => {
    edit(
      file,
      1,
      new RegExp(`^\\{[a-z0-9]+\\} ${label} · `, "u"),
      (l) => `${l.replace(/:.*$/u, "")}: ${words}`,
    );
  };

  describe("a new deck's cover title whose last line is one word", () => {
    it.each(DECK_THEMES)(
      "in the %s theme is offered the ↵ that evens its lines, with no ⚑, and written so it is offered none",
      async (theme) => {
        const file = written("Cover.pptx", pptxStarter(theme));
        await ao("open", file);
        fill(file, "kicker", "Operations review");
        fill(file, "subtitle", "Director of Operations");
        fill(file, "title", TITLE);
        const first = await ao("save", file);
        const made = readFileSync(slidePath(file, 1), "utf8");
        const word = OFFER.exec(made)?.[1] ?? "none";
        const even = TITLE.replace(` ${word}`, `↵${word}`);
        // The one edit: the title's words, which print on a line of their own.
        edit(file, 1, new RegExp(`^ {2}\\{[a-z0-9]+\\} ${TITLE}$`, "u"), (l) =>
          l.replace(TITLE, even),
        );
        const after = await ao("save", file);
        expect({
          told: /^Titles whose second line is one word.*\n- slides\/01-\w+\.md line \d+ \{\w+\} title: a ↵ before /mu.test(first.text),
          asked: /⚑ title/u.test(made),
          oneBreak: even.includes("↵"),
          written: /^Saved Cover\.pptx: 1 change written\./mu.test(after.text),
          saved: after.exit,
          after: /⚑ title|a ↵ before /u.test(readFileSync(slidePath(file, 1), "utf8")),
          faults: /No fault new since ao open is left in the file\./u.test(after.text),
        }).toEqual({
          told: true,
          asked: false,
          oneBreak: true,
          written: true,
          saved: 0,
          after: false,
          faults: true,
        });
      },
    );
  });
});

describe("sizes", () => {
  const sizes = (xml: string): number[] => [...xml.matchAll(/ sz="(\d+)"/gu)].map((m) => Number(m[1]) / 100);

  describe("a new deck", () => {
    it("gives the long date of a timeline a second line, and every step's words 18 pt", async () => {
      const dates = ["First week of March", "18 April", "Second week of May", "June", "September", "Before the frosts"];
      const steps = dates.map((d, i) => `  - heading: ${d}\n    text: Kiln ${i + 1} is lit`).join("\n");
      const { file, saved } = await newDeck(`# slide · layout "Title and Content"\ntitle: Six firings\ncontent: pieces · timeline\n${steps}`);
      const words = slideXml(file, 2).split("<p:sp>").filter((s) => dates.some((d) => s.includes(`<a:t>${d}</a:t>`)));
      expect(words).toHaveLength(6);
      expect(Math.min(...words.flatMap(sizes))).toBeGreaterThanOrEqual(17);
      expect(saved).not.toContain("⚑");
    });
  });
});

describe("the line to remember under cards", () => {
  describe("the line to remember under cards or dates", () => {
    const under = (file: string, n: number): number => {
      const { slide: s } = slideOf(file, n);
      const block = s.pieces.find((p) => p.kind === "group")?.box;
      const line = s.pieces.find((p) => p.placeholder?.idx === 2)?.box;
      return block === undefined || line === undefined ? Number.NaN : (line.y - block.y - block.h) / 914_400;
    };
    const FIGURE = `content: pieces · row
  - stat: 12
    text: cracked pots a week`;
    const DATES = `content: pieces · timeline
  - label: March
    heading: The vote
  - label: June
    heading: First firing`;

    it.each([
      ["a figure", FIGURE],
      ["dates", DATES],
    ])("stands a quarter of an inch under %s, with no ⚑", async (_, content) => {
      const { file, saved } = await newDeck(`${slide("The new kiln", content, "Content and Takeaway")}\ntakeaway: One vote is all it needs`);
      expect(under(file, 2)).toBeCloseTo(0.25, 1);
      expect(saved).not.toContain("its place");
    });
  });
});

describe("the line to remember once its table is gone", () => {
  const box = (text: string, label: string): number[] =>
    (new RegExp(`^\\{\\w+\\} ${label}(?: .*?)? · x ([\\d.]+) y ([\\d.]+) w ([\\d.]+) h`, "mu").exec(text) ?? []).slice(1).map(Number);

  it("a takeaway goes back to its place when the table over it is replaced by cards", async () => {
    const { file } = await newDeck(
      [
        '# slide · layout "Content and Takeaway"',
        "title: The west kiln fits",
        "content:",
        "  | We need | West |",
        "  | 60 pots a day | 70 |",
        "  | Two hands | One |",
        "takeaway: It does more with fewer.",
      ].join("\n"),
    );
    const path = slidePath(file, 2);
    const before = readFileSync(path, "utf8");
    const lines = before.split("\n");
    const from = lines.findIndex((l) => /^\{\w+\} content · table/u.test(l));
    let to = from + 1;
    while (lines[to]?.startsWith("  ") === true) to++;
    lines.splice(from, to - from, "pieces · row", "  - heading: 60 pots a day", "    text: It makes 70", "  - heading: Two hands", "    text: One does it");
    writeFileSync(path, lines.join("\n"));
    const saved = await ao("save", file);
    const after = readFileSync(slidePath(file, 2), "utf8");
    const [x, , w] = box(after, 'group "Pieces"');
    expect({ exit: saved.exit, was: (box(before, "takeaway")[1] ?? 9) < 5, now: box(after, "takeaway"), cards: [x, w] }).toEqual({
      exit: 0,
      was: true,
      now: [0.6, 5.65, 12.13],
      cards: [0.6, 12.13],
    });
  });
});

describe("a figure of several words", () => {
  /** The size in points the words are set at on slide 2 of a new deck with these three figures over a heading each. */
  async function sizesOf(name: string, figures: readonly string[]): Promise<(words: string) => number> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const items = figures.flatMap((f, i) => [`  - stat: ${f}`, `    heading: Way ${i + 1} home`, "    text: Half a taxi round the bay", "    icon: ship"]);
    writeFileSync(
      join(`${file}.ao`, "slides", "01a.md"),
      ['# slide · layout "Title Only"', "title: Three ways home", "pieces · row · x 0.60 y 1.80 w 6.60 h 4.20", ...items, ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const xml = deckPart(file, "ppt/slides/slide2.xml");
    return (words) => Number(new RegExp(`<a:r><a:rPr[^>]* sz="(\\d+)"(?:(?!</a:r>).)*<a:t>${words}</a:t>`, "su").exec(xml)?.[1]) / 100;
  }

  describe("a card's figure over its heading", () => {
    it("of one word stays larger, on its line", async () => {
      const size = await sizesOf("Short.pptx", ["96", "71", "110"]);
      expect(size("110")).toBeGreaterThan(size("Way 3 home") * 1.5);
    });
  });
});

describe("a table's rules", () => {
  const STYLES = "/ppt/tableStyles.xml";

  const TABLE = ["  | Shelf | Jars |", "  | Plum | 14 |", "  | Quince | 9 |"];

  const slide = (layout: string): string =>
    [`# slide · layout "${layout}"`, "title: Jars left in the cellar", "content:", ...TABLE].join("\n");

  const styleOf = (file: string, n: number): string =>
    /<a:tableStyleId>([^<]*)<\/a:tableStyleId>/u.exec(slideXml(file, n))?.[1] ?? "none";

  const defaultOf = (file: string): string => / def="([^"]*)"/u.exec(partOf(file, STYLES))?.[1] ?? "none";

  /** One part of the deck's table style: its fill and its words' colour, by theme slot, and the edges with a line. */
  function partLook(file: string, name: string): { fill: string; words: string; lines: string[] } {
    const xml = new RegExp(`<a:${name}>.*?</a:${name}>`, "su").exec(partOf(file, STYLES))?.[0] ?? "";
    const slot = (re: RegExp): string => re.exec(xml)?.[1] ?? "none";
    return {
      fill: slot(/<a:fill><a:solidFill><a:schemeClr val="(\w+)"/u),
      words: slot(/<\/a:fontRef><a:schemeClr val="(\w+)"/u),
      lines: [...xml.matchAll(/<a:(left|right|top|bottom|insideH|insideV)><a:ln w=/gu)].map((m) => m[1] ?? ""),
    };
  }

  describe("a table on a new deck", () => {
    it("is ruled between its rows alone, its words on white on the dark slide too", async () => {
      const { file } = await newDeck(slide("Title and Content"), slide("Closing"));
      expect({
        taken: [2, 3].map((n) => styleOf(file, n) === defaultOf(file)),
        rows: partLook(file, "wholeTbl"),
        header: partLook(file, "firstRow"),
        named: / · table style "([^"]*)"/u.exec(readFileSync(slidePath(file, 3), "utf8"))?.[1],
      }).toEqual({
        taken: [true, true],
        rows: { fill: "lt1", words: "dk1", lines: ["bottom", "insideH"] },
        header: { fill: "lt2", words: "dk2", lines: ["bottom"] },
        named: "Ruled Table - Accent 1",
      });
    });
  });
});
