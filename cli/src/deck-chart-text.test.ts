// A chart's words can be read: light on a dark slide or panel, of a size that suits the room its slide has.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, partOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("a new chart on a dark slide", () => {
  /** A slide on `layout`, "Closing" being drawn on the theme's dark colour, with a chart of two series called `name`. */
  const slide = (layout: string, name: string, kind = "column"): string =>
    `# slide · layout "${layout}"\ntitle: Reels spooled\n` +
    `chart ${kind} · x 1.00 y 2.40 w 7.00 h 3.60\n  title: ${name}\n  categories: East · West · North\n` +
    (kind === "pie"
      ? `  series "Spooled": 14 · 9 · 11\n`
      : `  series "Spooled": 14 · 9 · 11\n  series "Unspooled": 3 · 5 · 2\n`);

  /** A new deck with the slides, each saved before the next is written; the XML of its charts by their title. */
  async function charts(...slides: readonly string[]): Promise<(title: string) => string> {
    const file = written("Reels.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    for (const [i, text] of slides.entries()) {
      writeFileSync(join(`${file}.ao`, `slides/0${i + 1}a.md`), text);
      const saved = await ao("save", file);
      expect(saved.text, saved.text).toMatch(/chart/u);
    }
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const deck = opened.ok ? readDeck(opened.doc) : null;
    if (!opened.ok || deck?.ok !== true) throw new Error("the deck does not read");
    const texts = deck.model.kept.flatMap((k) => {
      const x = k.kind === "chart" ? partXml(opened.doc, k.part) : undefined;
      return x?.ok === true ? [x.xml.text] : [];
    });
    return (title) => texts.find((t) => t.includes(`<a:t>${title}</a:t>`)) ?? "";
  }

  /** The colours the chart's texts are in, each once. */
  const inks = (xml: string): string[] => [
    ...new Set(
      [...xml.matchAll(/<a:defRPr[^>]*>(?:<a:solidFill>(.*?)<\/a:solidFill>)?/gu)].map((m) => m[1] ?? "none"),
    ),
  ];

  const LIGHT = '<a:schemeClr val="bg1"/>';

  describe("a new chart on a dark slide", () => {
    it.each(["pie"])("has its texts in the slide's text colour: %s", async (kind) => {
      const of = await charts(slide("Closing", "Reels by yard", kind));
      expect(inks(of("Reels by yard"))).toEqual([LIGHT]);
    });
  });
});

describe("words hard to read on their panel", () => {
  const PANEL = "rectangle · x 0.60 y 1.70 w 7.60 h 4.60 · fill 14213D";

  const chart = (x: number, more: readonly string[] = [], kind = "column"): string[] => [
    `chart ${kind} · x ${x.toFixed(2)} y 1.90 w 7.00 h 4.20`,
    "  title: Jars by quarter",
    "  categories: Q1 | Q2 | Q3",
    '  series "Plum": 12 | 18 | 9',
    '  series "Pear": 7 | 11 | 14',
    ...more.map((l) => `  ${l}`),
  ];

  /** A new deck whose slide 2 holds these lines under its title, and the save's answer. */
  async function deck(...lines: readonly string[]): Promise<{ file: string; text: string }> {
    const file = written("Jars.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), ['# slide · layout "Title Only"', "title: Jars filled", ...lines, ""].join("\n"));
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    return { file, text };
  }

  const linesOf = (file: string): string[] => readFileSync(slidePath(file, 2), "utf8").split("\n");

  const flagsOf = (file: string): string[] => linesOf(file).filter((l) => l.includes("⚑"));

  const inkOf = (lines: readonly string[]): string[] => lines.filter((l) => l.trim().startsWith("text colour:"));

  function chartXml(file: string): string {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const parts = opened.ok ? packageParts(opened.doc) : [];
    return parts.filter((x) => /\/charts\/chart\d+\.xml$/u.test(x.name)).map((x) => x.xml?.text ?? "").join("\n");
  }

  /** The save's answer after the first line `find` matches is changed. */
  async function saved(file: string, find: RegExp, to: (line: string) => string): Promise<{ exit: number; text: string }> {
    edit(file, 2, find, to);
    return ao("save", file);
  }

  describe("a chart on a dark panel", () => {
    it("is made with light words where its lines say so", async () => {
      const { file } = await deck(PANEL, ...chart(0.9, ["text color: FFFFFF"]));
      expect({ flags: flagsOf(file), ink: inkOf(linesOf(file)) }).toEqual({ flags: [], ink: ["  text colour: FFFFFF"] });
    });
  });

  describe("the line `text colour:` under a chart", () => {
    it("leaves labels inside the bars as they are", async () => {
      const { file } = await deck(...chart(0.9));
      await ao("close", file);
      const part = "/ppt/charts/chart1.xml" as PartName;
      writeFileSync(file, partsRewritten(readFileSync(file), () => [part], (xml) => xml.replaceAll('<c:dLblPos val="outEnd"/>', '<c:dLblPos val="inEnd"/>')));
      expect((await ao("open", file)).exit).toBe(0);
      const inside = (xml: string): string[] => xml.match(/<c:dLbls>.*?<\/c:dLbls>/gsu) ?? [];
      const before = inside(chartXml(file));
      expect(before.length).toBeGreaterThan(0);
      expect((await saved(file, /^ {2}title: /u, (l) => `${l}\n  text colour: accent2`)).exit).toBe(0);
      expect(inside(chartXml(file))).toEqual(before);
      expect(chartXml(file)).toMatch(/<c:legend>.*<a:schemeClr val="accent2"\/>.*<\/c:legend>/su);
    });

    it("goes back to the text's own colour once deleted", async () => {
      const { file } = await deck(PANEL, ...chart(0.9, ["text colour: bg1"]));
      edit(file, 2, /^ {2}text colour: bg1$/u, () => "  ");
      const { exit, text } = await ao("save", file);
      expect(exit, text).toBe(0);
      expect(text).toContain("text colour set to tx1");
      expect(inkOf(linesOf(file))).toEqual([]);
    });

    it("is what a colour typed on the chart's own line is answered with", async () => {
      const { file } = await deck(...chart(0.9));
      const { text } = await saved(file, /^\{[a-z0-9]+\} chart, /u, (l) => `${l} · words bg1`);
      expect(text).toContain("the colour of its words goes on a line under it, `text colour: bg1`");
    });
  });
});

describe("the text size line", () => {
  const HEAD = {
    "a new slide's placeholder": `# slide · layout "Title and Content"\ntitle: Boats on the water\ncontent: chart column\n`,
    "a box of its own": `# slide · layout "Title Only"\ntitle: Boats on the water\nchart column · x 1.00 y 2.00 w 8.00 h 4.00\n`,
  };

  type Place = keyof typeof HEAD;

  const DATA = "  categories: May · June · July\n";

  const SERIES = `  series "Kayaks": 40 · 55 · 62`;

  /** A new deck whose second slide has a chart in `place` with `lines` under it, after the save that made it. */
  async function charted(
    place: Place,
    lines: string,
    series = SERIES,
  ): Promise<{ readonly file: string; readonly exit: number; readonly text: string }> {
    const file = written("Boats.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/02.md"), `${HEAD[place]}${DATA}${series}\n${lines}`);
    return { file, ...(await ao("save", file)) };
  }

  /** The XML of the deck's chart. */
  function chartXml(file: string): string {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const deck = opened.ok ? readDeck(opened.doc) : null;
    if (!opened.ok || deck?.ok !== true) throw new Error("the deck does not read");
    const part = deck.model.kept.find((k) => k.kind === "chart")?.part;
    const x = part === undefined ? undefined : partXml(opened.doc, part);
    if (x?.ok !== true) throw new Error("the deck's chart does not read");
    return x.xml.text;
  }

  /** The sizes the chart's part gives its category axis and its data labels, in points. */
  function sizes(file: string): Record<string, number[]> {
    const xml = chartXml(file);
    const of = (el: string): number[] => {
      const block = new RegExp(`<c:${el}>[\\s\\S]*?</c:${el}>`, "u").exec(xml)?.[0] ?? "";
      return [...new Set([...block.matchAll(/\ssz="(\d+)"/gu)].map((m) => Number(m[1]) / 100))];
    };
    return { axis: of("catAx"), labels: of("dLbls") };
  }

  describe("a new chart's `text size:` line, in the save that makes the chart", () => {
    it("goes with the series' colour and the value axis of a chart in a new slide's placeholder", async () => {
      const { file, exit, text } = await charted(
        "a new slide's placeholder",
        "  text size: 16 pt\n  value axis: 0 to 80\n",
        `${SERIES} · colour accent3`,
      );
      const xml = chartXml(file);
      expect({ exit, ...sizes(file) }, text).toEqual({ exit: 0, axis: [16], labels: [16] });
      expect(xml).toContain('<c:max val="80"/><c:min val="0"/>');
      expect(/<c:ser>[\s\S]*?<c:spPr>[\s\S]*?<\/c:spPr>/u.exec(xml)?.[0]).toContain('val="accent3"');
    });
  });

  describe("a line under a chart that is none of its lines", () => {
    const FORM = "`text size: data labels 16 pt`, or `text size: 16 pt` for every text of the chart";

    it("a size typed under a chart that stands is named so too, and the form it names is taken", async () => {
      const { file } = await charted("a new slide's placeholder", "");
      const path = slidePath(file, 2);
      const was = readFileSync(path, "utf8");
      writeFileSync(path, was.replace(/^ {2}series .*$/mu, (l) => `${l}\n  labels 16 pt`));
      const saved = await ao("save", file);
      expect(saved.exit, saved.text).toBe(1);
      expect(saved.text).toContain(FORM);
      expect(saved.text).not.toContain("no tool here changes it");
      writeFileSync(path, was.replace(/^ {2}text size: .*$/mu, "  text size: data labels 16 pt"));
      const again = await ao("save", file);
      expect({ exit: again.exit, labels: sizes(file).labels }, again.text).toEqual({ exit: 0, labels: [16] });
    });

    it.each([ "y axis: hidden"])("a setting no save has, `%s`, is told what a chart takes, not to go in a text box", async (line) => {
      const { exit, text } = await charted("a new slide's placeholder", `  ${line}\n`);
      expect(exit, text).toBe(1);
      const said = text.split("\n").find((l) => l.includes(`"${line}"`)) ?? "";
      expect(said).toMatch(/^- slides\/02\.md line 6: .*`legend:`, `number format:`, `value axis:`/u);
      expect(said).not.toContain("text box");
    });
  });
});

describe("labels on a new slide", () => {
  const chart = (kind: string, categories: readonly string[], values: readonly number[], ...more: readonly string[]): string =>
    [`chart ${kind}`, `  categories: ${categories.join(" · ")}`, `  series "Pots": ${values.join(" · ")}`, ...more, "  alt: Pots made"].join("\n");

  const POTS = chart("column", ["May", "June", "July"], [210, 240, 260]);

  const slide = (layout: string, ...lines: readonly string[]): string => [`# slide · layout "${layout}"`, "title: Pots a week", ...lines].join("\n");

  /** The least text size of the deck's one chart, in points. */
  async function least(text: string): Promise<number> {
    const { file } = await newDeck(text);
    return Math.min(...[...partOf(file, "/ppt/charts/chart1.xml").matchAll(/ sz="(\d+)"/gu)].map((m) => Number(m[1]))) / 100;
  }

  describe("the words of a new chart", () => {
    it("are 18 pt across the whole slide", async () => {
      expect(await least(slide("Title and Content", `content: ${POTS}`))).toBe(18);
    });

    it("are less where the numbers of an axis that runs across would", async () => {
      const names = Array.from({ length: 9 }, (_, i) => `The kiln at bay ${i + 1} of the east yard`);
      const values = names.map((_, i) => 21_000 + i * 2_000);
      const size = await least(slide("Title and Content", `content: ${chart("bar", names, values, "  number format: £#,##0")}`));
      expect(size).toBeGreaterThanOrEqual(14);
      expect(size).toBeLessThan(18);
    });
  });
});

describe("a text size no chart holds", () => {
  /** briefing.12's chart is on slide 6. */
  const CHART = 6;

  /** The deck opened, its chart's text sizes set to `sizes`, or on slide 2 a new chart with them, and saved. */
  async function saved(sizes: string, fresh: boolean): Promise<{ exit: number; text: string; file: string }> {
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    await ao("open", file);
    if (fresh)
      pieceAdded(
        file,
        2,
        `chart column · x 0.50 y 2.00 w 6.00 h 3.50\n  title: Eel traps\n  categories: Weir · Sluice · Fen\n  series "Set": 41 · 44 · 47\n  legend: bottom\n  data labels\n  text size: ${sizes}\n`,
      );
    else {
      const path = slidePath(file, CHART);
      const has = /^ {2}text size: /mu.test(readFileSync(path, "utf8"));
      if (has) edit(file, CHART, /^ {2}text size: /u, () => `  text size: ${sizes}`);
      else writeFileSync(path, readFileSync(path, "utf8").replace(/^ {2}legend: .*$/mu, (l) => `${l}\n  text size: ${sizes}`));
    }
    return { ...(await ao("save", file)), file };
  }

  /** Every chart part of the deck, as text. */
  function chartsOf(file: string): string {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const deck = readDeck(opened.doc);
    if (!deck.ok) throw new Error("the deck does not read");
    return deck.model.kept
      .filter((k) => k.kind === "chart")
      .map((k) => partXml(opened.doc, k.part))
      .map((x) => (x?.ok === true ? x.xml.text : ""))
      .join("\n");
  }

  describe("a text size no chart holds", () => {
    it.each([
      [true, "3.5"],
    ])("is not written, and the receipt says how tall its line is (a new chart: %s)", async (fresh, tall) => {
      const { exit, text, file } = await saved("title 900 pt", fresh);
      expect({ exit, text, size: /sz="90000"/u.test(chartsOf(file)) }).toEqual({
        exit: 1,
        text: expect.stringContaining(
          `text size set: title 900 pt. Not written: at 900 pt one line of text is 15 in tall, and the chart ${tall} in; expected a size the chart holds`,
        ),
        size: false,
      });
    });

    it("is not held against a size that only does not fit: that is written, and said once", async () => {
      const { exit, text } = await saved("value axis 60 pt · category axis 60 pt", true);
      const said = text.split("\n").filter((l) => l.includes("category axis: at 60 pt"));
      expect({ exit, said: said.length }).toEqual({ exit: 0, said: 1 });
    });
  });
});

describe("the chart a table is offered", () => {
  /** What the save says of a new slide with this table. */
  const saved = async (...rows: readonly string[]): Promise<string> =>
    (await newDeck(`# slide · layout "Title and Content"\ntitle: What the ferry costs\ncontent: table · text 14 pt\n${rows.map((r) => `  | ${r} |`).join("\n")}`)).saved;

  describe("the chart offered for a table that leaves room", () => {
    it("leaves out the row that totals the others, and says so", async () => {
      const text = await saved("Item | Cost", "Diesel | 420", "Crew | 610", "Berth | 180", "Total | 1,210");
      expect(text).toContain("Filled by a chart of its numbers, their total left to the title");
      expect(text).toContain("categories: Diesel · Crew · Berth\n");
      expect(text).toContain('series "Cost": 420 · 610 · 180\n');
    });

    it("is none for rows of unlike things, whose bars would stand on one scale", async () => {
      for (const rows of [["Crew at quarter end | 216", "Casual hands | 25", "Days lost for each of them | 5.4"], ["Spent | 4,305", "Against the plan | -15"]])
        expect(await saved("Measure | Q1", ...rows)).not.toContain("a chart of its");
    });
  });
});
