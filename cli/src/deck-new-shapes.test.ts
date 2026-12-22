// A shape typed by its name and box is drawn so, in the look of the deck's own shapes, with its words as they were
// typed.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { chartOpened, connectorsIn, lineIn, step } from "./testing/flow-chart.ts";
import { newDeck } from "./testing/new-deck.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("named as a slide's lines name one", () => {
  const CHAIN = [
    "rectangle · x 1.00 y 2.50 w 2.50 h 1.00: Carded",
    "rounded rectangle · x 5.00 y 2.50 w 2.50 h 1.00 · fill 1F4E79: Felted",
    "oval · x 9.00 y 2.50 w 2.50 h 1.00 · words 7A3B12 on FBE9D7 · text 16 pt: Rolled",
    'arrow from "Carded" to "Felted"',
    'arrow from "Felted" to "Rolled": by noon',
  ].join("\n");

  /** What each of the chain's lines is in the file read anew. */
  const chainIn = async (file: string, n: number): Promise<string[]> =>
    (await reread(file, n)).split("\n").filter((l) => /: (?:Carded|Felted|Rolled|by noon)$| arrow from /u.test(l));

  it("makes shapes by the names a slide's lines have, and the arrows that chain them, in one save", async () => {
    const file = await chartOpened([]);
    pieceAdded(file, 1, CHAIN);
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/Not written|@(?:piece|new|name)/u);
    expect(text).toContain('an arrow added from "Felted" to "Rolled", with "by noon" beside it');
    expect(exit).toBe(0);
    const lines = await chainIn(file, 1);
    expect(lines).toHaveLength(6);
    expect(lines[0]).toMatch(/\} rectangle · x 1\.00 y 2\.50 w 2\.50 h 1\.00 · fits .*centered.*: Carded$/u);
    // Words on a dark fill the line gives are in the colour that reads there.
    expect(lines[1]).toMatch(/\} rounded rectangle · .*words bg1 on 1F4E79.*: Felted$/u);
    expect(lines[2]).toMatch(/\} oval · .*text 16 pt.*words 7A3B12 on FBE9D7.*: Rolled$/u);
    expect(connectorsIn(file)).toHaveLength(2);
    expect(deckPart(file, "/ppt/slides/slide1.xml")).toContain('prst="ellipse"');
  });

  it("gives one among a group's members the look of the member above it", async () => {
    const file = await chartOpened([
      { kind: "group", name: "Chart", box: box(1, 2, 7.6, 0.8), children: [step("card the wool", 1, 2), step("lay the batt", 7, 2)] },
    ]);
    edit(file, 1, /: card the wool$/u, (l) => `${l}\n  diamond · x 4.00 y 1.80 w 2.00 h 1.20: Dry?`);
    const { exit, text } = await ao("save", file);
    expect(text).toMatch(/takes a diamond in the look of \{\w+\} at x 4\.00 y 1\.80 w 2\.00 h 1\.20: "Dry\?"/u);
    expect(exit).toBe(0);
    expect(await reread(file, 1)).toMatch(/^ {2}\{\w+\} diamond · x 4\.00 y 1\.80 w 2\.00 h 1\.20 .*text 12 pt.*: Dry\?$/mu);
  });

  it("names what a new shape's line lacks, and calls a piece not made no inner name", async () => {
    const file = await chartOpened([]);
    pieceAdded(file, 1, 'hexagon: Carded\nrectangle · x 5.00 y 2.50 w 2.50 h 1.00 · widths 2.00, 3.00 in: Felted\narrow from "Carded" to "Felted"');
    const before = readFileSync(slidePath(file, 1), "utf8");
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(1);
    expect(text).toContain("a new hexagon gives its box: `hexagon · x 1.00 y 2.00 w 2.50 h 1.00: words`");
    expect(text).toContain('"widths 2.00, 3.00 in" is no fact a new rectangle takes');
    expect(text).not.toMatch(/@(?:piece|new|name)/u);
    expect(readFileSync(slidePath(file, 1), "utf8")).toBe(before);
  });
});

describe("joined by a line typed by its box", () => {
  /** One slide: two rounded boxes of words, joined by a connector. */
  const stages = (): Uint8Array =>
    writePptx({
      title: "Bisque stages",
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
        {
          layout: "Title Only",
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Bisque stages" }] }] },
            },
            {
              kind: "shape",
              name: "Wedging 2",
              geom: "roundRect",
              box: box(1, 2.3, 1.6, 0.8),
              body: { paras: [{ runs: [{ text: "wedge the clay", size: 12 }] }] },
            },
            {
              kind: "shape",
              name: "Pugmill 3",
              geom: "roundRect",
              box: box(4, 2.3, 1.6, 0.8),
              body: { paras: [{ runs: [{ text: "pug the scraps", size: 12 }] }] },
            },
            {
              kind: "connector",
              name: "Arrow 4",
              box: box(2.6, 2.7, 1.4, 0),
              from: "Wedging 2",
              to: "Pugmill 3",
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  const SHAPE = "rounded rectangle · x 7.00 y 2.30 w 1.60 h 0.80 · text 12 pt: knead the slab";

  it("copies a new rounded rectangle and joins it to the shape a line typed by its box runs from", async () => {
    const file = written("Bisque stages.pptx", stages());
    await ao("open", file);
    const path = slidePath(file, 1);
    const opened = readFileSync(path, "utf8");
    expect(opened).toMatch(/^\{[a-z0-9]+\} rounded rectangle · /mu);
    expect(opened).toMatch(/^\{[a-z0-9]+\} arrow from |^\{[a-z0-9]+\} line from /mu);
    writeFileSync(path, `${opened.trimEnd()}\n${SHAPE}\nconnector · x 5.60 y 2.70 w 1.40 h 0.00\n`);
    const { exit, text } = await ao("save", file);
    expect(text).toContain("a rounded rectangle added, a copy of");
    expect(exit).toBe(0);
    expect(readFileSync(path, "utf8")).toMatch(/^\{\w+\} line from \{\w+\} right to \{\w+\} left · x 5\.60 y 2\.70 w 1\.40 h 0\.00/mu);
  });
});

describe("with a list in it", () => {
  interface Line {
    readonly text: string;
    readonly algn: string;
    /** The bullet's sign, "" for none written, "none" where it is taken off. */
    readonly bullet: string;
    /** Its words hang off where the line starts. */
    readonly hangs: boolean;
  }

  /** The paragraphs of the shape on a slide that holds `words`, as the file has them. */
  function linesOf(file: string, n: number, words: string): Line[] {
    const sp = deckPart(file, `/ppt/slides/slide${n}.xml`).split("<p:sp>").find((s) => s.includes(words)) ?? "";
    return (sp.match(/<a:p>[^]*?<\/a:p>/gu) ?? []).map((p) => {
      const pPr = /<a:pPr\b[^]*?(?:\/>|<\/a:pPr>)/u.exec(p)?.[0] ?? "";
      return {
        text: [...p.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]).join(""),
        algn: /\balgn="(\w+)"/u.exec(pPr)?.[1] ?? "",
        bullet: /<a:buNone\/>/u.test(p) ? "none" : (/<a:buChar char="([^"]+)"/u.exec(p)?.[1] ?? ""),
        hangs: /\bindent="-\d+"/u.test(p) && /\bmarL="[1-9]\d*"/u.test(p),
      };
    });
  }

  const head = { text: "In spring", algn: "l", bullet: "", hangs: false };

  const point = (text: string): Line => ({ text, algn: "l", bullet: "•", hangs: true });

  const LIST = "\n  **In spring**\n  • Card the wool\n  • Wet the felt";

  type GPara = NonNullable<Extract<GPiece, { kind: "shape" }>["body"]>["paras"][number];

  /** A shape of the slide's own, each of `paras` a line of it. */
  const drawn = (geom: string, y: number, paras: readonly GPara[]): GPiece => ({ kind: "shape", name: "Own", geom, box: box(1, y, 4, 1), body: { paras } });

  const run = (text: string): GPara["runs"] => [{ text, size: 12 }];

  /** The words of a piece's lines in the slide's file, from its own line to the next piece's, anchors taken off. */
  const shown = (text: string, words: string): string[] => {
    const all = text.split("\n").map((l) => l.replace(/\{\w+\} /u, ""));
    const at = all.findIndex((l) => l.includes(words));
    return all.slice(at, at + 3).map((l) => l.trim());
  };

  it.each([
    ["a shape of another kind", "diamond"],
  ])("makes one in the look of %s, whose words stand centred", async (_what, name) => {
    const file = await chartOpened([drawn("rect", 1.5, [{ align: "ctr", runs: run("Trim it") }])]);
    pieceAdded(file, 1, `${name} · x 1.00 y 3.00 w 4.00 h 2.50${LIST}`);
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/not written/iu);
    expect(exit).toBe(0);
    expect(linesOf(file, 1, "In spring")).toEqual([head, point("Card the wool"), point("Wet the felt")]);
    expect(linesOf(file, 1, "Trim it")[0]?.algn).toBe("ctr");
  });

  it("numbers the lines of a new shape and a new text box typed with numbers, and keeps a list's levels", async () => {
    const file = await chartOpened([]);
    const steps = "\n  1. Card the wool\n  2. Wet the felt";
    pieceAdded(
      file,
      1,
      [
        `rectangle · x 1.00 y 2.00 w 4.00 h 1.50${steps}`,
        `text box · x 6.00 y 2.00 w 4.00 h 1.00${steps.replace("Card", "Comb")}`,
        "oval · x 1.00 y 4.00 w 4.00 h 2.50\n  • Roll the mat\n    • Both ways\n  • Dry it flat",
      ].join("\n"),
    );
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/not written/iu);
    expect(exit).toBe(0);
    const now = await reread(file, 1);
    expect(shown(now, "Card the wool").slice(0, 2)).toEqual(["1. Card the wool", "2. Wet the felt"]);
    expect(shown(now, "Comb the wool").slice(0, 2)).toEqual(["1. Comb the wool", "2. Wet the felt"]);
    expect(deckPart(file, "/ppt/slides/slide1.xml").match(/<a:buAutoNum type="arabicPeriod"/gu)).toHaveLength(4);
    const starts = (words: string): number => {
      const p = deckPart(file, "/ppt/slides/slide1.xml").match(/<a:p>[^]*?<\/a:p>/gu)?.find((x) => x.includes(words)) ?? "";
      return Number(/marL="(\d+)"/u.exec(p)?.[1] ?? 0);
    };
    expect(starts("Both ways")).toBeGreaterThan(starts("Roll the mat"));
    expect(starts("Dry it flat")).toBe(starts("Roll the mat"));
  });
});

describe("like one the slide shows", () => {
  const title = (text: string) =>
    ({
      kind: "shape",
      name: "Title 1",
      ph: { type: "title", idx: 0 },
      body: { paras: [{ runs: [{ text }] }] },
    }) as const;

  /** Slide 1: a step box and a box joined to it; slide 2: a box of a name over a role. */
  const pugmill = (): Uint8Array =>
    writePptx({
      title: "Pugmill order",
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
        {
          layout: "Title Only",
          pieces: [
            title("Pugmill order"),
            {
              kind: "shape",
              name: "Sieve 2",
              geom: "roundRect",
              box: box(1, 2.3, 1.6, 0.8),
              fill: { rgb: "D9E8F5" },
              line: { rgb: "1F4E79" },
              body: { paras: [{ runs: [{ text: "sieve the marl", size: 12 }] }] },
            },
          ],
        },
        {
          layout: "Title Only",
          pieces: [
            title("Wareboard"),
            {
              kind: "shape",
              name: "Sorter 3",
              geom: "roundRect",
              box: box(1, 2.3, 3, 0.9),
              fill: { rgb: "F2E6D9" },
              line: { rgb: "7A4B1F" },
              body: {
                paras: [
                  { runs: [{ text: "Odalys Brenk", size: 14 }] },
                  { runs: [{ text: "Wareboard banding", size: 11 }] },
                ],
              },
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  async function opened(): Promise<string> {
    const file = written("Pugmill order.pptx", pugmill());
    if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
    return file;
  }

  /** The saved slide's shape that holds `words`: its preset, fill, outline and each paragraph's words and size. */
  function shapeOf(file: string, n: number, words: string): string {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${n}.xml`) : null;
    const xml = read?.ok === true ? read.xml.text : "";
    const sp = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]).find((s) => s.includes(words)) ?? "";
    const prst = /prst="(\w+)"/u.exec(sp)?.[1] ?? "none";
    const spPr = /<p:spPr>.*?<\/p:spPr>/su.exec(sp)?.[0] ?? "";
    const fill = /<a:solidFill><a:srgbClr val="(\w+)"/u.exec(spPr.replace(/<a:ln\b.*?<\/a:ln>/su, ""))?.[1];
    const ln = /<a:ln\b.*?<a:srgbClr val="(\w+)"/su.exec(spPr)?.[1];
    const paras = [...sp.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) => {
      const text = [...p[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join("");
      return `${text} ${/sz="(\d+)"/u.exec(p[0])?.[1] ?? "?"}`;
    });
    return `${prst} fill ${fill ?? "none"} outline ${ln ?? "none"}: ${paras.join(" / ")}`;
  }

  it("copies a box of two paragraphs with each new paragraph in the look of its own", async () => {
    const file = await opened();
    pieceAdded(file, 2, "rounded rectangle · x 5.00 y 2.30 w 3.00 h 0.90\n  Mabyn Tarr\n  Bisque sorter");
    const out = (await ao("save", file)).text;
    expect(out).not.toContain("Not written");
    expect(shapeOf(file, 2, "Mabyn Tarr")).toBe(
      "roundRect fill F2E6D9 outline 7A4B1F: Mabyn Tarr 1400 / Bisque sorter 1100",
    );
    expect(shapeOf(file, 2, "Odalys Brenk")).toBe(
      "roundRect fill F2E6D9 outline 7A4B1F: Odalys Brenk 1400 / Wareboard banding 1100",
    );
    // A third paragraph goes on in the look of the last.
    pieceAdded(file, 2, "rounded rectangle · x 5.00 y 4.30 w 3.00 h 0.90\n  Merrin Tolle\n  Glaze mixer\n  nights");
    expect((await ao("save", file)).exit).toBe(0);
    expect(shapeOf(file, 2, "Merrin Tolle")).toBe(
      "roundRect fill F2E6D9 outline 7A4B1F: Merrin Tolle 1400 / Glaze mixer 1100 / nights 1100",
    );
  });
});

describe("under a copied card", () => {
  const text = (file: string, n: number): string => readFileSync(slidePath(file, n), "utf8");

  /** A deck with two cards on slide 2, and slide 3 with the lines of the first of them and `typed` under them. */
  async function typedUnder(...typed: readonly string[]): Promise<{ file: string; exit: number; text: string }> {
    const { file } = await newDeck(
      '# slide · layout "Title Only"\ntitle: Three jobs\npieces · row\n  - heading: Wash\n    text: Jars washed\n  - heading: Fill\n    text: Jars filled',
      '# slide · layout "Title Only"\ntitle: More jobs',
    );
    const lines = text(file, 2).split("\n");
    const at = lines.findIndex((l) => l.includes("} rounded rectangle"));
    const card = lines.slice(at, lines.findIndex((l, i) => i > at && !l.startsWith("    "))).map((l) => l.slice(2));
    writeFileSync(slidePath(file, 3), text(file, 3).replace(/^notes /mu, () => `${[...card, ...typed].join("\n")}\nnotes `));
    return { file, ...(await ao("save", file)) };
  }

  const BOX = "x 7.00 y 2.77 w 4.00 h 2.10";

  describe("a shape typed under a card copied to its slide in the same save", () => {
    it("is written with more lines than the card holds, each in the look of the card's last", async () => {
      const s = await typedUnder(`rounded rectangle · ${BOX}:`, "  Label", "  Date", "  Shelve", "  Count");
      expect(s.exit, s.text).toBe(0);
      expect(text(s.file, 3).match(/^ {2}\{[a-z0-9]+\} \*{0,2}(?:Label|Date|Shelve|Count)\*{0,2}$/gmu)).toHaveLength(4);
    });
  });
});

describe("with words its form leaves less room", () => {
  /** A chart's save with these lines typed at its slide's end. */
  async function typed(...lines: readonly string[]): Promise<{ readonly file: string; readonly text: string }> {
    const file = await chartOpened([step("card the wool", 0.6, 2)]);
    const path = slidePath(file, 1);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^notes \{/mu, `${lines.join("\n")}\nnotes {`));
    return { file, text: (await ao("save", file)).text };
  }

  it("is sure where the words of a decision and of a start break, and calls no question's diamond empty", async () => {
    const { file, text } = await typed(
      "diamond · x 3.00 y 2.00 w 2.40 h 1.80 · fill accent1 · words FFFFFF · text 16 pt: Do we have the wool?",
      "flow chart terminator · x 6.00 y 2.40 w 2.00 h 1.00 · text 16 pt: Take in the wool",
    );
    expect(text).not.toContain("words fill");
    expect(text).not.toContain("line breaks unsure");
    expect(await lineIn(file, /: Do we have the wool\?$/u)).toMatch(/^diamond · .* · fits/u);
  });
});
