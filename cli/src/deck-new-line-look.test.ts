// A new line or box takes what the words beside it agree on, and nothing that one of them has alone.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { chartOpened, step } from "./testing/flow-chart.ts";
import { contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("lines all set the same", () => {
  const AFTER = '<a:spcAft><a:spcPts val="900"/></a:spcAft>';

  const SET = `<a:pPr algn="ctr"><a:lnSpc><a:spcPct val="130000"/></a:lnSpc>${AFTER}</a:pPr>`;

  /** The a:pPr of a line added after the two of a content whose own are `first` and `second`; "" for none. */
  async function added(first: string, second: string): Promise<string> {
    const plain = smallDeck("Kite notes", [
      { layout: "Title and Content", pieces: [titleOf("Spools"), contentOf(["Tails go on last", "Two spools tangle"])] },
    ]);
    const set = partsRewritten(
      plain,
      (d) => d.slides.map((s) => s.part),
      (xml) =>
        [["Tails", first], ["Two spools", second]].reduce(
          (x, [words, pPr]) => x.replace(new RegExp(`<a:p>(<a:r>(?:(?!</a:p>)[^])*${words})`, "u"), `<a:p>${pPr}$1`),
          xml,
        ),
    );
    const file = written("kite notes.pptx", set);
    expect((await ao("open", file)).exit).toBe(0);
    edit(file, 1, /Two spools/u, (l) => `${l}\n  • Wind in by eight`);
    expect((await ao("save", file)).exit).toBe(0);
    const line = deckPart(file, "/ppt/slides/slide1.xml").match(/<a:p>(?:(?!<\/a:p>)[^])*Wind in by eight/u)?.[0] ?? "none";
    return /<a:pPr[^]*<\/a:pPr>|<a:pPr[^>]*\/>/u.exec(line)?.[0] ?? "";
  }

  it("a line added to a body whose lines are all set so is set so", async () => {
    expect(await added(SET, SET)).toBe(SET);
  });

  it("a line takes only what the lines beside it agree on", async () => {
    expect(await added(SET, `<a:pPr>${AFTER}</a:pPr>`)).toBe(`<a:pPr>${AFTER}</a:pPr>`);
    expect(await added(SET, "")).toBe("");
  });
});

describe("a number set bold before the words", () => {
  type Runs = readonly { readonly text: string; readonly size: number; readonly bold?: boolean }[];

  const box = (runs: Runs): GPiece => {
    const plain = step(runs.map((r) => r.text).join(""), 1, 2);
    return plain.kind === "shape" ? { ...plain, body: { paras: [{ runs: [...runs] }] } } : plain;
  };

  async function lineOfNew(runs: Runs, words: string): Promise<{ line: string; runs: string }> {
    const file = await chartOpened([box(runs)]);
    pieceAdded(file, 1, `rounded rectangle · x 5.00 y 2.00 w 1.60 h 0.80: ${words}`);
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/not written/iu);
    expect(exit).toBe(0);
    const line = (await reread(file, 1)).split("\n").find((l) => l.includes(" x 5.00 ")) ?? "";
    const sp = deckPart(file, "/ppt/slides/slide1.xml").split("<p:sp>").at(-1) ?? "";
    return { line: line.slice(line.lastIndexOf(": ") + 2), runs: /<a:rPr\b[^>]*>/u.exec(sp)?.[0] ?? "" };
  }

  it("takes no bold from a number set apart before the copied words", async () => {
    const made = await lineOfNew([{ text: "1 ", size: 16, bold: true }, { text: "Card the wool", size: 12 }], "Stop at noon");
    expect(made.line).toBe("Stop at noon");
    expect(made.runs).toContain('sz="1200"');
    expect(made.runs).not.toContain('b="1"');
  });
});

describe("a text box beside a group's", () => {
  const label = (name: string, y: number, text: string): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(0.9, y, 0.7, 0.36),
    body: { paras: [{ runs: [{ text, size: 12 }] }] },
  });

  const rule = (name: string, y: number): GPiece => ({
    kind: "shape",
    name,
    geom: "rect",
    box: box(1.7, y, 9, 0.02),
    fill: { rgb: "BBBBBB" },
  });

  /** One slide: a group of two rules and their two scale labels, "0" at the foot and "40" above it. */
  const scale = (): Uint8Array =>
    writePptx({
      title: "Skerrow tally",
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
              body: { paras: [{ runs: [{ text: "Skerrow tally" }] }] },
            },
            {
              kind: "group",
              name: "Scale",
              box: box(0.9, 2.5, 9.8, 2.36),
              children: [
                rule("Rule 0", 4.68),
                rule("Rule 40", 3.68),
                label("Label 0", 4.5, "0"),
                label("Label 40", 3.5, "40"),
              ],
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  /** The words of the saved slide's group, in the file. */
  const inGroup = (file: string): string[] => {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide1.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    const group = /<p:grpSp>[\s\S]*<\/p:grpSp>/u.exec(xml)?.[0] ?? "";
    return [...group.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "");
  };

  it("writes a new text box line under a group's text box member as a copy of it at that box", async () => {
    const file = written("Skerrow.pptx", scale());
    await ao("open", file);
    edit(file, 1, /text box · x 0\.90 y 3\.50 .*: 40$/u, (l) =>
      `${l}\n  text box · x 0.90 y 2.50 w 0.70 h 0.36: 80`,
    );
    const saved = await ao("save", file);
    const now = await reread(file, 1);
    expect({
      exit: saved.exit,
      refused: saved.text.includes("not written"),
      copy: /takes a copy of \{[a-z0-9]+\} at x 0\.90 y 2\.50 w 0\.70 h 0\.36: "80"/u.test(saved.text),
      line: /^ {2}\{[a-z0-9]+\} text box · x 0\.90 y 2\.50 w 0\.70 h 0\.36\b.*: 80$/mu.test(now),
      words: inGroup(file).sort(),
    }).toEqual({ exit: 0, refused: false, copy: true, line: true, words: ["0", "40", "80"] });
  });
});

describe("a shape no other of its slide shows", () => {
  const title = (text: string) =>
    ({
      kind: "shape",
      name: "Title 1",
      ph: { type: "title", idx: 0 },
      body: { paras: [{ runs: [{ text }] }] },
    }) as const;

  /** Slide 1: two rounded boxes of words joined by a connector; slide 2: a title alone. */
  const steps = (): Uint8Array =>
    writePptx({
      title: "Saggar steps",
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
            title("Saggar steps"),
            {
              kind: "shape",
              name: "Dipper 2",
              geom: "roundRect",
              box: box(1, 2.3, 1.6, 0.8),
              body: { paras: [{ runs: [{ text: "pack the saggar", size: 12 }] }] },
            },
            {
              kind: "shape",
              name: "Wad 3",
              geom: "roundRect",
              box: box(4, 2.3, 1.6, 0.8),
              body: { paras: [{ runs: [{ text: "seal the lid", size: 12 }] }] },
            },
            {
              kind: "connector",
              name: "Arrow 4",
              box: box(2.6, 2.7, 1.4, 0),
              from: "Dipper 2",
              to: "Wad 3",
            },
          ],
        },
        { layout: "Title Only", pieces: [title("Saggar notes")] },
      ],
      charts: [],
      media: [],
    });

  async function opened(): Promise<string> {
    const file = written("Saggar steps.pptx", steps());
    if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
    return file;
  }

  it("makes a new rounded rectangle on a slide that shows none, in the look the deck's own have", async () => {
    const file = await opened();
    const path = slidePath(file, 2);
    const shape = "rounded rectangle · x 1.00 y 2.30 w 1.60 h 0.80: stack the bats";
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${shape}\n`);
    const looks = (text: string): string[] =>
      text.split("\n").flatMap((l) => (/\} rounded rectangle · /u.test(l) ? [l.replace(/^.* h \S+ · |: .*$/gu, "")] : []));
    const own = looks(readFileSync(slidePath(file, 1), "utf8"))[0] ?? "";
    expect(own).toContain("text 12 pt");
    const out = await ao("save", file);
    expect({ exit: out.exit, added: out.text.includes('a rounded rectangle added: "stack the bats"') }).toEqual({ exit: 0, added: true });
    expect(looks(readFileSync(path, "utf8"))[0]).toContain("text 12 pt");
    // On a new slide's file too.
    writeFileSync(join(`${file}.ao`, "slides", "03.md"), `# slide · layout "Title Only"\ntitle: Saggar order\n${shape}\n`);
    const made = await ao("save", file);
    expect({ exit: made.exit, added: made.text.includes('a rounded rectangle added: "stack the bats"') }).toEqual({ exit: 0, added: true });
  });
});
