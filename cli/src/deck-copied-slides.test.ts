// A slide's file copied to a new name is that slide again, looks, arrows and all, with only the words its lines
// change.
import { copyFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, type GRun, writePptx } from "@agentic-office/bench/generator/pptx";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckLineSet, deckOf, footOf, pointSlide, savedDeck } from "./testing/foot.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";
import { boxOf, smallDeck } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("its words", () => {
  /** A text box of several runs. */
  const runsOf = (name: string, y: number, ...runs: readonly GRun[]): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(1, y, 7, 0.6),
    body: { paras: [{ runs }] },
  });

  const TABLE: GPiece = {
    kind: "table",
    name: "Table 8",
    box: box(1, 5, 5, 0.8),
    rows: [
      ["Potter", "Shelf"],
      ["Quern", "4"],
    ],
  };

  const DECK = smallDeck("Kiln rota", [
    {
      layout: "Blank",
      pieces: [
        boxOf("TextBox 1", 0.5, "4"),
        boxOf("TextBox 2", 1.2, "2024 plan"),
        boxOf("TextBox 3", 1.9, "Fire for 14 days"),
        runsOf("TextBox 4", 2.6, { text: "Slip " }, { text: "kiln", italic: true }, { text: " 4 2027" }),
        runsOf("TextBox 5", 3.3, { text: "Read the " }, { text: "glaze notes", link: { url: "https://example.com/glaze" } }),
        boxOf("TextBox 6", 4, "raku pieces"),
        boxOf("TextBox 7", 4.5, "Quern"),
        TABLE,
      ],
      notes: ["Shelf 4 of kiln24."],
    },
  ]);

  const card = (name: string, y: number, text: string, bold: boolean): GPiece => ({
    kind: "shape",
    name,
    geom: "roundRect",
    box: box(1, y, 3, 0.6),
    fill: { rgb: "E7E6E6" },
    body: { paras: [{ runs: [{ text, bold }] }] },
  });

  /** Each run of a slide's XML: whether it is bold, and its words. */
  const runsIn = (xml: string): [boolean, string][] =>
    [...xml.matchAll(/<a:rPr([^>]*)>(?:(?!<\/a:r>).)*<a:t>([^<]*)</gsu)].map((m) => [/ b="1"/u.test(m[1] ?? ""), m[2] ?? ""]);

  /** A slide's file without its anchors and its place in the deck. */
  const linesOf = (text: string): string[] =>
    text
      .replace(/^(#.*? slide )\d+/u, "$1")
      .replace(/\{[a-z0-9]+\} ?/gu, "")
      .split("\n");

  /** Slide 1's file copied to `01a.md` with each pair's first words made its second, once, and saved. */
  async function copiedWith(deck: Uint8Array, ...pairs: readonly (readonly [string, string])[]) {
    const file = written("Kiln rota.pptx", deck);
    expect((await ao("open", file)).exit).toBe(0);
    const text = readFileSync(slidePath(file, 1), "utf8");
    const copy = pairs.reduce((t, [was, is]) => {
      expect(t).toContain(was);
      return t.replace(was, () => is);
    }, text);
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), copy);
    const saved = await ao("save", file);
    const changed = [...saved.text.matchAll(/"([^"]*)" → "([^"]*)"/gu)].map((m) => [m[1], m[2]]);
    return {
      file,
      exit: saved.exit,
      changed,
      asked: linesOf(copy),
      copy: linesOf(readFileSync(slidePath(file, 2), "utf8")),
      original: readFileSync(slidePath(file, 1), "utf8") === text,
    };
  }

  it.each([
    ["two boxes of which one's old words are in the other's", [[": 4\n", ": 14\n"], ["14 days", "4 days"]], null],
    ["words beside a link", [["Read the [", "Skim the ["]], null],
  ] as const)("writes %s on the copy's own line alone", async (_, pairs, receipt) => {
    const { exit, changed, asked, copy, original } = await copiedWith(DECK, ...pairs);
    expect(copy).toEqual(asked);
    expect({ exit, original }).toEqual({ exit: 0, original: true });
    if (receipt !== null) expect(changed).toEqual(receipt);
  });

  it("writes a bold card's new words bold, where the new slide's file shows its bold words without **", async () => {
    const deck = smallDeck("Kiln rota", [
      { layout: "Blank", pieces: [card("Card 1", 1, "Raku kiln", true)] },
      { layout: "Blank", pieces: [] },
    ]);
    const { file, exit, copy } = await copiedWith(deck, ["**Raku kiln**", "**Trug kiln**"]);
    expect({ exit, shown: copy.some((l) => l.endsWith(": Trug kiln")) }).toEqual({ exit: 0, shown: true });
    expect(savedDeck(file).deck.slides.map((s) => runsIn(savedDeck(file).xml(s.part)))).toEqual([
      [[true, "Raku kiln"]],
      [[true, "Trug kiln"]],
      [],
    ]);
  });
});

describe("its looks, footer and number", () => {
  const THEME = {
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
  };

  const title = (text: string): GPiece => ({
    kind: "shape",
    name: "Title 1",
    ph: { type: "title", idx: 0 },
    body: { paras: [{ runs: [{ text }] }] },
  });

  const words = (name: string, x: number, y: number, text: string, look: object = {}): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(x, y, 3, 0.6),
    body: { paras: [{ runs: [{ text, ...look }] }] },
  });

  /** A slide of `pieces` under a title, and one more that holds a box in a face of its own. */
  const deck = (pieces: readonly GPiece[]): Uint8Array =>
    writePptx({
      title: "Kiln rota",
      theme: THEME,
      sectionTitleSize: 40,
      slides: [
        { layout: "Title Only", pieces: [title("Kiln rota"), ...pieces] },
        {
          layout: "Title Only",
          pieces: [title("Glaze rota"), words("TextBox 2", 7, 2, "Ash glaze", { font: "Georgia", bold: true })],
        },
      ],
      charts: [],
      media: [],
    });

  /** Every place, size, colour, face, weight and alignment slide n of the saved file sets, in order. */
  function looksOf(file: string, n: number): string[] {
    const { deck: d, xml } = savedDeck(file);
    const slide = d.slides[n - 1];
    if (slide === undefined) throw new Error(`no slide ${n}`);
    const set = /<a:off [^>]*>|<a:ext c[^>]*>|\b(?:sz|b|algn|typeface)="[^"]*"|Clr val="[^"]*"/gu;
    return [...xml(slide.part).matchAll(set)].map((m) => m[0]);
  }

  /** Slide 1's file copied to `01a.md`, its text by `to`, and saved. */
  async function copiedBy(file: string, to: (text: string) => string = (t) => t): Promise<string> {
    expect((await ao("open", file)).exit).toBe(0);
    const text = readFileSync(slidePath(file, 1), "utf8");
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), to(text));
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    return saved.text;
  }

  it("keeps a card in the deck's own face where the copy gives it longer words beside a box in another", async () => {
    const card: GPiece = {
      kind: "shape",
      name: "Card 3",
      geom: "roundRect",
      box: box(1, 2, 1.6, 1.4),
      fill: { rgb: "E7E6E6" },
      body: { paras: [{ runs: [{ text: "Raku" }] }] },
    };
    const file = written("Kiln rota.pptx", deck([words("TextBox 2", 7, 2, "Tin glaze", { font: "Georgia", bold: true }), card]));
    const longer = "Raku and the long slow cooling that follows it in the sand";
    const said = await copiedBy(file, (t) => t.replace(/: Raku$/mu, `: ${longer}`));
    expect(looksOf(file, 2)).toEqual(looksOf(file, 1));
    expect(said).not.toMatch(/put back|ot written/u);
  });

  it("gives a copied slide the footer deck.md sets in the same save, and its own where the copy writes one", async () => {
    const file = await deckOf("Slip rota.pptx", [pointSlide("Slip rota"), pointSlide("Glaze rota")]);
    deckLineSet(file, "footer", "Pottery bench, spring");
    expect((await ao("save", file)).exit).toBe(0);
    copyFileSync(slidePath(file, 2), join(`${file}.ao`, "slides", "02a.md"));
    writeFileSync(
      join(`${file}.ao`, "slides", "03a.md"),
      readFileSync(slidePath(file, 3), "utf8").replace("Pottery bench, spring", "Glaze bench alone"),
    );
    deckLineSet(file, "footer", "Pottery bench, autumn");
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    expect(footOf(file).map((s) => s.footer)).toEqual([
      footOf(file)[0]?.footer,
      "Pottery bench, autumn",
      "Pottery bench, autumn",
      "Pottery bench, autumn",
      "Glaze bench alone",
    ]);
  });

  it("takes the numbers off a copied slide too, where deck.md takes them off in the save that adds a line to it", async () => {
    const file = await deckOf("Slip rota.pptx", [pointSlide("Slip rota"), pointSlide("Glaze rota")]);
    deckLineSet(file, "slide numbers", "on");
    await ao("save", file);
    const text = readFileSync(slidePath(file, 2), "utf8");
    writeFileSync(join(`${file}.ao`, "slides", "02a.md"), text.replace(/^( {2}.*by dusk)$/mu, "$1\n  • Slip by dawn"));
    deckLineSet(file, "slide numbers", "off");
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    expect(footOf(file).map((s) => s.number)).toEqual([null, null, null, null]);
    expect(readFileSync(slidePath(file, 3), "utf8")).toMatch(/Slip rota by dusk\n {2}\{[a-z0-9]+\} (?:• )?Slip by dawn\n/u);
  });
});

describe("what the answer says of it", () => {
  const BOX = "text box · x 1.00 y 2.00 w 6.00 h 2.00";

  const LATER = "text box · x 1.00 y 6.00 w 6.00 h 0.50: glaze by dusk";

  const BAD = ["pieces · row", "  - colour: Bisque", "  - heading: Raku"];

  /** A deck whose second slide holds a title and one text box, "forty pots". */
  async function deck(): Promise<string> {
    const file = written("Sagger.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides", "01a.md"),
      `# slide · layout "${layout}"\ntitle: Sagger tally\n${BOX}: forty pots\n`,
    );
    expect((await ao("save", file)).exit).toBe(0);
    // Opened afresh, so its lines show the slide as any deck's.
    expect((await ao("close", file)).exit).toBe(0);
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** Slide 2's file written as `name`, its text box's line and those under it replaced by `lines`. */
  function boxReplaced(file: string, name: string, lines: readonly string[]): void {
    const text = readFileSync(slidePath(file, 2), "utf8");
    const now = text.replace(/^\{[a-z0-9]+\} text box .*\n(?: {2}.*\n)*/mu, `${lines.join("\n")}\n`);
    expect(now).not.toBe(text);
    writeFileSync(join(`${file}.ao`, "slides", name), now);
  }

  it("keeps the piece a refused pieces block was to replace on a copy, and says in one place what the copy holds", async () => {
    const file = await deck();
    boxReplaced(file, "02a.md", [...BAD, LATER]);
    const saved = await ao("save", file);
    expect(saved.text).toMatch(
      /^slides\/03-[a-z0-9]+\.md, the copy, holds its slide's pieces as copied above and the change listed next\. It still holds \{[a-z0-9]+\} text box, which a line not written was to replace\.$/mu,
    );
    expect(saved.text).not.toContain("None of them was written");
    const now = await reread(file, 3);
    expect(now).toContain(": forty pots\n");
    expect(now).toContain(": glaze by dusk\n");
    expect(saved.exit).toBe(1);
  });
});

describe("a line it cannot write", () => {
  const NOT_WRITTEN = "the lines added or deleted on it were not written";

  /** A deck whose slide 2 holds a title, three bullets and a note, and the copy of slide 2's file `edit` makes. */
  async function copiedWith(edit: (text: string) => string): Promise<{ file: string; exit: number; text: string }> {
    const file = written("Kilnyard.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const content = /^- "([^"]+)": title, content · [^·]* · one idea/mu.exec(theme)?.[1] ?? "";
    const slides = join(`${file}.ao`, "slides");
    writeFileSync(
      join(slides, "01a.md"),
      [
        `# slide · layout "${content}"`,
        "title: kiln loads",
        "content:",
        "  bisque ware",
        "  glaze ware",
        "  raku pieces",
        "notes:",
        "  name the cone first.",
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    writeFileSync(join(slides, "02a.md"), edit(readFileSync(slidePath(file, 2), "utf8")));
    return { file, ...(await ao("save", file)) };
  }

  const boxAdded = (t: string): string =>
    t.replace("raku pieces", "raku tiles").replace(/^(notes \{)/mu, "text box · x 0.60 y 5.40 w 6.00 h 0.80: saggar stack\n$1");

  it("still names the line a copy adds that its save does not write", async () => {
    const { file, text } = await copiedWith((t) => boxAdded(t).replace("name the cone first.", ""));
    expect(text).toMatch(new RegExp(`^- slides/02a\\.md: the slide was copied .*${NOT_WRITTEN}`, "mu"));
    expect(readFileSync(slidePath(file, 3), "utf8")).not.toContain("saggar stack");
  });
});

describe("shapes with one id", () => {
  const PART = "/ppt/slides/slide2.xml" as PartName;

  const ids = (xml: string): number[] => [...xml.matchAll(/<p:cNvPr id="(\d+)"/gu)].map((m) => Number(m[1]));

  /** A deck whose second slide holds three boxes, the last two with the first one's id. */
  async function thrice(): Promise<string> {
    const box = (x: number, words: string): string => `text box · x ${x}.00 y 2.00 w 3.00 h 1.00: ${words}`;
    const { file } = await newDeck(
      ['# slide · layout "Title Only"', "title: Medlar jars", box(1, "Jars washed"), box(5, "Lids found"), box(9, "Labels cut")].join("\n"),
    );
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, PART) : undefined;
    if (!opened.ok || read?.ok !== true) throw new Error("the slide does not read");
    const [a = 0, b = 0, c = 0] = ids(read.xml.text).slice(-3);
    const text = read.xml.text.replace(`<p:cNvPr id="${b}"`, `<p:cNvPr id="${a}"`).replace(`<p:cNvPr id="${c}"`, `<p:cNvPr id="${a}"`);
    const r = replaceParts(opened.doc, [{ part: PART, text }]);
    if (!r.ok) throw new Error(r.refusal.reason);
    const out = written("Jars.pptx", savePackage(r.doc));
    expect((await ao("open", out)).exit).toBe(0);
    return out;
  }

  it("copies a slide whose shapes share an id, each shape of the copy with an id of its own", async () => {
    const file = await thrice();
    const was = slideXml(file, 2);
    expect(new Set(ids(was)).size).toBe(ids(was).length - 2);
    copyFileSync(slidePath(file, 2), slidePath(file, 2).replace(/02-[^/]*$/u, "03a.md"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    const copy = slideXml(file, 3);
    expect(new Set(ids(copy)).size).toBe(ids(copy).length);
    expect(ids(copy)).toHaveLength(ids(was).length);
    for (const words of ["Jars washed", "Lids found", "Labels cut"]) expect(copy).toContain(words);
    expect(slideXml(file, 2)).toBe(was);
    expect(readFileSync(slidePath(file, 3), "utf8")).toContain("Lids found");
  });
});
