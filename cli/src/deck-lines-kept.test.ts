// A line of a slide's file that a save cannot read as what it stands under, or that takes another piece's place,
// loses no words, rows or look.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GColor, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { effectiveRun, type PieceModel, readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath, slideWith } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("changed lines the save cannot read", () => {
  /** A new deck whose slide 2 is made from `lines`. */
  async function deckWith(name: string, lines: readonly string[]): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
    return file;
  }

  it("reads a group's member line written under an anchor the deck lacks as the member it stands for", async () => {
    const file = await deckWith("Moor walks.pptx", [
      '# slide · layout "Title and Content"',
      "title: Three walks",
      "content: pieces · row",
      "- heading: Tor",
      "  text: Up to the tor",
      "- heading: Brook",
      "  text: Along the brook",
      "- heading: Wood",
      "  text: Through the wood",
    ]);
    edit(file, 2, /^ {2}\{[a-z0-9]+\} rounded rectangle · /u, (l) =>
      l.replace(/\{[a-z0-9]+\}/u, "{qq0008}"),
    );
    const saved = await ao("save", file);
    expect(saved.text).not.toContain("Not written");
    expect(saved.text).toMatch(/\{qq0008\} is no anchor of this deck and is left out/u);
    expect(saved.text).toMatch(/this line is read as the one it stands for, \{[a-z0-9]+\}/u);
    const lines = (await reread(file, 2)).split("\n").filter((l) => l.includes("rounded rectangle · "));
    expect(lines).toHaveLength(3);
    expect(lines.join("\n")).not.toContain("qq0008");
  });

  it("names a deleted alt line whose alt text the file keeps", async () => {
    const file = await deckWith("Ferry crossings.pptx", [
      '# slide · layout "Title and Content"',
      "title: Ferry crossings",
      "content:",
      "  | Route | Crossings |",
      "  | Isle | 12 |",
      "  alt: Crossings on each ferry route",
    ]);
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    writeFileSync(path, lines.filter((l) => l.trim() !== "alt: Crossings on each ferry route").join("\n"));
    const saved = await ao("save", file);
    expect({
      said: /alt text: ""\. Not written/u.test(saved.text),
      nothing: /Nothing to write/u.test(saved.text),
      kept: (await reread(file, 2)).includes("alt: Crossings on each ferry route"),
    }).toEqual({ said: true, nothing: false, kept: true });
  });
});

describe("under a piece that takes no such line", () => {
  /** A deck whose slide 2, on the layout of a title and a content, holds `lines` under its title. */
  async function slide(lines: readonly string[]): Promise<string> {
    const file = written("Pintail.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [`# slide · layout "${layout}"`, "title: Sanderling runs", ...lines, ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Slide 2's file with `edit` applied to its lines. */
  function edited(file: string, edit: (lines: string[]) => string[]): void {
    const path = slidePath(file, 2);
    writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
  }

  const at = (ls: readonly string[], re: RegExp): number => ls.findIndex((l) => re.test(l));

  const NUMBER = /^\{[a-z0-9]+\} slide number · /u;

  it("names rows left under the slide number's line and keeps them there", async () => {
    const file = await slide(["content:", "  Plover nests"]);
    const rows = ["  | Shingle | Tally |", "  | Spit | 40 |"];
    edited(file, (ls) => [...ls.slice(0, at(ls, NUMBER) + 1), ...rows, ...ls.slice(at(ls, NUMBER) + 1)]);
    const s = await ao("save", file);
    expect(s.text).toMatch(/^- slides\/\S+ line \d+: not written: .*is no table/mu);
    const now = readFileSync(slidePath(file, 2), "utf8").split("\n");
    expect(now.slice(at(now, NUMBER) + 1, at(now, NUMBER) + 3)).toEqual(rows);
    expect(s.exit).toBe(1);
  });

  it("does not write a new piece's line indented under another piece as its words", async () => {
    const file = await slide(["content:", "  Plover nests"]);
    const box = "  text box · x 0.90 y 5.80 w 11.00 h 0.60: Sanderling at the tideline";
    edited(file, (ls) => {
      const k = at(ls, / Plover nests$/u);
      return [...ls.slice(0, k + 1), box, ...ls.slice(k + 1)];
    });
    const s = await ao("save", file);
    expect(s.text).toMatch(/^- slides\/\S+ line \d+: not written: .*a new piece's line/mu);
    expect(s.text).not.toMatch(/a line added/u);
    const now = readFileSync(slidePath(file, 2), "utf8").split("\n");
    expect(now[at(now, / Plover nests$/u) + 1]).toBe(box);
    expect(s.exit).toBe(1);
  });

  it("keeps a table whose line is deleted while its rows are left under another piece", async () => {
    const file = await slide([
      "content:",
      "  Plover nests",
      "table · x 0.90 y 4.00 w 6.00 h 1.00",
      "  | Shingle | Tally |",
      "  | Spit | 40 |",
    ]);
    edited(file, (ls) => ls.filter((l) => !/^\{[a-z0-9]+\} table /u.test(l)));
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/ table [^\n]* deleted$/mu);
    expect(s.text).toMatch(/is no table/u);
    expect(await reread(file, 2)).toMatch(/^\{[a-z0-9]+\} table [^\n]*\n {2}\| \{[a-z0-9]+\} Shingle \|/mu);
    expect(s.exit).toBe(1);
  });
});

describe("a line that names another kind", () => {
  const HELD = {
    words: ['# slide · layout "Title and Content"', "title: Leek rows", "content:", "  • By the hedge", "  • Hoe in May"],
    table: ['# slide · layout "Title Only"', "title: Leek rows", "table · x 0.60 y 1.85 w 6.00 h 1.60", "  | Bed | Leeks |", "  | Hedge | 41 |", "  | Wall | 36 |"],
    chart: ['# slide · layout "Title Only"', "title: Leek rows", "chart column · x 0.60 y 1.85 w 6.00 h 3.50", "  categories: Hedge · Wall", '  series "Leeks": 41 · 36'],
  };

  const CARDS = ["  - heading: Sow", "    text: Two rows", "  - heading: Weed", "    text: Hoe in June"];

  const ROWS = ["  | Job | When |", "  | Sow | April |"];

  const SERIES = ["  categories: Hedge · Wall", '  series "Beans": 12 · 30'];

  /** A deck whose slide 2 holds the piece. */
  async function plots(held: keyof typeof HELD): Promise<string> {
    const file = written("Plots.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${HELD[held].join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  const read = (file: string): string => readFileSync(slidePath(file, 2), "utf8");

  const FIND = { words: /^\{\w+\} content/u, table: /^\{\w+\} table/u, chart: /^\{\w+\} chart/u };

  /** The piece's block replaced by `head`, given its anchor and its line, and `under`; then a save. */
  async function over(
    file: string,
    held: keyof typeof HELD,
    head: (anchor: string, line: string) => string,
    under: readonly string[],
  ): Promise<{ readonly exit: number; readonly text: string }> {
    const lines = read(file).split("\n");
    const at = lines.findIndex((l) => FIND[held].test(l));
    const end = lines.findIndex((l, i) => i > at && !/^\s+\S/u.test(l));
    const line = lines[at] ?? "";
    writeFileSync(slidePath(file, 2), [...lines.slice(0, at), head(line.slice(0, 8), line), ...under, ...lines.slice(end)].join("\n"));
    return ao("save", file);
  }

  const xml = (file: string): string => deckPart(file, "/ppt/slides/slide2.xml");

  const words = (file: string): string[] => [...xml(file).matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "");

  const text = async (file: string): Promise<string> => (await ao("save", file)).text;

  describe("a standing piece's line that names another kind", () => {
    it.each([
      ["the kind alone", (a: string) => `${a} pieces · row`],
    ])("puts cards in the place of the content, by %s", async (_, head) => {
      const file = await plots("words");
      const s = await over(file, "words", head, CARDS);
      expect(s.exit, s.text).toBe(0);
      expect(words(file)).toEqual(expect.arrayContaining(["Leek rows", "Sow", "Two rows", "Weed", "Hoe in June"]));
      expect(words(file).join(" ")).not.toMatch(/heading|pieces|hedge|May/u);
      expect(s.text).toMatch(/now names another kind of piece: new pieces are written in its place/u);
      expect(await text(file)).toMatch(/^Nothing to save/u);
    });

    it("puts a chart in the box of a table", async () => {
      const file = await plots("table");
      const s = await over(file, "table", (a) => `${a} chart column`, SERIES);
      expect(s.exit, s.text).toBe(0);
      expect(xml(file)).not.toContain("<a:tbl>");
      expect(read(file)).toMatch(/^\{\w+\} chart, clustered column\b.* · x 0\.60 y 1\.85 w 6\.00 h /mu);
      expect(await text(file)).toMatch(/^Nothing to save/u);
    });

    it("puts a table in the box of a chart", async () => {
      const file = await plots("chart");
      const s = await over(file, "chart", (a) => `${a} table`, ROWS);
      expect(s.exit, s.text).toBe(0);
      expect(read(file)).not.toMatch(/ chart/u);
      expect(read(file)).toMatch(/^\{\w+\} table 2 × 2 · x 0\.60 y 1\.85 w 6\.00 /mu);
    });

    it("takes no row off a table whose line names a kind with none of its lines", async () => {
      const file = await plots("table");
      const s = await over(file, "table", (a) => `${a} chart column`, []);
      expect(s.exit, s.text).toBe(1);
      expect(s.text).toMatch(/a save does not make it "chart column"/u);
      expect(words(file)).toEqual(expect.arrayContaining(["Bed", "Leeks", "Hedge", "41", "Wall", "36"]));
    });
  });
});

describe("typed again without its colours", () => {
  const [NAVY, WHITE, INK]: GColor[] = [{ rgb: "14304A" }, { rgb: "FFFFFF" }, { rgb: "1B1F2A" }];

  const THEME = {
    name: "Office",
    colors: {
      ...{ dk1: "1B1F2A", lt1: "FFFFFF", dk2: "14304A", lt2: "E7E6E6", accent1: "1F4E79", accent2: "C55A11" },
      ...{ accent3: "70AD47", accent4: "FFC000", accent5: "5B9BD5", accent6: "A5A5A5" },
      ...{ hlink: "0563C1", folHlink: "954F72" },
    },
    major: "Calibri Light",
    minor: "Calibri",
  };

  interface Look {
    readonly at: readonly [number, number, number, number];
    readonly ink?: GColor | undefined;
    readonly fill?: GColor | undefined;
  }

  const shape = (name: string, geom: string | null, words: string | null, look: Look): GPiece => ({
    kind: "shape",
    name,
    ...(geom === null ? { textBox: true } : { geom }),
    box: box(...look.at),
    ...(look.fill === undefined ? {} : { fill: look.fill }),
    ...(words === null
      ? {}
      : { body: { paras: [{ runs: [{ text: words, ...(look.ink === undefined ? {} : { color: look.ink }) }] }] } }),
  });

  const title = (words: string): GPiece => ({
    kind: "shape",
    name: "Title 1",
    ph: { type: "title", idx: 0 },
    body: { paras: [{ runs: [{ text: words }] }] },
  });

  /** Titles in the usual 14304A on white, and a slide each of a dark map, a panel, and cards beside a group. */
  const lichen = (): Uint8Array =>
    writePptx({
      title: "Lichen",
      theme: THEME,
      sectionTitleSize: 40,
      charts: [],
      media: [],
      slides: [
        ...["Lichen walks", "Lichen tables", "Lichen rules"].map((t) => ({
          layout: "Title Only" as const,
          pieces: [title(t)],
        })),
        {
          layout: "Title Only",
          darkColorMap: true,
          pieces: [
            title("Lamps on the ridge"),
            shape("Note 2", null, "Lit from dusk", { at: [1, 2, 8, 0.6] }),
            shape("Note 3", null, "Green to the left", { at: [1, 3, 8, 0.6], ink: { rgb: "FFC000" } }),
          ],
        },
        {
          layout: "Title Only",
          pieces: [
            title("Field board"),
            shape("Panel 2", "rect", null, { at: [0.8, 1.8, 8.6, 3], fill: NAVY }),
            shape("Note 3", null, "Wet at noon", { at: [1, 2, 8, 0.6], ink: WHITE }),
            shape("Note 4", null, "Dry at six", { at: [1, 3, 8, 0.6], ink: INK, fill: { rgb: "FFC000" } }),
          ],
        },
        {
          layout: "Title Only",
          pieces: [
            title("Drawers"),
            shape("Card 2", "roundRect", "Forty drawers", { at: [1, 2, 3, 1.6], ink: WHITE, fill: NAVY }),
            shape("Card 3", "roundRect", "Nine lenses", { at: [5, 2, 3, 1.6], fill: { rgb: "FFF2CC" } }),
            {
              kind: "group",
              name: "Group 4",
              box: box(1, 4, 8, 1),
              children: [
                shape("Tile 5", "rect", "Two cabinets", { at: [1, 4, 3.8, 1], ink: WHITE, fill: NAVY }),
                shape("Tile 6", null, "One lamp", { at: [5.2, 4, 3.8, 1] }),
              ],
            },
          ],
        },
      ],
    });

  interface Drawn {
    readonly inks: readonly string[];
    readonly fill: PieceModel["fill"];
  }

  /** What each text piece's words are drawn in, and its fill, by its first paragraph's words. */
  function drawn(file: string): Map<string, Drawn> {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const d = opened.ok ? readDeck(opened.doc) : null;
    if (d?.ok !== true) throw new Error("the deck does not read");
    const out = new Map<string, Drawn>();
    for (const s of d.model.slides) {
      const visit = (ps: readonly PieceModel[], path: readonly number[]): void =>
        ps.forEach((p, i) => {
          const at = [...path, i];
          const runs = p.text?.paragraphs[0]?.runs ?? [];
          const inks = runs.map((_, k) => effectiveRun(d.model, s, { piece: at }, 0, k).color.rgb.toUpperCase());
          const words = runs.map((r) => (r.kind === "text" ? r.text : "")).join("");
          if (words !== "") out.set(words, { inks: [...new Set(inks)], fill: p.fill });
          visit(p.children, at);
        });
      visit(s.pieces, []);
    }
    return out;
  }

  const CLAUSE = / · words [^·:]+ on [^·:]+?(?= · |:|$)/u;

  /** A piece's line typed again: what ao shows of its fit and its colours left out. */
  const typed = (line: string): string => line.replace(CLAUSE, "").replace(/ · fits[^·:]*?(?= · |:|$)/u, "");

  const slideOf = (file: string, words: string): number => slideWith(file, new RegExp(words, "u"));

  async function opened(): Promise<string> {
    const file = written("Lichen.pptx", lichen());
    expect((await ao("open", file)).exit).toBe(0);
    expect(readFileSync(join(`${file}.ao`, "deck.md"), "utf8")).toContain(
      "A text piece's words are 14304A on FFFFFF, unless its line names other colours.",
    );
    return file;
  }

  it("a line typed again with other words keeps the piece's own colours and fill, whatever is behind it", async () => {
    const file = await opened();
    const before = drawn(file);
    const all: readonly string[] = [
      "Lit from dusk",
      "Green to the left",
      "Wet at noon",
      "Dry at six",
      "Forty drawers",
      "Nine lenses",
      "Two cabinets",
      "One lamp",
    ];
    for (const w of all) edit(file, slideOf(file, w), new RegExp(w, "u"), (l) => typed(l).replace(w, `${w}, 2027`));
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("Saved Lichen.pptx: 8 changes written.");
    const now = drawn(file);
    for (const w of all) expect([w, now.get(`${w}, 2027`)]).toEqual([w, before.get(w)]);
  });

  it("a line that lost its colours alone takes the piece's own off, its words in a colour that reads there", async () => {
    const file = await opened();
    const before = drawn(file);
    const alone = ["Green to the left", "Wet at noon", "Dry at six", "Forty drawers", "Nine lenses", "Two cabinets"];
    for (const w of alone) edit(file, slideOf(file, w), new RegExp(w, "u"), (l) => l.replace(CLAUSE, ""));
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    const now = drawn(file);
    // The usual 14304A shows on no dark slide or panel: words there take the slide's own light text, or keep theirs.
    expect(now.get("Green to the left")).toEqual({ ...before.get("Green to the left"), inks: ["FFFFFF"] });
    expect(saved.text).toMatch(/words set to FFFFFF \(the usual 14304A would not read there\)$/mu);
    expect(now.get("Wet at noon")).toEqual(before.get("Wet at noon"));
    expect(now.get("Dry at six")).toEqual({ inks: ["FFFFFF"], fill: "none" });
    for (const w of ["Forty drawers", "Nine lenses", "Two cabinets"])
      expect([w, now.get(w)]).toEqual([w, { inks: ["14304A"], fill: "none" }]);
    // Four pieces had a fill to take off; the two others are not said to have had one.
    expect(saved.text.match(/its fill taken off/gu)).toHaveLength(4);
    expect(saved.text).not.toContain("⚑");
  });
});
