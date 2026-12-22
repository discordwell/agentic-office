// Every fact a line shows can be changed on it, and is written or named.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { ao, edit, openedAsMade, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("each fact of a line", () => {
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

  const title = (text: string): GPiece => ({
    kind: "shape",
    name: "Title 1",
    ph: { type: "title", idx: 0 },
    body: { paras: [{ runs: [{ text }] }] },
  });

  const note = (name: string, y: number, text: string): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(1, y, 7, 0.6),
    body: { paras: [{ runs: [{ text, size: 9 }] }] },
  });

  const rows = [
    ["Loom", "Bolts"],
    ["Warp", "14"],
    ["Treadle", "9"],
  ];

  /** Three slides: two text boxes of 9 pt words, which ao flags; a table of 3 × 2; a title alone. */
  const weaving = (): Uint8Array =>
    writePptx({
      ...{ title: "Weaving", theme: THEME, sectionTitleSize: 40, charts: [], media: [] },
      slides: [
        {
          layout: "Title Only",
          pieces: [title("Looms at work"), note("Note 2", 2, "Two looms run all day"), note("Note 3", 3, "One loom rests")],
        },
        {
          layout: "Title Only",
          pieces: [title("Bolts by loom"), { kind: "table", name: "Table 2", box: box(1, 2, 8, 1.5), rows }],
        },
        { layout: "Title Only", pieces: [title("What is next")] },
      ],
    });

  const opened = async (): Promise<string> => {
    const file = written("weaving.pptx", weaving());
    expect((await openedAsMade(file)).exit).toBe(0);
    return file;
  };

  /** The one line of slide `n` that `find` matches, rewritten, and the save's answer. */
  async function saved(n: number, find: RegExp, to: (line: string) => string) {
    const file = await opened();
    edit(file, n, find, (l) => {
      expect(to(l)).not.toBe(l);
      return to(l);
    });
    const said = await ao("save", file);
    return { ...said, file };
  }

  describe("a fact of a line that no save writes is refused with what to write", () => {
    const refused: readonly (readonly [string, number, RegExp, (l: string) => string, RegExp])[] = [
      [
        "a placeholder's label made another's",
        ...([1, /Looms at work/u, (l: string) => l.replace(" title", " subtitle")] as const),
        /the slide's title, and the layout "[^"]+" has no "subtitle" placeholder, but title/u,
      ],
      [
        "a table's counts without the row they count",
        ...([2, / table 3 × 2/u, (l: string) => l.replace("3 × 2", "4 × 2")] as const),
        /"table 4 × 2" counts its rows and columns.*for another row write a `\| … \| … \|` line/u,
      ],
      [
        "the slide's number",
        ...([1, /^# /u, (l: string) => l.replace("slide 1 ", "slide 3 ")] as const),
        /"slide 3" is the slide's place, which its file's name gives: .*rename this file `slides\/03a\.md`/u,
      ],
      [
        "a word its first line has no form for",
        ...([1, /^# /u, (l: string) => `${l} · colour red`] as const),
        /"colour red" is nothing a slide's first line sets: it takes `layout "…"`/u,
      ],
      [
        "a table's fills on a text box",
        ...([1, /Two looms/u, (l: string) => l.replace(": Two", " · cell fills accent1: Two")] as const),
        /"cell fills accent1" is a table's: write `fill X` on its line/u,
      ],
      [
        "a table's style",
        ...([2, / table 3 × 2/u, (l: string) => l.replace(/table style "[^"]*"/u, 'table style "Plain"')] as const),
        /"table style "Plain"" is shown only: .*`cell fills row 1 accent1`/u,
      ],
      [
        "two sizes on one line",
        ...([1, /Two looms/u, (l: string) => l.replace(": Two", " · text 14 pt · text 20 pt: Two")] as const),
        /two `text … pt` on one line: keep one/u,
      ],
    ];
    it.each(refused)("%s", async (_, n, find, to, why) => {
      const { exit, text, file } = await saved(n, find, to);
      expect(text).not.toMatch(/already holds/u);
      expect(text).toMatch(why);
      expect(exit).toBe(1);
      expect((await ao("close", file, "--discard")).exit).toBe(0);
    });
  });

  it("takes a table's counts typed with the row they count", async () => {
    const file = await opened();
    edit(file, 2, / table 3 × 2/u, (l) => l.replace("3 × 2", "4 × 2"));
    edit(file, 2, /Treadle/u, (l) => `${l}\n  | Heddle | 6 |`);
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/counts its rows/u);
    expect(exit).toBe(0);
    expect(await reread(file, 2)).toMatch(/table 4 × 2[\s\S]*Heddle/u);
  });

  it("says of a fit typed by hand that it is worked out, where the save asks nothing else", async () => {
    const typed = (l: string): string => l.replace(" fits", " fits, 9.00 in free");
    const alone = await saved(1, /Two looms/u, typed);
    expect(alone.text).toMatch(/"fits, 9\.00 in free" is worked out from the file, not set/u);
    expect(alone.exit).toBe(1);
    const beside = await saved(1, /Two looms/u, (l) => typed(l).replace("all day", "all night"));
    expect(beside.text).not.toMatch(/worked out from the file/u);
    expect(beside.exit).toBe(0);
    expect(readFileSync(slidePath(beside.file, 1), "utf8")).toContain("all night");
  });

  /** A new slide's file after the last, on the title's layout, its save's answer and the slide read back. */
  async function added(head: string, title: string) {
    const file = await opened();
    const last = slidePath(file, 3);
    const layout = /layout "[^"]+"/u.exec(readFileSync(last, "utf8"))?.[0] ?? "";
    writeFileSync(join(dirname(last), "03a.md"), `# slide · ${layout}${head}\n${title}: Bolts to dye\n`);
    const said = await ao("save", file);
    return { ...said, slide: await reread(file, 4) };
  }

  describe("a fact of a new line is written with it, or refused by its words", () => {
    it("names a part of a new slide's first line and a fact of its title it does not take, and adds the slide", async () => {
      const { exit, text, slide } = await added(" · colour red", "title · letter spacing 2 pt");
      expect(text).toMatch(/"colour red" is nothing a slide's first line sets/u);
      expect(text).toMatch(/the title placeholder's "letter spacing 2 pt" is no fact a save writes/u);
      expect(exit).toBe(1);
      expect(slide).toContain("Bolts to dye");
    });
  });
});

describe("where the words go", () => {
  /** The first layout whose placeholders are `places`, by theme.md. */
  function layoutWith(file: string, places: string): string {
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const name = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1];
    if (name === undefined) throw new Error(`no layout's placeholders are ${places}`);
    return name;
  }

  /** A new deck with a second slide of these lines on the layout of `places`, saved, and what the save said. */
  async function deckWith(
    places: string,
    ...lines: string[]
  ): Promise<{ readonly file: string; readonly text: string; readonly exit: number }> {
    const file = written("Peat cutting.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const slide = [`# slide · layout "${layoutWith(file, places)}"`, ...lines];
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${slide.join("\n")}\n`);
    return { file, ...(await ao("save", file)) };
  }

  /** Each line of slide 2 read anew, without its anchor, its box and its ⚑ lines. */
  async function linesOf(file: string): Promise<string[]> {
    return (await reread(file, 2))
      .split("\n")
      .filter((l) => l !== "" && !l.trim().startsWith("⚑"))
      .map((l) => l.replace(/\{[a-z0-9]+\} /u, ""));
  }

  const sizeOf = (lines: readonly string[], name: string): string =>
    / · (text [\d.–]+ pt)/u.exec(lines.find((l) => l.startsWith(`${name} ·`)) ?? "")?.[1] ?? "none";

  const LAYOUT = "title, content";

  it("reads a size after a new placeholder's colon as its size, with words after it or bullets under it", async () => {
    const { file, text, exit } = await deckWith(
      LAYOUT,
      "title: text 30 pt: Spades and slanes",
      "content: · text 18 pt",
      "  • Skim the turf",
      "  • Stack the sods",
    );
    const lines = await linesOf(file);
    expect({ exit, title: sizeOf(lines, "title"), content: sizeOf(lines, "content") }).toEqual({
      exit: 0,
      title: "text 30 pt",
      content: "text 18 pt",
    });
    expect(lines).toEqual(expect.arrayContaining(["  Spades and slanes", "  • Skim the turf", "  • Stack the sods"]));
    expect(lines.filter((l) => /^ .*text \d/u.test(l))).toEqual([]);
    expect(text).toContain(
      "Read otherwise than typed:\n- slides/01a.md line 2: `text 30 pt` is read as the text size of title, not as words on the slide",
    );
  });

  it("reads a size alone on a line above a standing body's paragraphs as the body's, once", async () => {
    const { file } = await deckWith(LAYOUT, "title: Spades and slanes", "content:", "  • Skim the turf", "  • Stack the sods");
    edit(file, 2, /\} content · /u, (l) => `${l}\n  text 20 pt`);
    const saved = await ao("save", file);
    const lines = await linesOf(file);
    expect({ exit: saved.exit, size: sizeOf(lines, "content") }).toEqual({ exit: 0, size: "text 20 pt" });
    expect(lines.filter((l) => l.startsWith("  "))).toEqual(["  Spades and slanes", "  • Skim the turf", "  • Stack the sods"]);
    expect(saved.text).toMatch(/line 5: `text 20 pt` is read as the text size of \{[a-z0-9]+\} content, not as words/u);
  });
});

describe("a typeface", () => {
  /** Two slides, a text box of the first in Georgia; the theme's fonts are Calibri Light and Calibri. */
  const deck = (): Uint8Array =>
    smallDeck("Loom notes", [
      { layout: "Title Only", pieces: [titleOf("Warp and weft"), boxOf("Note 2", 2, "Thread it at noon", { size: 18, font: "Georgia" })] },
      { layout: "Title and Content", pieces: [titleOf("Shuttles"), contentOf(["Two of ash"])] },
      { layout: "Title Only", pieces: [titleOf("Dyes"), boxOf("Note 2", 2, "Madder first", { size: 18 })] },
    ]);

  /** The typefaces the runs of the piece with `words` name on slide n of the saved file. */
  function facesOf(file: string, n: number, words: string): (string | undefined)[] {
    const runs = (savedDeck(file).deck.slides[n - 1]?.pieces ?? []).flatMap((p) => p.text?.paragraphs ?? []).filter((x) => x.runs.some((r) => r.kind === "text" && r.text.includes(words))).flatMap((x) => x.runs);
    return runs.map((r) => (r.kind === "math" || r.props.font === undefined ? undefined : JSON.stringify(r.props.font)));
  }

  const lineOf = (text: string, words: string): string => text.split("\n").find((l) => l.includes(words)) ?? "";

  describe("a typeface typed on a line", () => {
    let file = "";
    beforeEach(async () => {
      file = written("Loom.pptx", deck());
      expect((await ao("open", file)).exit).toBe(0);
    });

    it("is a new slide's title's and text's", async () => {
      writeFileSync(
        join(`${file}.ao`, "slides", "02a.md"),
        '# slide · layout "Title and Content"\ntitle · font Georgia: Bobbins\ncontent · font Georgia:\n  Wind them tight\n  Keep them dry\n',
      );
      const saved = await ao("save", file);
      expect(saved.text).not.toContain("not written");
      expect(saved.exit).toBe(0);
      for (const words of ["Bobbins", "Wind them", "Keep them"]) expect(facesOf(file, 3, words)).toEqual([expect.stringContaining("Georgia")]);
    });

    it("is the theme's where the theme has it, and the line then states none", async () => {
      edit(file, 1, /Thread it at noon/u, (l) => l.replace(/ · font Georgia(?: \([^)]*\))?/u, " · font Calibri"));
      const saved = await ao("save", file);
      expect(saved.text).not.toContain("not written");
      expect(saved.text).toMatch(/font set to Calibri, the theme's, so its line states none/u);
      expect(saved.exit).toBe(0);
      expect(facesOf(file, 1, "Thread")).toEqual([expect.stringContaining('"theme":"minor"')]);
      expect(lineOf(await reread(file, 1), "Thread")).not.toContain("font ");
    });
  });
});
