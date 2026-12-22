// Each line of a new slide's file goes into the place it names, and one that no place takes is named with what to
// write.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideOf, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("places by their common names", () => {
  /** A new slide of the layout theme.md lists with these places, saved in a new deck: each place's words, and the receipt. */
  async function slideOf(
    places: string,
    ...lines: string[]
  ): Promise<{ readonly shown: string[]; readonly text: string; readonly exit: number }> {
    const file = written("Ferry times.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1] ?? "";
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), [`# slide · layout "${layout}"`, ...lines, ""].join("\n"));
    const saved = await ao("save", file);
    const shown = readFileSync(slidePath(file, 2), "utf8").split("\n").flatMap((l) => {
      const name = /^\{[a-z0-9]+\} (\w+) · /u.exec(l)?.[1];
      if (name !== undefined) return name === "slide" ? [] : [`${name}:`];
      const words = /^ +\{[a-z0-9]+\} (.*)$/u.exec(l)?.[1];
      return words !== undefined ? [words] : /^[A-Za-z]\w*: ./u.test(l) ? [`as typed: ${l}`] : [];
    });
    return { shown, ...saved };
  }

  const readAs = (text: string): string[] =>
    text.split("\n").flatMap((l) => /^- slides\/01a\.md (line \d+: .* (?:is|are) read as `\w+:`)/u.exec(l)?.[1] ?? []);

  const refused = (text: string): string[] =>
    text.split("\n").flatMap((l) => /^- slides\/01a\.md line \d+: not written: (.*?and the new pieces)/u.exec(l)?.[1] ?? []);

  it("puts a line named text: or body: in the layout's one open place for words, and says so", async () => {
    const one = await slideOf("title, content", "title: Ferry times", "text: Three crossings a day");
    expect({ exit: one.exit, shown: one.shown, readAs: readAs(one.text) }).toEqual({
      exit: 0,
      shown: ["title:", "Ferry times", "content:", "• Three crossings a day"],
      readAs: ["line 3: `text:` is read as `content:`"],
    });
    const list = await slideOf("title, content", "Title: Ferry times", "body · text 20 pt:", "- Bikes go free", "- Dogs on a lead");
    expect({ exit: list.exit, shown: list.shown, readAs: readAs(list.text) }).toEqual({
      exit: 0,
      shown: ["title:", "Ferry times", "content:", "• Bikes go free", "• Dogs on a lead"],
      readAs: ["line 3: `body:` is read as `content:`"],
    });
  });

  it("refuses a name no place of the layout answers to, with the places it has, and keeps the line as typed", async () => {
    const two = await slideOf("title, left, right", "title: Ferry times", "text: Three crossings a day");
    expect({ exit: two.exit, shown: two.shown, refused: refused(two.text) }).toEqual({
      exit: 1,
      shown: ["title:", "Ferry times", "left:", "right:", "as typed: text: Three crossings a day"],
      refused: [expect.stringMatching(/^the layout ".*" has no "text" placeholder: a slide of it holds its title, left, right and/u)],
    });
    const other = await slideOf("title, content", "title: Ferry times", "caption: Last boat at dusk", "content: Bikes go free");
    expect({ exit: other.exit, shown: other.shown, refused: refused(other.text) }).toEqual({
      exit: 1,
      shown: ["title:", "Ferry times", "content:", "• Bikes go free", "as typed: caption: Last boat at dusk"],
      refused: [expect.stringMatching(/^the layout ".*" has no "caption" placeholder: a slide of it holds its title, content and/u)],
    });
  });
});

describe("a place the layout has not", () => {
  async function deck(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    return file;
  }

  /** The first layout whose placeholders are `places`, by theme.md. */
  function layoutWith(file: string, places: string): string {
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const name = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1];
    if (name === undefined) throw new Error(`no layout's placeholders are ${places}`);
    return name;
  }

  const titleAlone = (file: string): string => layoutWith(file, "title");

  /** The receipt's line for line 3 of the new slide's file, the slide's lines after the save, and the exit. */
  async function saved(
    file: string,
    lines: (layout: string) => string[],
  ): Promise<Record<string, unknown>> {
    const layout = titleAlone(file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), lines(layout).join("\n"));
    const s = await ao("save", file);
    return {
      exit: s.exit,
      added: s.text.includes(`slide added from layout "${layout}"`),
      refusal: s.text.split("\n").find((l) => l.startsWith("- slides/01a.md line 3: not written: ")),
      slide: readFileSync(slidePath(file, 2), "utf8"),
    };
  }

  /** The refusal names the layout, what a slide of it holds, what to write, and a layout that has a content. */
  const REFUSED = (file: string): RegExp =>
    new RegExp(
      `the layout "${titleAlone(file)}" has no "content" placeholder: a slide of it holds its title and the new pieces you add\\. Write the words as a new \`text box\`.*"${layoutWith(file, "title, content")}"`,
      "u",
    );

  it("refuses a content line with an anchor the deck has not by the layout's name", async () => {
    const file = await deck("Crates.pptx");
    const out = await saved(file, (layout) => [
      `# slide 1a · layout "${layout}"`,
      "{zz7001} title · x 0.92 y 0.40 w 11.50 h 1.45 · fits: Crate counts",
      "{zz7002} content · x 0.92 y 1.90 w 11.50 h 3.00:",
      "  {zz7003} • Counted each morning",
      "",
    ]);
    expect(out).toEqual({
      exit: 1,
      added: true,
      refusal: expect.stringMatching(REFUSED(file)),
      // The refused line stays in the folder with the line under it.
      slide: expect.stringMatching(
        /\{zz7002\} content · [^\n]*\n {2}\{zz7003\} • Counted each morning\n/u,
      ),
    });
    expect(out.refusal).toMatch(
      /^- slides\/01a\.md line 3: not written: \{zz7002\} is no anchor of this deck, and /u,
    );
  });
});

describe("a place with nothing after its name", () => {
  const BOX = "text box · x 6.00 y 2.00 w 5.00 h 1.00: Loaded at the north quay";

  const FOOT = ["sldNum", "ftr", "dt"];

  /** What slide n holds but its number: its placeholders by type, how many are empty, its other pieces and all its words. */
  function held(file: string, n: number): { readonly full: string[]; readonly empty: number; readonly others: string[]; readonly words: string } {
    const pieces = slideOf(file, n).slide.pieces.filter((p) => !FOOT.includes(p.placeholder?.type ?? ""));
    const wordsIn = (p: (typeof pieces)[number]): string =>
      (p.text?.paragraphs ?? []).map((x) => x.runs.map((r) => ("text" in r ? r.text : "")).join("")).join(" / ");
    const own = pieces.filter((p) => p.placeholder !== null);
    const isFull = (p: (typeof pieces)[number]): boolean => p.kind !== "text" && p.kind !== "shape" ? true : wordsIn(p).trim() !== "";
    return {
      full: own.filter(isFull).map((p) => (p.placeholder?.type ?? "").replace("ctrTitle", "title")),
      empty: own.filter((p) => !isFull(p)).length,
      others: pieces.filter((p) => p.placeholder === null).map((p) => p.kind),
      words: pieces.map(wordsIn).filter((w) => w !== "").join(" | "),
    };
  }

  /** The lines that say slides have no title: a ⚑ a slide, or the deck's one. */
  const untitled = (text: string): string[] => text.split("\n").filter((l) => /ha(?:s|ve) no title/u.test(l));

  describe("a new slide", () => {
    it.each([
      ["title over a list", '# slide · layout "Title and Content"\ntitle: \ncontent:\n  • Two locks\n  • Three crews', { full: ["obj"], others: [], words: "Two locks / Three crews" }],
    ])("with an empty %s is made with the rest, and without that placeholder", async (_, slide, now) => {
      const { file, saved } = await newDeck(slide);
      expect(saved).not.toMatch(/ot written/u);
      expect(held(file, 2)).toEqual({ ...now, empty: 0 });
    });

    it("with an empty title keeps its cards, its table and its picture, and can be hidden", async () => {
      const { file, saved } = await newDeck(
        '# slide · layout "Title and Content" · hidden\ntitle:\ncontent: pieces · row\n  - heading: May\n    text: 40 crates\n  - heading: June\n    text: 60 crates',
        '# slide · layout "Title and Content"\ntitle:\ntable\n  | Quay | Depth |\n  | North | 2.1 m |',
      );
      expect(saved).not.toMatch(/ot written/u);
      expect([held(file, 2), held(file, 3)].map((h) => [h.empty, h.full.includes("title")])).toEqual([[0, false], [0, false]]);
      expect(slideOf(file, 2).slide.hidden).toBe(true);
      expect(held(file, 2).others).toEqual(["group"]);
    });
  });

  it.each([
    ["its words deleted", (s: string) => s.replace(/^(\{\w+\} title · [^\n]*)\n {2}\{\w+\} Crews$/mu, "$1:")],
  ])("copies a slide with its title cleared, %s, and all else it changes", async (_, cleared) => {
    const { file } = await newDeck('# slide · layout "Title and Content"\ntitle: Crews\ncontent:\n  • Three crews\n  • Two locks');
    const text = readFileSync(slidePath(file, 2), "utf8");
    const copy = cleared(text).replace("Three crews", "Four crews").replace(/^notes/mu, `${BOX}\nnotes`);
    expect(copy).not.toContain("Crews");
    writeFileSync(join(`${file}.ao`, "slides/02a.md"), copy);
    const { exit, text: saved } = await ao("save", file);
    expect([exit, /ot written/u.test(saved)]).toEqual([0, false]);
    expect(held(file, 2).words).toBe("Crews | Three crews / Two locks");
    expect(held(file, 3)).toEqual({ full: ["obj"], empty: 0, others: ["text"], words: "Four crews / Two locks | Loaded at the north quay" });
    expect(untitled(saved)).toEqual([expect.stringMatching(/^Slide 3 has no title/u)]);
    expect(saved).not.toContain("took out of the file");
  });
});

describe("what is typed is written, or said", () => {
  /** What stands for the cover's layout in a slide's lines. */
  const COVER = "the cover's layout";

  /** A deck with a slide of bold titles, and what a save says of one more slide typed so. */
  async function added(...lines: readonly string[]): Promise<{ file: string; text: string; exit: number }> {
    const { file } = await newDeck('# slide · layout "Title Only"\ntitle: Medlar trees');
    // The layout with a subtitle is the cover's.
    const cover = /layout "[^"]+"/u.exec(readFileSync(slidePath(file, 1), "utf8"))?.[0] ?? "";
    writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `${lines.join("\n").replace(COVER, cover)}\n`);
    return { file, ...(await ao("save", file)) };
  }

  describe("a subtitle typed as pieces", () => {
    it("keeps its name in the folder, so its words can be typed there", async () => {
      const s = await added(`# slide · ${COVER}`, "title: Who came", "subtitle: pieces", "  one", "  two");
      expect(s.text).toContain("a subtitle holds words alone");
      expect(readFileSync(slidePath(s.file, 3), "utf8")).toContain("\nsubtitle: pieces\n");
      // The line set right is written where it stands.
      edit(s.file, 3, /^subtitle: pieces$/u, () => "subtitle: Two rowers");
      const path = slidePath(s.file, 3);
      writeFileSync(path, readFileSync(path, "utf8").replace("\n  one\n  two\n", "\n"));
      const again = await ao("save", s.file);
      expect(again.exit, again.text).toBe(0);
      expect(slideXml(s.file, 3)).toContain("Two rowers");
    });
  });

  describe("a new table's line that names a table style", () => {
    const table = (style: string): readonly string[] => [
      '# slide · layout "Title Only"',
      "title: Who came",
      `table · x 1.00 y 2.00 w 6.00 h 2.00 · ${style}`,
      "  | Name | Oars |",
      "  | Hazel | 4 |",
    ];

    it("is told the style the table has, where it is another", async () => {
      const s = await added(...table('table style "Fancy"'));
      const [shown = "none"] = /table style "[^"]+"/u.exec(readFileSync(slidePath(s.file, 3), "utf8")) ?? [];
      expect(shown).not.toContain("Fancy");
      const said = s.text.split("\n").find((l) => l.includes('table style "Fancy"')) ?? "no word of it";
      expect(said).toContain("slides/02a.md line 3");
      expect(said).toContain(shown);
    });
  });
});

describe("a table where words alone go", () => {
  const ROWS = "  | Leaf mould | Wood chip |\n  | Turned | Raked |";

  /** What a save says of a new second slide with these lines, and the slide as the file holds it. */
  async function added(name: string, layout: string, ...lines: string[]): Promise<{ said: string; held: string }> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const slides = join(`${file}.ao`, "slides");
    writeFileSync(join(slides, "02.md"), [`# slide · layout "${layout}"`, ...lines, ""].join("\n"));
    const s = await ao("save", file);
    expect(s.text).toContain(`slide added from layout "${layout}"`);
    expect(readdirSync(slides)).toHaveLength(2);
    expect(readdirSync(slides)).not.toContain("02.md");
    return { said: s.text, held: await reread(file, 2) };
  }

  it("says how a table under a new slide's title is written", async () => {
    const { said } = await added("Teasel.pptx", "Title and Content", "title: table", ROWS);
    expect(said).toContain("a title holds words: write `table` with no `title:`");
    expect(said).not.toContain("this call takes");
  });
});

describe("cards and a text box", () => {
  const CARDS = "content: pieces · row\n  - stat: 14\n    text: bushels of sloes\n  - stat: 9\n    text: bushels of cobnuts";

  const BOX = "text box · x 0.60 y 6.30 w 8.00 h 0.40: Counted at the gate in October.";

  /** A new deck saved with a slide of `lines`: the save's lines that say one was not written, and the slide's file. */
  async function saved(lines: readonly string[]): Promise<{ refused: string[]; slide: string }> {
    const file = written("Medlars.pptx", new Uint8Array());
    rmSync(file);
    expect(await ao("new", file)).toMatchObject({ exit: 0 });
    const layout = /^- "([^"]+)": title, content · /mu.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), [`# slide · layout "${layout}"`, "title: Two hedges", ...lines, ""].join("\n"));
    const { text } = await ao("save", file);
    return { refused: text.split("\n").filter((l) => l.includes(". Not written: ")), slide: readFileSync(slidePath(file, 2), "utf8") };
  }

  for (const [order, lines] of [
    ["above", [CARDS, BOX]],
    ["below", [BOX, CARDS]],
  ] as const)
    it(`writes the text box with the cards ${order} it`, async () => {
      const { refused, slide } = await saved(lines);
      expect(refused).toEqual([]);
      expect(slide).toMatch(/text box · x 0\.60 y 6\.30 [^\n]*: Counted at the gate in October\.$/mu);
      expect(slide).toContain("bushels of cobnuts");
      expect(slide).not.toContain("empty placeholder");
    });
});

describe("a table's widths and size", () => {
  const ROWS = ["  | Tallies | Grebe | Coot |", "  | Dusk | 4 | 2 |", "  | Rushes | 5 | 3 |"];

  /** A new deck whose slide 2 is a new file of these lines; the save's receipt and the slide's file after it. */
  async function saved(
    name: string,
    lines: readonly string[],
  ): Promise<{ text: string; slide: string }> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${lines.join("\n")}\n`);
    const { text } = await ao("save", file);
    return { text, slide: readFileSync(slidePath(file, 2), "utf8") };
  }

  const head = [
    '# slide · layout "Title and Content"',
    "{qa1bc2} title · x 0.92 y 0.40 w 11.50 h 1.45 · fits: Reedmere tallies",
  ];

  const table = (facts: string): string =>
    `{qa1bc6} content · table 3 × 3 · x 0.92 y 2.00 w 7.00 h 1.80 · ${facts}`;

  it("writes a new slide's placeholder table at the widths and size its line names", async () => {
    const { slide } = await saved("Reedmere tallies.pptx", [
      ...head,
      table("widths 3.00, 2.00, 2.00 in · text 12 pt"),
      ...ROWS,
    ]);
    expect(slide).toMatch(
      /\} content · table 3 × 3 · .* · text 12 pt · widths 3\.00, 2\.00, 2\.00 in\n/u,
    );
  });

  it("keeps a new table's rows under its line when its size is refused", async () => {
    const lines = [
      '# slide · layout "Title Only"',
      "title: Reedmere grebes",
      "table · text 12 tall",
      ...ROWS,
    ];
    const { text, slide } = await saved("Reedmere grebes.pptx", lines);
    expect({
      told: text.includes('"text 12 tall" is no text size'),
      kept: slide.includes(`table · text 12 tall\n${ROWS.join("\n")}\n`),
    }).toEqual({ told: true, kept: true });
  });
});
