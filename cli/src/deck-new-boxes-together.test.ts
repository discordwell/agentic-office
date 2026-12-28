// Several new pieces of one save go where each line says, and are read by the lines typed under them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { pathsOf, readHost } from "@agentic-office/host/state";
import { afterEach, describe, expect, it } from "vitest";
import { openDeckTurn } from "./deck/engine.ts";
import type { DeckTool } from "@agentic-office/deck/turn";
import { aoPorts } from "./ports.ts";
import { ao, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { bandPng, framedSquarePng } from "./testing/png.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("beside words", () => {
  /** A new deck whose second slide has the layout of a title and content, its title written and its content empty. */
  async function titledSlide(): Promise<string> {
    const file = written("Medlars.pptx", new Uint8Array());
    rmSync(file);
    writeFileSync(join(dirname(file), "sloes.png"), framedSquarePng(40, 10, 29));
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      `# slide · layout "${layout}"\ntitle: Damsons by terrace\n`,
    );
    const s = await ao("save", file);
    if (s.exit !== 0) throw new Error(s.text);
    return file;
  }

  /** A new piece of each kind, by the words its line starts with, boxed at x 6.90 y 2.00 over the placeholder's right. */
  const PIECES = {
    table: "table · x 6.90 y 2.00 w 5.80 h 2.00\n  | Sloes | Cobnuts |\n  | 14 | 9 |",
    chart:
      'chart column · x 6.90 y 2.00 w 5.80 h 4.00\n  title: Bushels\n  categories: Sloes · Cobnuts\n  series "Bushels": 14 · 9',
    picture: "picture · x 6.90 y 2.00 w 3.00 h 3.00: sloes.png\n  alt: Sloes on the bough",
    "text box": "text box · x 6.90 y 2.00 w 5.80 h 1.00: Sloes gave 14 bushels.",
  };

  const EMPTY = /^(\{[a-z0-9]+\} content · [^\n]*: )\n {2}⚑ empty placeholder: [^\n]*\n/mu;

  /**
   * Slide 2's file with `bullet` typed into its empty content placeholder, when given, and `lines` written above the
   * placeholder's line or below the slide's pieces, before its notes.
   */
  function typed(file: string, bullet: string | null, lines: string, where: "above" | "below"): void {
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    const words = bullet === null ? text : text.replace(EMPTY, `$1\n  • ${bullet}\n`);
    writeFileSync(
      path,
      where === "above"
        ? words.replace(/^\{[a-z0-9]+\} content · /mu, (m) => `${lines}\n${m}`)
        : words.replace(/^notes \{/mu, (m) => `${lines}\n${m}`),
    );
  }

  /** The save's lines that say a line was not written. */
  const notWritten = (text: string): string[] =>
    text.split("\n").filter((l) => /not written/iu.test(l) && !/^Not written, to fix/u.test(l));

  describe("words typed into an empty content placeholder beside a new piece boxed over it", () => {
    for (const kind of Object.keys(PIECES) as (keyof typeof PIECES)[])
      for (const where of ["below", "above"] as const)
        it(`writes both, the ${kind}'s lines ${where} the placeholder's`, async () => {
          const file = await titledSlide();
          typed(file, "Sleet fell twice", PIECES[kind], where);
          const s = await ao("save", file);
          expect({ exit: s.exit, refused: notWritten(s.text) }).toEqual({ exit: 0, refused: [] });
          const back = await reread(file, 2);
          expect(back).toMatch(/^\{[a-z0-9]+\} content · [^\n]*\n {2}\{[a-z0-9]+\} • Sleet fell twice$/mu);
          expect(back).toMatch(new RegExp(`^\\{[a-z0-9]+\\} ${kind}\\b[^\\n]* · x 6\\.90 y 2\\.00 `, "mu"));
        });
  });
});

describe("over the empty place", () => {
  /** A new deck whose second slide has the layout of a title and content, its title written and its content empty. */
  async function titledSlide(): Promise<string> {
    const file = written("Terraces.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      `# slide · layout "${layout}"\ntitle: Grain by terrace\n`,
    );
    const s = await ao("save", file);
    if (s.exit !== 0) throw new Error(s.text);
    return file;
  }

  /** One call of `tool` on the deck's last slide, given that slide's anchor: "applied", or the refusal's code. */
  async function oneCall(
    file: string,
    tool: DeckTool,
    input: (slide: string) => object,
  ): Promise<string> {
    const p = pathsOf(file);
    const host = readHost(p);
    if (host === null) throw new Error("the deck is not open");
    const ports = aoPorts({ PATH: "" }, [dirname(file)]);
    const t = openDeckTurn(p, host, ports);
    try {
      const read = await t.s.read({}, t.call(), t.render);
      if ("outcome" in read || !("projection" in read)) throw new Error("the deck was not read");
      const { header, slides } = read.projection;
      const out = await t.write(tool, { base: header.draft, ...input(slides.at(-1)?.anchor ?? "") });
      return out.outcome === "applied" ? "applied" : out.reason.code;
    } finally {
      await t.close();
      await ports.close();
    }
  }

  const at = (x: number) => ({ x, y: 2, w: 5.8, h: 3 });

  const rows = (crop: string) => [
    ["Terrace", "Bushels"],
    [crop, "14"],
  ];

  it.each([
    [
      "tables",
      "deck.table",
      (slide: string) => ({
        ops: [
          { add: slide, rows: rows("Fonio"), at: at(0.6) },
          { add: slide, rows: rows("Teff"), at: at(6.9) },
        ],
      }),
      ["table x 0.60 y 2.00 w 5.80", "table x 6.90 y 2.00 w 5.80"],
    ],
  ] as const)(
    "writes %s one call adds in boxes of their own over the slide's empty content placeholder",
    async (_what, tool, input, pieces) => {
      const file = await titledSlide();
      writeFileSync(join(dirname(file), "mark.png"), framedSquarePng(40, 10, 29));
      const outcome = await oneCall(file, tool, input);
      const now = await reread(file, 2);
      const placed = [...now.matchAll(/^\{[a-z0-9]+\} (\w+)\b.* · (x \S+ y \S+ w \S+) h /gmu)]
        .map((m) => `${m[1]} ${m[2]}`)
        .filter((l) => !/^(?:title|slide) /u.test(l));
      expect({ outcome, placed, empty: /empty placeholder/u.test(now) }).toEqual({
        outcome: "applied",
        placed: pieces,
        empty: false,
      });
    },
  );
});

describe("with their lines at any indent", () => {
  const PIECES: readonly (readonly [line: string, own: readonly string[]])[] = [
    ["table · x 0.60 y 2.00 w 5.00 h 1.60", ["| Bed | Moss |", "| East | 12 |", "alt: Moss in each bed"]],
    ["chart column · x 6.20 y 2.00 w 6.00 h 2.00", ["title: Moss by bed", "categories: East · West", 'series "Moss": 12 · 9', "legend: bottom", "alt: East has more moss"]],
    ["picture · x 0.60 y 4.40 w 2.00 h 1.00: fern.png", ["alt: A fern by the wall"]],
    ['drawing "Beds" · x 6.20 y 4.40 w 6.00 h 1.60', ['<rect x="10" y="10" width="90" height="60" fill="accent1"/>', '<circle cx="200" cy="50" r="30" fill="accent2"/>', "alt: Two beds side by side"]],
  ];

  const NOTE = "text box · x 0.60 y 6.10 w 5.00 h 0.50: Count them in spring";

  const ALTS = ["Moss in each bed", "East has more moss", "A fern by the wall", "Two beds side by side"];

  /** The four pieces' lines, their own lines behind `edge` and the last of each, its `alt:`, behind `alt`. */
  const typed = (edge: string, alt: string): string[] =>
    [...PIECES.flatMap(([line, own]) => [line, ...own.slice(0, -1).map((l) => edge + l), `${alt}${own.at(-1) ?? ""}`]), NOTE];

  async function walls(): Promise<string> {
    const file = written("Walls.pptx", smallDeck("Walls", [{ layout: "Title Only", pieces: [titleOf("Walls")] }]));
    writeFileSync(join(dirname(file), "fern.png"), bandPng(80, 40, 0, 40));
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** Lines put on the slide that stands, or on a new one after it; the slide's number. */
  function put(file: string, where: string, lines: readonly string[]): number {
    if (where === "a slide that stands") {
      pieceAdded(file, 1, lines.join("\n"));
      return 1;
    }
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), ['# slide · layout "Title Only"', "title: Beds", ...lines, ""].join("\n"));
    return 2;
  }

  const slideOf = (file: string, n: number): string => deckPart(file, `/ppt/slides/slide${n}.xml`);

  /** Each piece's alternative text, in the slide's order. */
  const altsOf = (xml: string): string[] =>
    [...xml.matchAll(/<p:cNvPr [^>]*descr="([^"]+)"/gu)].map((m) => m[1] ?? "").filter((x) => x !== "");

  const titleIn = (xml: string): string =>
    [...(/<p:sp>(?:(?!<\/p:sp>).)*type="title".*?<\/p:sp>/su.exec(xml)?.[0] ?? "").matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "").join(" / ");

  describe.each(["a new slide", "a slide that stands"])("on %s", (where) => {
    it.each([
      ["at the left edge", "", ""],
    ])("each piece holds its own lines typed %s", async (_, edge, alt) => {
      const file = await walls();
      const n = put(file, where, typed(edge, alt));
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).not.toMatch(/ot written/u);
      expect([...altsOf(slideOf(file, n))].sort()).toEqual([...ALTS].sort());
      expect(titleIn(slideOf(file, n))).toBe(n === 1 ? "Walls" : "Beds");
      expect(deckPart(file, "/ppt/charts/chart1.xml")).toContain("<a:t>Moss by bed</a:t>");
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });

  it("lays a line that is none of its table's back under the table, and the next save writes it nowhere", async () => {
    const file = await walls();
    put(file, "a new slide", ["table · x 0.60 y 2.00 w 5.00 h 1.60", "| Bed | Moss |", "| East | 12 |", "Shade all day", NOTE]);
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/words among the rows of the `table` line above are in no cell/u);
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const [table, stray, note] = [/^\{\w+\} table /u, /^ +Shade all day$/u, /^\{\w+\} text box /u].map((re) => lines.findIndex((l) => re.test(l)));
    expect(stray).toBeGreaterThan(table ?? -1);
    expect(stray).toBeLessThan(note ?? -1);
    const was = slideOf(file, 2);
    const again = await ao("save", file);
    expect(again.exit).toBe(1);
    expect(again.text).toMatch(/words among the rows of \{\w+\} table/u);
    expect(slideOf(file, 2)).toBe(was);
  });

  it("a slide's title typed after a chart that has its own is the slide's", async () => {
    const file = await walls();
    const chart = ["chart column · x 6.20 y 2.00 w 6.00 h 2.00", "title: Moss by bed", "categories: East · West", 'series "Moss": 12 · 9', "alt: East has more moss"];
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), ['# slide · layout "Title Only"', ...chart, "title: Beds", ""].join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(titleIn(slideOf(file, 2))).toBe("Beds");
    expect(deckPart(file, "/ppt/charts/chart1.xml")).toContain("<a:t>Moss by bed</a:t>");
  });
});

describe("a card's key typed twice", () => {
  /** A new slide of one row of pieces with these lines, once saved: each shape's paragraphs, the title's left out. */
  async function row(...items: readonly string[]) {
    const file = written("Trellis plan.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), ['# slide · layout "Title Only"', "title: The beans", "pieces · row", ...items, ""].join("\n"));
    const out = await ao("save", file);
    const xml = out.exit === 0 ? deckPart(file, "/ppt/slides/slide2.xml") : "";
    const shapes = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map(([s]) =>
      [...s.matchAll(/<a:p>.*?<\/a:p>/gsu)].map(([p]) => ({
        words: [...p.matchAll(/<a:t>([^<]*)</gu)].map((t) => t[1]).join(""),
        bold: /<a:rPr[^>]* b="1"/u.test(p),
      })),
    );
    return { ...out, shapes: shapes.map((ps) => ps.filter((p) => p.words !== "")).filter((ps) => ps.length > 0 && ps[0]?.words !== "The beans") };
  }

  it("a second one of the key a piece starts with is the next piece", async () => {
    const { exit, text, shapes } = await row("  - label: May", "    heading: Sow them", "    label: June", "    text: Tie them to the canes", "  - label: July", "    text: Pick them");
    expect(exit, text).toBe(0);
    expect(text).toContain("`label: June` is read as `- label: June`");
    const cards = shapes.map((ps) => ps.map((p) => p.words));
    expect(cards).toContainEqual(["May", "Sow them"]);
    expect(cards).toContainEqual(["June", "Tie them to the canes"]);
    expect(cards).toContainEqual(["July", "Pick them"]);
  });

  it("a second one of another key is a bold line of the piece's text, where it stands", async () => {
    const { exit, text, shapes } = await row("  - heading: Runner beans", "    label: Cost", "    text: Four pounds a packet", "    label: Risk", "    text: A late frost", "  - heading: Broad beans", "    text: Sown in the autumn");
    expect(exit, text).toBe(0);
    expect(text).toContain("`label: Risk` is read as `text: **Risk**`");
    const card = shapes.find((ps) => ps.some((p) => p.words === "Runner beans"));
    expect(card?.map((p) => p.words)).toEqual(["Runner beans", "Cost", "Four pounds a packet", "Risk", "A late frost"]);
    expect(card?.find((p) => p.words === "Risk")?.bold).toBe(true);
    expect(card?.find((p) => p.words === "A late frost")?.bold).toBe(false);
  });
});

describe("a chart's series with no quotes", () => {
  async function rows(layout: string, ...lines: readonly string[]): Promise<string> {
    const file = written("Rows.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${[`# slide · layout "${layout}"`, "title: Leek rows", ...lines].join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  /** `lines` put after the line of slide 2 that holds `words`, and a save. */
  async function after(file: string, words: string, ...lines: readonly string[]): Promise<{ readonly exit: number; readonly text: string }> {
    const text = readFileSync(slidePath(file, 2), "utf8").split("\n");
    writeFileSync(slidePath(file, 2), text.flatMap((l) => (l.includes(words) ? [l, ...lines] : [l])).join("\n"));
    return ao("save", file);
  }

  it("names the line that adds a series typed without its quotes or its word", async () => {
    const file = await rows("Title Only", "chart column · x 0.60 y 1.85 w 6.00 h 3.50", "  categories: Hedge · Wall", '  series "Leeks": 41 · 36');
    for (const typed of ["series Peas: 3 · 4", "Peas: 3 · 4"]) {
      const s = await after(file, 'series "Leeks"', `  ${typed}`);
      expect(s.exit).toBe(1);
      expect(s.text).toContain(`"${typed}" is no line of a chart: a series is written \`series "Peas": 3 · 4\``);
      writeFileSync(slidePath(file, 2), readFileSync(slidePath(file, 2), "utf8").split("\n").filter((l) => l.trim() !== typed).join("\n"));
    }
    expect((await after(file, 'series "Leeks"', '  series "Peas": 3 · 4')).exit).toBe(0);
  });
});

describe("made a shape by its word", () => {
  it.each([
    ["a word on its line", ": Jars washed", ["Jars washed"]],
  ])("says the line of a new shape for a text box with %s", async (_, words, held) => {
    const { file } = await newDeck(
      `# slide · layout "Title Only"\ntitle: Three jobs\ntext box · x 1.00 y 2.00 w 5.00 h 1.00 · text 20 pt${words}`,
    );
    const path = slidePath(file, 2);
    const text = (): string => readFileSync(path, "utf8");
    writeFileSync(path, text().replace(/^(\{[a-z0-9]+\}) text box · /mu, "$1 rounded rectangle · "));
    const save = await ao("save", file);
    expect(save.exit).toBe(1);
    const line = /write a new one's line in its place, with no anchor, `([^`]+)`/u.exec(save.text)?.[1] ?? "";
    expect(line, save.text).toMatch(/^rounded rectangle · x 1\.00 y 2\.00 w 5\.00 h 1\.00 · .*text 20 pt/u);
    const lines = text().split("\n");
    const at = lines.findIndex((l) => l.includes(" rounded rectangle · "));
    lines[at] = line;
    for (let k = at + 1; lines[k]?.startsWith("  {") === true; k++) lines[k] = (lines[k] ?? "").replace(/\{[a-z0-9]+\} /u, "");
    writeFileSync(path, lines.join("\n"));
    const last = await ao("save", file);
    expect(last.exit, last.text).toBe(0);
    expect(text()).not.toContain("text box");
    const now = text().slice(text().indexOf("} rounded rectangle · x 1.00 y 2.00 w 5.00 h 1.00"));
    expect(now).toMatch(/^[^\n]*text 20 pt/u);
    for (const w of held) expect(now).toContain(w);
  });
});
