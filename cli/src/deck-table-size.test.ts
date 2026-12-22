// A table is as large as its line says, its text and rows too, never less than its words need, and none of its
// columns breaks a word unsaid.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("back at the deck's size", () => {
  /** The run sizes of slide `n`'s table in the saved file, in hundredths of a point. */
  function sizes(file: string, n: number): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${n}.xml`) : null;
    const xml = read?.ok === true ? read.xml.text : "";
    const table = /<a:tbl>.*?<\/a:tbl>/su.exec(xml)?.[0] ?? "";
    return [...new Set([...table.matchAll(/ sz="(\d+)"/gu)].map((m) => m[1] ?? ""))].sort();
  }

  const table = (layout: string, title: string, rows: readonly string[]): string =>
    [`# slide · layout "${layout}"`, `title: ${title}`, "content: table", ...rows.map((r) => `  ${r}`), ""].join("\n");

  it("puts a table back to its class's size where its size ⚑ and its text fact are deleted together", async () => {
    const file = written("Wicks.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const folder = `${file}.ao`;
    const layout = /^- "([^"]+)": title, content · /mu.exec(readFileSync(join(folder, "theme.md"), "utf8"))?.[1] ?? "";
    writeFileSync(join(folder, "slides/01a.md"), table(layout, "Wicks by depot", ["| Depot | Wicks |", "| Upper | 41 |"]));
    writeFileSync(join(folder, "slides/01b.md"), table(layout, "Barges by month", ["| Month | Barges |", "| Thaw | 6 |"]));
    writeFileSync(join(folder, "slides/01c.md"), table(layout, "Firings by week", ["| Week | Firings |", "| First | 14 |"]));
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 4);
    const set = readFileSync(path, "utf8").replace(/^(\{[a-z0-9]+\} content · table 2 × 2 · [^\n]*?)( · widths)/mu, "$1 · text 16 pt$2");
    expect(set).toContain(" · text 16 pt · widths");
    writeFileSync(path, set);
    expect((await ao("save", file)).exit).toBeLessThanOrEqual(1);
    expect(sizes(file, 4)).toEqual(["1600"]);
    const flagged = readFileSync(path, "utf8");
    expect(flagged).toMatch(/⚑ 16 pt where the deck's other tables are 18 pt \(delete this line to put it back\)$/mu);
    writeFileSync(
      path,
      flagged
        .split("\n")
        .filter((l) => !l.includes("⚑ 16 pt where the deck's other tables"))
        .map((l) => l.replace(" · text 16 pt", ""))
        .join("\n"),
    );
    const s = await ao("save", file);
    expect({ back: s.text.includes("put back to 18 pt"), sizes: sizes(file, 4) }).toEqual({ back: true, sizes: ["1800"] });
  });
});

describe("its height", () => {
  const TABLE = /^\{[a-z0-9]+\} table \d+ × 2 · x [\d.]+ y [\d.]+ w [\d.]+ h ([\d.]+)/u;

  const LONG = "Checked twice a week from the first frost until the last nets are lifted and dried";

  /** A new deck with a slide holding a table of three rows, its line asking `h`, saved; its file and the receipt. */
  async function tableOf(h: string, last = "6"): Promise<{ file: string; exit: number; text: string }> {
    const file = written("Net tally.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const lines = [
      '# slide · layout "Title Only"',
      "title: Nets by evening",
      `table · x 0.90 y 1.90 w 4.00 h ${h} · widths 2.00, 2.00 in`,
      "  | Evening | Nets |",
      "  | Monday | 4 |",
      `  | Thursday | ${last} |`,
    ];
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${lines.join("\n")}\n`);
    return { file, ...(await ao("save", file)) };
  }

  /** The heights of the table's rows on slide 2, and of its frame, in inches, as the file holds them. */
  function heights(file: string): { rows: number[]; frame: number } {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
    const xml = read?.ok === true ? read.xml.text : "";
    const cy = /<p:xfrm>[\s\S]*?<a:ext cx="\d+" cy="(\d+)"/u.exec(xml.slice(xml.indexOf("<p:graphicFrame")))?.[1];
    const inches = (emu: string | undefined): number => Math.round(Number(emu) / 9144) / 100;
    return { rows: [...xml.matchAll(/<a:tr h="(\d+)"/gu)].map((m) => inches(m[1])), frame: inches(cy) };
  }

  const lineH = (file: string): string =>
    readFileSync(slidePath(file, 2), "utf8").split("\n").map((l) => TABLE.exec(l)?.[1]).find((h) => h !== undefined) ?? "";

  /** The h of the table's line written again, saved. */
  async function asked(file: string, h: string): Promise<{ exit: number; text: string }> {
    edit(file, 2, TABLE, (l) => l.replace(/ h [\d.]+/u, ` h ${h}`));
    return ao("save", file);
  }

  it("gives a row whose text needs more than its share that height, and the others the rest", async () => {
    const { file } = await tableOf("3.00", LONG);
    const { rows, frame } = heights(file);
    expect(frame).toBe(3);
    expect(rows[0]).toBe(rows[1]);
    expect(rows[2]).toBeGreaterThan(1);
    expect((rows[0] ?? 0) + (rows[1] ?? 0) + (rows[2] ?? 0)).toBeCloseTo(3, 1);
  });

  it("keeps the rows of a table that stands where a new h is less than their text needs, and names the least", async () => {
    const { file } = await tableOf("2.40");
    const saved = await asked(file, "0.50");
    expect(saved.exit).toBe(1);
    const least = /its rows need h (\d+\.\d\d) for their text, more than h 0\.50/u.exec(saved.text)?.[1] ?? "";
    expect(heights(file).frame).toBe(2.4);
    expect(lineH(file)).toBe("2.40");
    const again = await asked(file, least);
    expect(again.exit).toBe(0);
    expect(lineH(file)).toBe(least);
  });
});

describe("its height beside a new row", () => {
  const TABLE = /^(\{[a-z0-9]+\} table \d+ × 3 · x 0\.92) y ([\d.]+) w 8\.00 h ([\d.]+)/mu;

  /** A new deck with a slide of a four-row table, saved; its file. */
  async function tally(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const lines = [
      '# slide · layout "Title Only"',
      "title: Newt tally",
      "table · x 0.92 y 2.95 w 8.00 h 2.00",
      "  |  | Ditch | Moat |",
      "  | Ospery | 4 | 2 |",
      "  | Tarnwick | 7 | 1 |",
      "  | Wexcombe | 3 | 5 |",
    ];
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${lines.join("\n")}\n`);
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Slide 2's file with a row added under the Tarnwick row and its table line rewritten by `line`. */
  function withRow(file: string, line: (head: string) => string): void {
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8")
      .replace(/^( {2}\| \{[a-z0-9]+\} Tarnwick \|.*\n)/mu, "$1  | Spawn | 1 | 0 |\n")
      .replace(TABLE, (_m, head: string) => line(head));
    writeFileSync(path, text);
  }

  it("writes a table's line whose h is the height its rows take with the row the same save adds", async () => {
    // The height five rows take, from a save that adds the row alone.
    const probe = await tally("Newt probe.pptx");
    const four = TABLE.exec(readFileSync(slidePath(probe, 2), "utf8"));
    withRow(probe, () => four?.[0] ?? "");
    expect((await ao("save", probe)).exit).toBe(0);
    const five = TABLE.exec(readFileSync(slidePath(probe, 2), "utf8"))?.[3] ?? "";
    expect(Number(five)).toBeGreaterThan(Number(four?.[3]));

    const file = await tally("Newt tally.pptx");
    withRow(file, (head) => `${head} y 2.85 w 8.00 h ${five}`);
    const saved = await ao("save", file);
    const line = TABLE.exec(readFileSync(slidePath(file, 2), "utf8"));
    expect({
      exit: saved.exit,
      head: saved.text.split("\n")[0],
      notWritten: /not written/iu.test(saved.text),
      place: [line?.[2], line?.[3]],
    }).toEqual({
      exit: 0,
      head: "Saved Newt tally.pptx: 2 changes written.",
      notWritten: false,
      place: ["2.85", five],
    });
  });
});

describe("its width", () => {
  const TABLE = / content · table 4 × 4 · /u;

  const lineOf = (file: string): string =>
    readFileSync(slidePath(file, 4), "utf8")
      .split("\n")
      .find((l) => TABLE.test(l)) ?? "";

  const notWritten = (text: string): string[] =>
    text.split("\n").filter((l) => /^- slides\/\S+ line \d+: .*not written/iu.test(l));

  it("scales a table's columns to a new w on its line", async () => {
    // The table is 11.50 in wide in four columns of 2.88 in (2.875 drawn).
    const file = written("Bean rows.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    edit(file, 4, TABLE, (l) => l.replace(" w 11.50 ", " w 10.00 "));
    const save = await ao("save", file);
    const line = lineOf(file);
    expect({
      exit: save.exit,
      said: save.text.includes("columns set to 2.50, 2.50, 2.50, 2.50 in"),
      notWritten: notWritten(save.text),
      w: / w 10\.00 /u.test(line),
      widths: line.includes(" · widths 2.50, 2.50, 2.50, 2.50 in"),
    }).toEqual({ exit: 0, said: true, notWritten: [], w: true, widths: true });
  });

  it("names a new w its line's new widths do not make, with the widths that would", async () => {
    const file = written("Bean beds.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const widths = " · widths 3.00, 3.00, 3.00, 1.00 in";
    edit(file, 4, TABLE, (l) =>
      l.replace(" w 11.50 ", " w 8.00 ").replace(/ · widths [\d., ]+ in/u, widths),
    );
    const save = await ao("save", file);
    const refused = notWritten(save.text);
    expect({
      said: save.text.includes("columns set to 3.00, 3.00, 3.00, 1.00 in"),
      refused: refused.length,
      names: refused[0]?.includes("`widths 2.40, 2.40, 2.40, 0.80 in`"),
    }).toEqual({ said: true, refused: 1, names: true });
  });
});

describe("widths of more columns than it has", () => {
  /** One slide: a title and a table of two columns, 4.25 in each. */
  const ferries = (): Uint8Array =>
    writePptx({
      title: "Ferries",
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
              body: { paras: [{ runs: [{ text: "Crossings" }] }] },
            },
            {
              kind: "table",
              name: "Table 2",
              box: box(1, 1.8, 8.5, 1.5),
              rows: [
                ["Route", "Fare"],
                ["Jetty to isle", "£4"],
                ["Isle to point", "£3"],
              ],
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  /** Slide 1 with a third column added to each row and the table line's widths set to `widths`. */
  function withColumn(file: string, widths: string): void {
    const path = slidePath(file, 1);
    const text = readFileSync(path, "utf8")
      .replace(/widths [0-9., ]+ in/u, widths)
      .replace(/(\| \{[a-z0-9]+\} Fare) \|/u, "$1 | Sailings |")
      .replace(/(\| \{[a-z0-9]+\} £4) \|/u, "$1 | 6 |")
      .replace(/(\| \{[a-z0-9]+\} £3) \|/u, "$1 | 4 |");
    writeFileSync(path, text);
  }

  it("refuses widths that match no count of the table's columns, naming the columns its rows give", async () => {
    const file = written("Ferries.pptx", ferries());
    await ao("open", file);
    withColumn(file, "widths 4.00, 4.50 in");
    const saved = await ao("save", file);
    expect(saved.text).toContain('not written: "widths 4.00, 4.50 in" is not 3 widths');
  });
});

describe("a column too narrow for a word", () => {
  /** A new deck whose slide 2 is these lines under its title, saved: the file and the receipt. */
  async function saved(name: string, lines: readonly string[]): Promise<{ file: string; text: string }> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const slide = ['# slide · layout "Title Only"', "title: Flower beds", ...lines, ""];
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), slide.join("\n"));
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    return { file, text: s.text };
  }

  const FIVE = [
    "  | Chrysanthemums | Delphiniums | Snapdragons | Honeysuckle | Rhododendrons |",
    "  | March | April | May | June | July |",
  ];

  const TABLE = / table \d/u;

  const BROKEN = /inside the word/u;

  /** What the ⚑ says to write on the table's line, its facts in order. */
  const asked = (text: string): string[] =>
    [...(/⚑ column [^\n]*? in(?: wide)?: ([^\n]*) on the table's line/u.exec(text)?.[1] ?? "").matchAll(/`([^`]+)`/gu)].map(
      (m) => m[1] ?? "",
    );

  /** The table's line with each fact in place of its own of the kind, or at its end. */
  const withFacts = (line: string, facts: readonly string[]): string =>
    facts.reduce((l, f) => {
      const own = f.startsWith("widths ") ? / · widths [^·]* in\b/u : / · text [\d.]+ pt/u;
      return own.test(l) ? l.replace(own, ` · ${f}`) : `${l} · ${f}`;
    }, line);

  it("names the word a typed width breaks and the widths that keep it whole, which do", async () => {
    const { file, text } = await saved("beds one.pptx", [
      "table · x 1.00 y 3.00 w 5.00 h 1.20 · widths 0.60, 4.40 in",
      "  | Chrysanthemums | Bed |",
      "  | March | Wall |",
    ]);
    expect(text).toMatch(
      /⚑ column 1 breaks "Chrysanthemums" inside the word, which needs a column (\d\.\d\d) in wide: `widths \1, \d\.\d\d in` on the table's line keeps every word whole$/mu,
    );
    expect(text).not.toMatch(/"Chrysanthemums" takes/u);
    const [widths = ""] = asked(text);
    const [a, b] = [...widths.matchAll(/\d\.\d\d/gu)].map((m) => Number(m[0]));
    expect((a ?? 0) + (b ?? 0)).toBeCloseTo(5);
    edit(file, 2, TABLE, (l) => withFacts(l, [widths]));
    const now = await ao("save", file);
    expect(now.text).toContain(`columns set to ${widths.slice("widths ".length)}`);
    expect(now.text).not.toMatch(BROKEN);
  });

  it("sets a new table's text smaller where its words need it to stand side by side, and says so", async () => {
    const { file, text } = await saved("beds three.pptx", ["table · x 1.00 y 3.00 w 7.00 h 1.20", ...FIVE]);
    const pt = /its text at (\d\d) pt, as a larger size breaks a word inside its column/u.exec(text)?.[1];
    expect(Number(pt)).toBeGreaterThanOrEqual(12);
    expect(Number(pt)).toBeLessThan(18);
    expect(text).not.toMatch(BROKEN);
    edit(file, 2, TABLE, (l) => {
      expect(l).toContain(` · text ${pt} pt · `);
      return withFacts(l, ["text 18 pt"]);
    });
    const larger = (await ao("save", file)).text;
    expect(larger).toMatch(/⚑ column 1 breaks "Chrysanthemums" inside the word/u);
  });

  it("names a smaller size with widths where the piece beside the table leaves it no room", async () => {
    const { file, text } = await saved("beds four.pptx", [
      "table · x 1.00 y 3.00 w 7.00 h 1.20 · text 18 pt",
      ...FIVE,
      "text box · x 8.20 y 3.00 w 2.50 h 1.20: Along the wall",
    ]);
    const facts = asked(text);
    expect(facts).toEqual([expect.stringMatching(/^text \d\d pt$/u), expect.stringMatching(/^widths /u)]);
    edit(file, 2, TABLE, (l) => withFacts(l, facts));
    const now = await ao("save", file);
    expect(now.exit).toBe(0);
    expect(now.text).not.toMatch(BROKEN);
  });
});
