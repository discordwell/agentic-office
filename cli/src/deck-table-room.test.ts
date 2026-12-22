// A table's rows give or take the room its slide has, and where they run past it the widths that keep it inside are
// named first.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { cellLines, newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("a row more over a note", () => {
  interface Box {
    readonly x: number;
    readonly y: number;
    readonly w: number;
    readonly h: number;
  }

  const line = (b: Box): string => `x ${b.x.toFixed(2)} y ${b.y.toFixed(2)} w ${b.w.toFixed(2)} h ${b.h.toFixed(2)}`;

  const TABLE: Box = { x: 0.9, y: 1.8, w: 8, h: 2.4 };

  const NOTE: Box = { x: 0.9, y: 4.4, w: 8, h: 0.5 };

  /** A deck whose slide 2 holds a table of four rows and a note, with `more` lines, saved. */
  async function tally(table: Box, note: Box, more: readonly string[] = []): Promise<string> {
    const file = written("Newts.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const lines = [
      '# slide · layout "Title Only"',
      "title: Newt tally",
      ...more,
      `table · ${line(table)}`,
      "  | Pond | Ditch | Moat |",
      "  | Ospery | 4 | 2 |",
      "  | Tarnwick | 7 | 1 |",
      "  | Wexcombe | 3 | 5 |",
      `text box · ${line(note)}: Counted at dusk`,
    ];
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${lines.join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  /** The box of slide 2's line that `find` matches. */
  function boxOf(file: string, find: RegExp): Box {
    const l = readFileSync(slidePath(file, 2), "utf8").split("\n").find((x) => find.test(x)) ?? "";
    const [x = 0, y = 0, w = 0, h = 0] = / · x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)/u.exec(l)?.slice(1).map(Number) ?? [];
    return { x, y, w, h };
  }

  const table = (file: string): Box => boxOf(file, /\} table /u);

  const note = (file: string): Box => boxOf(file, /Counted at dusk/u);

  const gap = (file: string): number => Math.round((note(file).y - table(file).y - table(file).h) * 100) / 100;

  const edit = (file: string, f: (text: string) => string): void => {
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    expect(f(text)).not.toBe(text);
    writeFileSync(path, f(text));
  };

  const addRow = (text: string): string => text.replace(/^( {2}\| \{\w+\} Tarnwick \|.*\n)/mu, "$1  | Spawn | 1 | 0 |\n");

  async function saved(file: string): Promise<string> {
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    return s.text;
  }

  describe("a row added to a table with a note under it", () => {
    it("moves the note down by what rows as low as their text cannot give, its gap as it was", async () => {
      const file = await tally({ ...TABLE, h: 1.5 }, { ...NOTE, y: 3.5 });
      const [was, stood, at] = [gap(file), table(file), note(file)];
      edit(file, addRow);
      const text = await saved(file);
      expect(table(file).h).toBeGreaterThan(stood.h + 0.1);
      expect(note(file).y).toBeGreaterThan(at.y + 0.1);
      expect(gap(file)).toBeCloseTo(was, 1);
      expect(text).toMatch(/row added: [^\n]*, and what stands under the table 0\.\d\d in further down$/mu);
    });

    it("says what is missing where the note has no room to go down", async () => {
      const file = await tally({ ...TABLE, y: 4.5, h: 1.5 }, { ...NOTE, y: 6.2 });
      const at = note(file);
      edit(file, addRow);
      const text = await saved(file);
      expect(note(file)).toEqual(at);
      expect(text).toMatch(/row added: [^\n]*⚑ its rows' text still needs 0\.\d\d in more than the table had, and what stands under it can go down 0\.\d\d in: fewer rows/u);
    });

    it("keeps the table inside the panel drawn behind it", async () => {
      const file = await tally(TABLE, { ...NOTE, y: 5.4 }, ["rectangle · x 0.70 y 1.60 w 8.40 h 2.80"]);
      edit(file, addRow);
      await saved(file);
      expect(table(file)).toEqual(TABLE);
    });
  });
});

describe("a short new table", () => {
  const DATES = [
    "Date | Step",
    "4 March 2031 | Clear the pond",
    "18 June 2031 | Lay the liner",
    "2 October 2031 | Plant the reeds",
  ];

  const slide = (rows: readonly string[], content = "content:"): string =>
    [
      '# slide · layout "Content and Takeaway"',
      "title: The pond by autumn",
      content,
      ...rows.map((r) => `  | ${r} |`),
      "takeaway: The reeds go in before the first frost",
    ].join("\n");

  interface Drawn {
    /** The table's top and foot, in inches. */
    readonly top: number;
    readonly foot: number;
    readonly rows: readonly number[];
    readonly cols: readonly number[];
    /** The sizes its runs state, in points. */
    readonly sizes: readonly number[];
    /** The takeaway's top, null where the slide leaves it to the layout. */
    readonly takeaway: number | null;
  }

  function drawn(file: string, n: number): Drawn {
    const xml = slideXml(file, n);
    const frame = /<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/u.exec(xml)?.[0] ?? "";
    const all = (re: RegExp, from: string): number[] => [...from.matchAll(re)].map((m) => Number(m[1]));
    const top = all(/<a:off x="\d+" y="(\d+)"/gu, frame)[0] ?? NaN;
    const rows = all(/<a:tr h="(\d+)"/gu, frame);
    const inches = (x: number): number => Math.round((x / 914_400) * 100) / 100;
    const line = /<p:sp>(?:(?!<\/p:sp>)[\s\S])*before the first frost[\s\S]*?<\/p:sp>/u.exec(xml)?.[0] ?? "";
    const at = all(/<a:off x="\d+" y="(\d+)"/gu, line)[0];
    return {
      top: inches(top),
      foot: inches(top + rows.reduce((a, b) => a + b, 0)),
      rows: rows.map(inches),
      cols: all(/<a:gridCol w="(\d+)"/gu, frame).map(inches),
      sizes: [...new Set(all(/ sz="(\d+)"/gu, frame).map((x) => x / 100))],
      takeaway: at === undefined ? null : inches(at),
    };
  }

  describe("a new table of a few rows", () => {
    it("has words at 20 pt in rows of 0.70 in, and the takeaway under it", async () => {
      const { file } = await newDeck(slide(DATES));
      const t = drawn(file, 2);
      expect({
        sizes: t.sizes,
        rows: t.rows.every((h) => h >= 0.65 && h <= 0.75),
        gap: Math.round(((t.takeaway ?? 0) - t.foot) * 100) / 100,
      }).toEqual({ sizes: [20], rows: true, gap: 0.25 });
    });

    it("takes the takeaway along when it gains a row", async () => {
      const { file } = await newDeck(slide(DATES));
      const was = drawn(file, 2);
      edit(file, 2, /Plant the reeds/u, (l) => `${l}\n  | 9 October 2031 | Open the gate |`);
      await ao("save", file);
      const now = drawn(file, 2);
      expect({
        rows: now.rows.length,
        sizes: now.sizes,
        taller: now.foot > was.foot + 0.4,
        gap: Math.round(((now.takeaway ?? 0) - now.foot) * 100) / 100,
      }).toEqual({ rows: 5, sizes: [20], taller: true, gap: 0.25 });
    });
  });
});

describe("a new table in its place", () => {
  /** A slide file of a "Title and Content" slide whose content is a table of `rows` rows under its header. */
  const tableSlide = (title: string, rows: number): string =>
    [
      '# slide · layout "Title and Content"',
      `title: ${title}`,
      "content:",
      "  | Hive | Supers | Swarmed |",
      ...Array.from(
        { length: rows },
        (_, i) => `  | Hive ${i + 1} | ${i + 2} | Smoked and checked before the frost |`,
      ),
      "",
    ].join("\n");

  /** A new deck with one slide of these lines after its cover, saved, and the save's answer. */
  async function deckOf(text: string): Promise<{ readonly file: string; readonly saved: string }> {
    const file = written("Apiary.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), text);
    return { file, saved: (await ao("save", file)).text };
  }

  /** Each row's height in slide n's table, in EMU, as the file holds it. */
  function rowHeights(file: string, n: number): number[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${n}.xml`) : undefined;
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:tr h="(\d+)"/gu)].map((m) => Number(m[1]));
  }

  const TABLE = /^\{[a-z0-9]+\} content · table \d+ × 3 · x [\d.]+ y ([\d.]+) w [\d.]+ h ([\d.]+) · /u;

  /** The foot of slide n's table, in inches, from its line. */
  function footOf(file: string, n: number): number {
    const line = readFileSync(slidePath(file, n), "utf8")
      .split("\n")
      .map((l) => TABLE.exec(l))
      .find((m) => m !== null);
    return Number(line?.[1] ?? NaN) + Number(line?.[2] ?? NaN);
  }

  const flagsOf = (file: string, n: number): string[] =>
    readFileSync(slidePath(file, n), "utf8")
      .split("\n")
      .filter((l) => l.includes("⚑ the table's foot runs"));

  describe("a new table in a deck whose own table's rows are 0.79 in high", () => {
    it("takes those rows where it fits its placeholder at them, else rows as tall as their text", async () => {
      const { file } = await deckOf(tableSlide("Supers by hive", 2));
      await ao("close", file);
      const tall = partsRewritten(
        new Uint8Array(readFileSync(file)),
        (d) => d.slides.filter((s) => s.pieces.some((p) => p.table !== null)).map((s) => s.part),
        (xml) => xml.replace(/<a:tr h="\d+"/gu, '<a:tr h="722376"'),
      );
      writeFileSync(file, tall);
      await ao("open", file);
      writeFileSync(join(`${file}.ao`, "slides/02a.md"), tableSlide("Brood by hive", 6));
      writeFileSync(join(`${file}.ao`, "slides/02b.md"), tableSlide("Wax by hive", 2));
      const saved = await ao("save", file);
      expect({
        head: saved.text.split("\n")[0],
        // Seven rows at 0.79 in pass the placeholder's foot, at y 6.55 in; at their text's height they do not.
        seven: rowHeights(file, 3).map((h) => h < 722_376),
        inside: footOf(file, 3) <= 6.55,
        flagged: flagsOf(file, 3),
        three: rowHeights(file, 4),
      }).toEqual({
        head: "Saved Apiary.pptx: 2 changes written.",
        seven: [true, true, true, true, true, true, true],
        inside: true,
        flagged: [],
        three: [722_376, 722_376, 722_376],
      });
    });
  });

  describe("a new table taller than its placeholder at its text's height", () => {
    it("is flagged with a size and the rows that keep it inside, and the size written clears the fault", async () => {
      const { file } = await deckOf(tableSlide("Supers by hive", 13));
      const flags = flagsOf(file, 2);
      const size = /add `· text (\d+) pt`/u.exec(flags[0] ?? "")?.[1] ?? "";
      edit(file, 2, TABLE, (l) => l.replace(/ · widths /u, ` · text ${size} pt · widths `));
      const sized = await ao("save", file);
      expect({
        flags: flags.map((l) =>
          l.replace(/\{[a-z0-9]+\}/gu, "{A}").replace(/\d+\.\d\d/gu, "N").replace(/\d+/gu, "K"),
        ),
        under: Number(size) < 18 && Number(size) >= 12,
        foot: footOf(file, 2) < 6.555,
        after: flagsOf(file, 2),
        last: sized.text.split("\n").at(-1),
      }).toEqual({
        flags: [
          "  ⚑ the table's foot runs N in past the foot of its place, at y N in: add `· text K pt` to the end of the `{A} content · table K × K ·` line, or move its last K rows to another slide, to keep it inside",
        ],
        under: true,
        foot: true,
        after: [],
        last: "No fault new since ao open is left in the file.",
      });
    });
  });
});

describe("a table past its place", () => {
  const TABLE = /^\{[a-z0-9]+\} content · table \d+ × 2 · /u;

  const SEEN = "Two otters at the weir before the rain, one with a fish as long as its arm, and a third asleep on the bank";

  /** A new deck whose slide 2 holds a table of `rows` rows under its header, its columns then set to `widths`. */
  async function otters(rows: readonly (readonly [string, string])[], widths: string): Promise<{ file: string; flags: string[] }> {
    const file = written("Otters.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const lines = [["At", "What"], ...rows].map(([a, b]) => `  | ${a} | ${b} |`);
    const slide = ['# slide · layout "Title and Content"', "title: Otters", "content:", ...lines, ""];
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide.join("\n"));
    expect((await ao("save", file)).exit).toBe(0);
    return { file, flags: await withWidths(file, widths) };
  }

  /** Sets the table's columns to `widths`, and its text to `size` where one is given, and gives the ⚑ its lines hold then. */
  async function withWidths(file: string, widths: string, size: string | null = null): Promise<string[]> {
    edit(file, 2, TABLE, (l) => `${l.replace(/widths [\d., ]+ in/u, widths)}${size === null ? "" : ` · ${size}`}`);
    expect((await ao("save", file)).exit).toBe(0);
    return linesOf(file).filter((l) => l.includes("⚑"));
  }

  const linesOf = (file: string): string[] => readFileSync(slidePath(file, 2), "utf8").split("\n");

  const FOOT =
    /the table's foot runs [\d.]+ in past the foot of its place, at y [\d.]+ in: set its columns to `(widths [\d., ]+ in)` on the `\{[a-z0-9]+\} content · table \d+ × 2 ·` line(?: and add `· (text \d+ pt)` to its end, or move its last \d+ rows to another slide,)? to keep it inside( at the text size it has)?$/u;

  /** The widths and the size the ⚑ of the table's foot says to write. */
  function told(flags: readonly string[]) {
    const m = flags.map((l) => FOOT.exec(l)).find((x) => x !== null);
    return { widths: m?.[1] ?? "", size: m?.[2] ?? null, alone: m?.[3] !== undefined };
  }

  const hours = (n: number): (readonly [string, string])[] => Array.from({ length: n }, (_, i) => [`${i + 6}:15`, SEEN]);

  it("names the widths alone where they keep the table inside at its text's size", async () => {
    const { file, flags } = await otters(hours(7), "widths 6.00, 5.50 in");
    const { widths, size, alone } = told(flags);
    expect({ size, alone }).toEqual({ size: null, alone: true });
    expect(await withWidths(file, widths)).toEqual([]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("names the widths with the size they still need where they alone do not", async () => {
    const { file, flags } = await otters(hours(13), "widths 6.00, 5.50 in");
    const { widths, size } = told(flags);
    expect(size).toMatch(/^text 1[2-7] pt$/u);
    expect(await withWidths(file, widths, size)).toEqual([]);
  });
});

describe("names and prices on one line", () => {
  const ROWS = [
    "Way | Price | Yearly cost | How it works | Main weakness",
    "A. Straw Collars | $700 | $180 (mostly new straw) | Volunteers tie straw round each stem before the first cold week | It rots in a wet winter, and mice move in by February",
    "B. Stonewarmer | $6,100 | $540 for gas | Pipes under the path keep the bed two degrees over the air | Loud when the pump starts, close to the reading room",
    "C. Winter Loan | $15,900 | $1,250 for heating | The pots spend the winter indoors, two streets away from the garden | Needs a van twice a year, nine people to lift, and a lease we have not seen",
  ];

  describe("a new table with two columns of long text", () => {
    it("keeps the names and the prices on one line and wraps the text alike", async () => {
      const { file } = await newDeck(
        ['# slide · layout "Title and Content"', "title: Three ways to keep the roses", "content:", ...ROWS.map((r) => `  | ${r} |`)].join("\n"),
      );
      const lines = cellLines(file, 2);
      const most = (c: number): number => Math.max(...lines.map((r) => r[c] ?? 0));
      expect({
        names: lines.map((r) => r[0]),
        prices: lines.map((r) => r[1]),
        apart: Math.abs(most(3) - most(4)) <= 1,
      }).toEqual({ names: [1, 1, 1, 1], prices: [1, 1, 1, 1], apart: true });
    });
  });
});
