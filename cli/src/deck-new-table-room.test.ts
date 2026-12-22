// A new table with no size typed uses the slide it stands on: a short one's words are at 20 pt and its rows up to
// 0.70 in high, the line to remember stands a quarter of an inch under it and goes along when it gains a row, and a
// date stands near what happens on it. A long table, and one with a size typed, keep the size and the rows they had.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const DATES = [
  "Date | Step",
  "4 March 2031 | Clear the pond",
  "18 June 2031 | Lay the liner",
  "2 October 2031 | Plant the reeds",
];

const LONG = ["Date | Step", ...Array.from({ length: 8 }, (_, i) => `${i + 2} May 2031 | Weed bed ${i + 1}`)];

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

const flagsOf = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8").split("\n").filter((l) => l.includes("⚑"));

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

  it("sets the second column near the first where both are short", async () => {
    const { file } = await newDeck(slide(DATES));
    const [first = 0, second = 0] = drawn(file, 2).cols;
    expect(first / (first + second)).toBeLessThan(0.35);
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

describe("a new table of three short columns", () => {
  it.each([
    ["figures", ["Bed | Wet | Dry", "Iris bank | 41 | 38", "Sedge | 90 | 95"]],
    ["words", ["Bed | Soil | Light", "Iris bank | wet | shade", "Sedge | peat | sun"]],
  ])("has no column flagged as wide for its %s", async (_, rows) => {
    const { file } = await newDeck(slide(rows));
    const { cols } = drawn(file, 2);
    expect({ flags: flagsOf(file, 2), n: cols.length }).toEqual({ flags: [], n: 3 });
  });
});

describe("a new table that states or needs its size", () => {
  it("keeps the usual words with nine rows, the takeaway a quarter of an inch under them", async () => {
    const { file } = await newDeck(slide(LONG));
    const t = drawn(file, 2);
    expect({ sizes: t.sizes, takeaway: t.takeaway, inside: t.foot <= 5.5 }).toEqual({
      sizes: [],
      takeaway: 5.5,
      inside: true,
    });
  });

  it("keeps a size typed on its line, its rows at their text's height", async () => {
    const { file } = await newDeck(slide(DATES, "content: table · text 14 pt"));
    const t = drawn(file, 2);
    expect({ sizes: t.sizes, low: t.rows.every((h) => h < 0.45) }).toEqual({ sizes: [14], low: true });
  });
});

describe("a deck of short tables and a long one", () => {
  it("gives each its own size and place, and flags neither as departing from the others", async () => {
    const { file } = await newDeck(slide(DATES), slide(DATES), slide(DATES), slide(LONG));
    const tables = [2, 3, 4, 5].map((n) => drawn(file, n));
    const flags = [2, 3, 4, 5].flatMap((n) => flagsOf(file, n));
    expect({ sizes: tables.map((t) => t.sizes), flags }).toEqual({ sizes: [[20], [20], [20], []], flags: [] });
  });
});
