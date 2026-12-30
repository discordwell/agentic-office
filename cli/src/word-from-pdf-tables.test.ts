// A table drawn on a page of a PDF is the same table in the Word file: its rows and cells, however it is ruled, its look,
// and one table over the pages it stands on; where it cannot be read as one it is written a row a line and that is said.
import { partOf } from "@agentic-office/calls/testing/word";
import { expect, test } from "vitest";
import { rule, words } from "./testing/drawn-pdf.ts";
import { taggedPdf, type OfCell } from "./testing/tagged-pdf.ts";
import { text, wordFile, wordOf, type Made } from "./pdf/testing/made.ts";

type Rows = readonly (readonly string[])[];
interface Drawing {
  /** The columns' sides across the page, the first and the last the table's own. */
  readonly xs: readonly number[];
  readonly top?: number;
  /** Which rules are drawn: across under row `k`, -1 the top one, and down at these places. */
  readonly across?: (k: number) => boolean;
  readonly down?: readonly number[];
  readonly grey?: number;
  /** The rows drawn on a grey band. */
  readonly band?: (k: number) => boolean;
  readonly room?: number;
}
/** A table of 10 pt type, a cell's lines "|" apart and 12 pt under each other, its first row bold. */
function table(rows: Rows, { xs, top = 120, across = () => false, down = [], grey = 0, band = () => false, room = 3 }: Drawing): string[] {
  const high = rows.map((r) => Math.max(...r.map((c) => c.split("|").length)) * 12 + 2 * room);
  const tops = [...high, 0].map((_, k) => top + high.slice(0, k).reduce((a, b) => a + b, 0));
  const [left = 0, right = 0, foot = 0] = [xs[0], xs.at(-1), tops.at(-1)];
  return [
    ...high.flatMap((h, k) => (band(k) ? [`q 0.85 g ${left} ${792 - (tops[k] ?? 0) - h} ${right - left} ${h} re f Q`] : [])),
    ...tops.flatMap((y, k) => (across(k - 1) ? [rule(left, y, right, y, grey)] : [])),
    ...down.map((x) => rule(x, top, x, foot, grey)),
    ...rows.flatMap((r, k) => r.flatMap((c, j) => c.split("|").flatMap((t, i) => (t === "" ? [] : [words((xs[j] ?? 0) + 5, (tops[k] ?? 0) + room + 9 + 12 * i, t, k === 0 ? "B 10" : "F 10")])))),
  ];
}
const [OVER, UNDER] = ["What stands in the yard is counted once a month, in the first week of it.", "The count is kept by the door."];
/** A page with the table between two lines of text. */
const paged = (ops: readonly string[]): string[] => [...text(80, OVER), ...ops, ...text(700, UNDER)];
const said = (rows: Rows): string[] => rows.map((r) => `| ${r.map((c) => c.replaceAll("|", " ")).join(" | ")} |`);
const plain = (m: Made): string[] => m.lines.map((l) => l.replaceAll("**", "").replace(/(?<=\w) {2,}(?=\w)/gu, " "));
const tableOf = (m: Made) => m.blocks.flatMap((b) => (b.k === "table" ? [b] : []));
const all = (): boolean => true;

const JOBS: Rows = [
  ["Job", "Done by", "Tools", "What is left"],
  ["Clear the ditch|by the lane", "Four people,|in the dry", "Two spades", "Boots are lent|by the yard"],
  ["Hang the gate", "The smith", "A long latch,|two hinges", "Paint it once|it is dry"],
  ["Rake the path", "Whoever is late", "", "The far end"],
];
const XS = [80, 210, 325, 425, 520];

test("a table's rows and cells are the page's however it is ruled: a full grid, a frame, lines or bands between its rows, an edge for each cell, or none", async () => {
  const frame = [80, 520];
  const kinds: Readonly<Record<string, Omit<Drawing, "xs">>> = {
    grid: { across: all, down: XS },
    frame: { across: (k) => k === -1 || k === 3, down: frame },
    "a frame with a line under each row and beside the first column": { across: all, down: [...frame, 205] },
    "a line under the head": { across: (k) => k === 0, room: 4 },
    bands: { band: (k) => k % 2 === 1 },
    "a shaded head over thin lines": { across: (k) => k > 0, band: (k) => k === 0 },
  };
  for (const [kind, drawing] of Object.entries(kinds)) expect([kind, ...plain(await wordOf([paged(table(JOBS, { xs: XS, ...drawing }))]))]).toEqual([kind, OVER, ...said(JOBS), UNDER]);
});

test("a cell left empty stays empty, words set apart in a cell of a grid are one cell, a box round one column is one column", async () => {
  const sparse: Rows = [["What was asked", "By"], ["Who had the ladder last and where it was left", ""], ["", "the smith"], ["Ladder", ""]];
  const shed: Rows = [["Tool", "Kept in", "State"], ["Spade", "Left wall", "sound"], ["Oil can", "Shelf", "empty"], ["Ladder", "", ""]];
  // Each cell with four edges of its own, as a browser prints them.
  for (const [rows, xs] of [[sparse, [72, 372, 472]], [shed, [72, 172, 302, 402]]] as const) {
    const edges = rows.flatMap((r, k) => r.flatMap((_, j) => {
      const [x0 = 0, x1 = 0, y0, y1] = [xs[j], xs[j + 1], 120 + 18 * k, 138 + 18 * k];
      return [rule(x0, y0, x1, y0), rule(x0, y1, x1, y1), rule(x0, y0, x0, y1), rule(x1, y0, x1, y1)];
    }));
    expect(plain(await wordOf([paged([...edges, ...table(rows, { xs })])]))).toEqual([OVER, ...said(rows), UNDER]);
  }
  const [asked, notes]: [Rows, Rows] = [[["Tool", "Back", "Sound"], ["Spade", "Yes", "Yes          No"], ["Long rake", "No", "Yes          No"]], [["Read this before you take a tool"], ["Sign the book by the door before you take anything out,|and write the hour beside your name."], ["Say what is broken."]]];
  expect(plain(await wordOf([paged(table(asked, { xs: [72, 200, 320, 460], across: all, down: [72, 200, 320, 460] }))]))).toEqual([OVER, ...said(asked).map((l) => l.replace(/ {2,}/u, " ")), UNDER]);
  expect(plain(await wordOf([paged(table(notes, { xs: [80, 520], across: all, down: [80, 520] }))]))).toEqual([OVER, ...said(notes), UNDER]);
});

test("a word that a narrow cell cuts is whole, and one that may be cut is named", async () => {
  const cut = (rows: Rows, xs: readonly number[]): string[] => rows.flatMap((r, k) => r.flatMap((t, j) => t.split("|").map((part, i, parts) => words(xs[j] ?? 0, 130 + 28 * k + 11.5 * i - (parts.length > 1 ? 5.75 : 0), part, k === 0 ? "B 10" : "F 10"))));
  const slips: Rows = [["Slip", "Hauled", "Launched", "Found"], ["Upper Slip", "03/04/203|1", "05/06/203|1", "Two planks soft by the keel, both marked"], ["Jetty End", "04/04/203|1", "07/06/203|1", "Nothing to report"], ["Lee Slip", "11/05/203|1", "12/08/203|1", "Paint gone at the waterline"]];
  const whole = await wordOf([[...text(80, OVER), ...cut(slips, [72, 126, 176, 226])]]);
  expect([plain(whole).slice(1), whole.said.join("\n")]).toEqual([slips.map((r) => `| ${r.join(" | ").replaceAll("|1", "1")} |`), expect.not.stringContaining("Not sure")]);
  const pumps: Rows = [["Pump", "Versio|n", "Stock", "Weight"], ["Bilge", "1.9", "00412", "3.50"], ["Deck", "1.10", "00413", "12.00"], ["Hand", "2.0", "01977", "1.75"]];
  expect((await wordOf([[...text(80, OVER), ...cut(pumps, [72, 120, 165, 210])]])).said.join("\n")).toMatch(/Not sure of 1 cell of its tables[\s\S]*the table on page 1, row 1: "Versio n"/u);
});

test("a table over the end of a page is one, its head row once and no running head; a last row alone on a page is its last", async () => {
  const [xs, head] = [[72, 192, 312, 432], ["Boards", "Number", "Kept by"]];
  const rows = Array.from({ length: 80 }, (_, k) => [k % 2 === 0 ? "Lower bank" : "Upper bank", String(k + 1), "the miller"]);
  const sheet = (part: Rows, top: number): string[] => table([head, ...part], { xs, top, across: all, down: xs, room: 2 });
  const over = words(76, 46, "The boards by number", "F 11");
  const many = await wordOf([[over, ...sheet(rows.slice(0, 40), 73)], [over, ...sheet(rows.slice(40, 79), 73)], [over, ...sheet(rows.slice(79), 73), ...text(300, UNDER)]]);
  expect([plain(many), tableOf(many)[0]?.header, many.finish.heads[0]?.default.head?.lines.length]).toEqual([[...said([head, ...rows]), UNDER], true, 1]);
  const last = await wordOf([[...text(80, OVER), ...table([["frost", "14"], ...rows.slice(0, 37).map((r) => r.slice(0, 2))], { xs: xs.slice(0, 3), top: 98, across: all, room: 2 })], [...table([["thaw", "9"]], { xs: xs.slice(0, 3), top: 60, across: all, room: 2 }), ...text(120, UNDER)]]);
  expect(plain(last).slice(-2)).toEqual(["| thaw | 9 |", UNDER]);
});

test("a table whose sentence runs across its columns is written a row a line, its cells at tab stops, and that is said with its page", async () => {
  const rows: Rows = [["Day", "Room", "Hours"], ["Monday", "Front room", "9 to 5"], ["Tuesday closed all day for the floor to be laid", "", ""], ["Wednesday", "", "10 to 4"], ["Thursday", "Back room", "9 to 1"]];
  const m = await wordOf([paged(table(rows, { xs: [72, 200, 330, 460], across: all, down: [72, 200, 330, 460] }))]);
  expect([m.lines.slice(1, -1), m.said.join("\n")]).toEqual([["Day ⇥ Room ⇥ Hours", "Monday ⇥ Front room ⇥ 9 to 5", "Tuesday closed all day for the floor to be laid", "Wednesday ⇥  ⇥ 10 to 4", "Thursday ⇥ Back room ⇥ 9 to 1"], expect.stringContaining("The table on page 1 (5 rows) is not a table in the Word file")]);
  expect(m.blocks.flatMap((b) => (b.k === "row" ? [b.stops.map((s) => Math.round(s.at))] : []))).toEqual(Array(5).fill([206, 335]));
});

test("a table that the PDF's tags name has their rows and cells, though its lines stand as close as a cell's own; a row the page's end cuts is one, and its caption stands over it", async () => {
  const xs = [72, 190, 330];
  const cells = (top: number, row: number, line: readonly string[]): OfCell[] => line.flatMap((t, col) => (t === "" ? [] : [{ row, col, ops: t.split("|").map((part, i) => words(xs[col] ?? 0, top + 12 * i, part)) }]));
  const rows: Rows = [["Part", "What was done", "Kept by"], ["Winch drum|and its brake", "Taken down, cleaned|and greased", "Bosun"], ["Fender", "Sewn along the seam", ""], ["Shackles by|the jetty", "Counted", "Bosun and|deckhand"]];
  const tops = [106, 120, 145, 158];
  const pdf = taggedPdf({ rows: 6, cols: 3, head: 1, caption: [words(72, 90, "Work before the launch")] }, [
    [...rows.flatMap((r, k) => cells(tops[k] ?? 0, k, r)), ...cells(740, 4, ["Slipway", "Swept from the top", "Bosun"])],
    [...cells(78, 4, ["", "down to the water", ""]), ...cells(104, 5, ["Tiller", "New screws", ""])],
  ]);
  expect(plain(await wordOf(pdf))).toEqual(["Work before the launch", ...said([...rows, ["Slipway", "Swept from the top down to the water", "Bosun"], ["Tiller", "New screws", ""]])]);
});

const GEAR: Rows = [["Gear", "Count", "Cost"], ["Groundsheet", "2", "31.50"], ["Pegs", "40", "6.00"], ["Mallet", "1", "12.75"]];
/** The list of gear, its counts in the middle of their column and its costs flush right, as wide as Helvetica sets them. */
function gear(top: number, { ruled, size = 10 }: { readonly ruled: 0 | 0.75 | null; readonly size?: number }): string[] {
  const xs = [72, 230, 330, 430];
  const wide = (t: string): number => [...t].reduce((w, c) => w + (({ ".": 278, t: 278, C: 722 } as Record<string, number>)[c] ?? (c === "s" ? 500 : 556)), 0) * (size / 1000);
  const cells = GEAR.flatMap((r, k) => r.map((t, j) => words([76, 280 - wide(t) / 2, 426 - wide(t)][j] ?? 0, top + 13 + 18 * k, t, `F ${size}`)));
  return ruled === null ? cells : [...cells, ...[0, 1, 2, 3, 4].map((k) => rule(72, top + 18 * k, 430, top + 18 * k, ruled)), ...xs.map((x) => rule(x, top, x, top + 72, ruled))];
}

test("a table looks as the page draws it: its rules, the widths of its columns, how high its rows are, each cell's side and fill, and the size of its type", async () => {
  const m = await wordOf([[...text(80, OVER), ...gear(110, { ruled: 0 }), ...text(210, OVER), ...gear(240, { ruled: 0.75 }), ...text(340, OVER), ...gear(370, { ruled: null, size: 8 }), ...text(470, OVER), `q 0.886 0.937 0.855 rg 72 ${792 - 518} 358 18 re f Q`, ...gear(500, { ruled: null }), ...text(700, UNDER)]]);
  const tables = tableOf(m);
  expect(tables.map((t) => [t.lines, t.face?.size, Math.round(t.height ?? 0), t.rows[0]?.[0]?.fill, t.rows[1]?.[0]?.fill])).toEqual([["dark", 10, 18, null, null], ["light", 10, 18, null, null], ["none", 8, 18, null, null], ["none", 10, 18, "E2EFDA", null]]);
  expect(tables.map((t) => t.rows.map((r) => r.map((c) => c.align[0]).join("")))).toEqual(Array(4).fill(Array(4).fill("lcr")));
  expect([tables[0]?.widths.map(Math.round), tables[2]?.widths.reduce((a, b) => a + b, 0)]).toEqual([[158, 100, 100], expect.toSatisfy((w: number) => w > 345 && w < 366)]);
});

test("the finished Word file holds the table so: rows as high as the page's with Word's margins in them, room for each figure on one line, its smaller type in a style of its own, and the room around it", async () => {
  const { bytes } = await wordFile([[...text(80, OVER, OVER, OVER), ...gear(160, { ruled: 0, size: 8 }), ...text(280, OVER), ...text(294, OVER), ...text(700, UNDER)]]);
  const xml = partOf(bytes);
  const [made = ""] = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(xml) ?? [];
  const points = (of: RegExp): number[] => [...made.matchAll(of)].map((x) => Number(x[1]) / 20);
  const margin = (side: string): number => points(new RegExp(`<w:tblCellMar>[\\s\\S]*?<w:${side} w:w="(\\d+)"`, "gu"))[0] ?? 0;
  expect(points(/<w:trHeight w:val="(\d+)" w:hRule="atLeast"\/>/gu).map((h) => Math.round(h + margin("top") + margin("bottom")))).toEqual([18, 18, 18, 18]);
  expect([points(/<w:gridCol w:w="(\d+)"/gu).map(Math.round), /TableGrid/u.test(made), new Set([...made.matchAll(/<w:pStyle w:val="(\w+)"/gu)].map((x) => x[1]))]).toEqual([[158, 100, 100], true, new Set(["TableText"])]);
  const space = (side: string): number[] => [...xml.replace(made, "").matchAll(new RegExp(`<w:spacing [^>]*w:${side}="(\\d+)"`, "gu"))].map((x) => Number(x[1]) / 20);
  expect([Math.max(...space("after")) > 30, Math.max(...space("before")) > 25]).toEqual([true, true]);
});
