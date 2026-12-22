// ao new <file.docx> --from <file.pdf>: a table with a frame round it, or with a rule beside its first column alone,
// keeps the columns its words stand in, each cell its own words, wrapped or not; a box round one column of words stays
// one column, and a full grid the columns its rules part. Drawn by hand, as Word's lighter table styles draw theirs.
import { readFileSync } from "node:fs";
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterAll(removeCopies);
const MS = 120_000;

/** A row's cells, each its lines as the page wraps them. */
type Cells = readonly (readonly string[])[];

const LEFT = 80;
const RIGHT = 520;
/** Where the words of the table's columns start. */
const AT = [85, 215, 330, 430];

const COUNTS: readonly Cells[] = [
  [["Stretch"], ["Boards"], ["Nails"], ["State"]],
  [["Lock to bridge"], ["22"], ["410"], ["sound"]],
  [["Bridge to ferry"], ["9"], ["126"], ["worn at one end"]],
  [["Ferry to mill"], ["31"], ["380"], ["new"]],
];
const JOBS: readonly Cells[] = [
  [["Job"], ["Done by"], ["Tools"], ["What is left"]],
  [["Clear the ditch", "by the lane"], ["Four people,", "in the dry"], ["Two spades"], ["Boots are lent", "by the yard"]],
  [["Hang the gate"], ["The smith"], ["A long latch,", "two hinges"], ["Paint it once", "it is dry"]],
];

interface Lines {
  /** Whether a rule is drawn under row `k`, but the last, whose foot is the frame's. */
  readonly under?: (k: number) => boolean;
  /** Where rules are drawn down the table, between its columns. */
  readonly down?: readonly number[];
  /** A grey band under row `k`. */
  readonly band?: (k: number) => boolean;
}

/** A framed table from 120 pt down: lines of 10 pt type 12 pt apart, 3 pt over and under each row's. */
function framed(rows: readonly Cells[], { under = () => false, down = [], band = () => false }: Lines = {}): string[] {
  const heights = rows.map((r) => Math.max(...r.map((c) => c.length)) * 12 + 6);
  const tops = heights.map((_, k) => 120 + heights.slice(0, k).reduce((a, b) => a + b, 0));
  const foot = (tops.at(-1) ?? 0) + (heights.at(-1) ?? 0);
  const across = [120, foot, ...tops.filter((_, k) => k > 0 && under(k - 1))];
  return [
    ...rows.flatMap((_, k) =>
      band(k) ? [`q 0.85 g ${LEFT} ${792 - (tops[k] ?? 0) - (heights[k] ?? 0)} ${RIGHT - LEFT} ${heights[k]} re f Q`] : [],
    ),
    ...across.map((y) => rule(LEFT, y, RIGHT, y)),
    ...[LEFT, RIGHT, ...down].map((x) => rule(x, 120, x, foot)),
    ...rows.flatMap((r, k) =>
      r.flatMap((c, j) => c.map((t, i) => words(AT[j] ?? 0, (tops[k] ?? 0) + 12 + i * 12, t, k === 0 ? "B 10" : "F 10"))),
    ),
  ];
}

/** The rows of the Word file's table, each cell its words. */
async function rowsOf(ops: readonly string[]): Promise<string[][]> {
  const page = [words(72, 80, "What stands in the shed is counted once a month."), ...ops, words(72, 700, "The count is kept by the door.")];
  const pdf = written("counted.pdf", drawnPdf([page]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const body = readFileSync(`${docx}.ao/body.md`, "utf8").split("\n");
  return body
    .filter((l) => l.includes("|"))
    .map((l) => l.replace(/^[^|]*\|/u, "").replace(/\|$/u, "").split("|").map((c) => c.replace(/\[[^\]]*\] ?|\*\*/gu, "").trim()));
}

const asRead = (rows: readonly Cells[]): string[][] => rows.map((r) => r.map((c) => c.join(" ")));

describe("ao new --from: a table with a frame and no rules between its columns", () => {
  const kinds: readonly (readonly [string, Lines])[] = [
    ["a frame alone", {}],
    ["a frame and a line under each row", { under: () => true }],
    ["a frame and a line under the head row", { under: (k) => k === 0 }],
    ["a frame and a band on every other row", { band: (k) => k % 2 === 1 }],
    ["a frame and a rule beside the first column", { down: [205] }],
    ["that rule and a line under each row", { down: [205], under: () => true }],
    ["a rule after the first column and one before the last", { down: [205, 420], under: (k) => k === 0 }],
  ];
  for (const [kind, lines] of kinds) {
    it(`${kind}: each column its own, each cell its words`, async () => {
      expect(await rowsOf(framed(COUNTS, lines))).toEqual(asRead(COUNTS));
    }, MS);
    it(`${kind}: a wrapped cell's lines are that cell's`, async () => {
      expect(await rowsOf(framed(JOBS, lines))).toEqual(asRead(JOBS));
    }, MS);
  }
});

describe("ao new --from: a table whose rules are all its columns", () => {
  it("a box round one column of words is one column", async () => {
    const notes: readonly Cells[] = [
      [["Read this before you take a tool"]],
      [["Sign the book by the door before you take anything out,", "and write the hour beside your name."]],
      [["Say what is broken."]],
    ];
    expect(await rowsOf(framed(notes, { under: () => true }))).toEqual(asRead(notes));
  }, MS);

  it("a full grid's cell with two words set apart is one cell", async () => {
    const asked: readonly Cells[] = [
      [["Tool"], ["Back"], ["Kept in"], ["Sound"]],
      [["Spade"], ["Yes"], ["Left wall"], ["Yes          No"]],
      [["Long rake"], ["No"], ["Over the door"], ["Yes          No"]],
      [["Oil can"], ["Yes"], ["Shelf"], ["Yes          No"]],
    ];
    const rows = await rowsOf(framed(asked, { under: () => true, down: [205, 320, 420] }));
    expect(rows.map((r) => r.map((c) => c.replace(/\s+/gu, " ")))).toEqual(asRead(asked).map((r) => r.map((c) => c.replace(/\s+/gu, " "))));
  }, MS);
});
