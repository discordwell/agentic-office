// ao new <file.docx> --from <file.pdf>: a row of a table whose cells wrap to more lines than one is one row of the Word
// table, each cell's lines its words, where rules or shaded bands part the rows, however many of the rows wrap; and a
// ruled table keeps its rules and widths where its last column's words end well short of its side. Drawn by hand.
import { readFileSync } from "node:fs";
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterAll(removeCopies);
const MS = 120_000;

/** A row's cells, each its lines as the page wraps them. */
type Cells = readonly (readonly string[])[];
interface Drawing {
  /** The columns' sides across the page. */
  readonly xs: readonly number[];
  /** Whether a rule is drawn under row `k`, the table's top being under row -1; and down between the columns. */
  readonly under: (k: number) => boolean;
  readonly down: boolean;
  /** Row `k`'s fill, a grey, or none. */
  readonly fill?: (k: number) => number | null;
  readonly line?: number;
  readonly pad?: number;
}

/** A table from 120 pt down: lines of 10 pt type, 12 pt apart, 3 pt over and under each row's. */
function table(rows: readonly Cells[], d: Drawing): string[] {
  const { xs, line = 12, pad = 3 } = d;
  const [left = 0, right = 0] = [xs[0], xs.at(-1)];
  const heights = rows.map((r) => Math.max(...r.map((c) => c.length)) * line + 2 * pad);
  const tops = heights.map((_, k) => 120 + heights.slice(0, k).reduce((a, b) => a + b, 0));
  const foot = (tops.at(-1) ?? 0) + (heights.at(-1) ?? 0);
  const band = (k: number): string[] => {
    const grey = d.fill?.(k) ?? null;
    const [top = 0, high = 0] = [tops[k], heights[k]];
    return grey === null ? [] : [`q ${grey} g ${left} ${792 - top - high} ${right - left} ${high} re f Q`];
  };
  return [
    ...rows.flatMap((_, k) => band(k)),
    ...(d.under(-1) ? [rule(left, 120, right, 120)] : []),
    ...rows.flatMap((_, k) => (d.under(k) ? [rule(left, (tops[k] ?? 0) + (heights[k] ?? 0), right, (tops[k] ?? 0) + (heights[k] ?? 0))] : [])),
    ...(d.down ? xs.map((x) => rule(x, 120, x, foot)) : []),
    ...rows.flatMap((r, k) =>
      r.flatMap((c, j) => c.map((t, i) => words((xs[j] ?? 0) + 5, (tops[k] ?? 0) + pad + 9 + i * line, t, k === 0 ? "B 10" : "F 10"))),
    ),
  ];
}

interface Made {
  /** The sides the table's own borders leave undrawn, of its six. */
  readonly open: string[];
  readonly widths: number[];
  /** Its rows' least heights in points, without their cells' margins. */
  readonly heights: number[];
  readonly rows: string[][];
}

/** The table of the Word file made from the page drawn. */
async function made(ops: readonly string[]): Promise<Made> {
  const pdf = written("jobs.pdf", drawnPdf([[words(72, 80, "What is to be done in the yard, and who does it."), ...ops, words(72, 700, "Ask at the shed.")]]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const body = readFileSync(`${docx}.ao/body.md`, "utf8").split("\n");
  const xml = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(docx))?.[0] ?? "";
  const points = (of: RegExp): number[] => [...xml.matchAll(of)].map((m) => Number(m[1]) / 20);
  const cell = (c: string): string => c.replace(/\[[^\]]*\] ?|\*\*/gu, "").trim();
  return {
    open: [...xml.matchAll(/<w:(\w+) w:val="nil"/gu)].map((m) => m[1] ?? ""),
    widths: points(/<w:gridCol w:w="(\d+)"\/>/gu),
    heights: points(/<w:trHeight w:val="(\d+)"/gu),
    rows: body.flatMap((l) => {
      const row = l.replace(/^\{\w+\}\+? /u, "").replace(/^\[[^\]]*\] /u, "");
      return row.startsWith("|") ? [row.split("|").slice(1, -1).map(cell)] : [];
    }),
  };
}

const joined = (rows: readonly Cells[]): string[][] => rows.map((r) => r.map((c) => c.join(" ")));

const JOBS: Cells[] = [
  [["Day"], ["Job"], ["Where"], ["Hours"]],
  [["1"], ["Sweep the slope and wash", "the two beams the boat is", "turned over on"], ["by the wall"], ["3"]],
  [["2"], ["Oil the hinges"], ["at the gate"], ["1"]],
  [["3"], ["Take the oars down, sand", "them where the varnish has", "gone and hang them to dry", "for a night"], ["in the shed"], ["6"]],
  [["4"], ["Sort the ropes by length and", "burn the ones that are worn"], ["on the slope, or", "inside if it rains"], ["2"]],
  [["5"], ["Rake the path"], ["from the gate"], ["1"]],
  [["6"], ["Count the cushions, wash the", "covers and mend what the", "mice have been at"], ["in the loft"], ["4"]],
  [["7"], ["Paint the numbers on the", "posts again"], ["along the wall"], ["5"]],
];

describe("a table whose rows wrap to more lines than one", () => {
  it("ruled round every cell: each row between two rules is one row", async () => {
    const m = await made(table(JOBS, { xs: [72, 110, 260, 360, 420], under: () => true, down: true, pad: 0.5 }));
    expect(m.rows).toEqual(joined(JOBS));
    expect(m.open).toEqual([]);
  }, MS);

  it("ruled round every cell, both cells of most rows wrapped", async () => {
    const rows: Cells[] = [
      [["What"], ["Why"]],
      [["The slope is swept before", "the boat is carried up"], ["It is slippery with leaves in", "October and two of us have", "gone down on it"]],
      [["The beams are washed"], ["They mark the hull"]],
      [["The hinges are oiled on the", "first day of the month and", "on the last"], ["They rust"]],
      [["The path is raked"], ["The gravel ends up in the", "grass and then in the mower"]],
    ];
    const m = await made(table(rows, { xs: [72, 212, 360], under: () => true, down: true, pad: 0.5 }));
    expect(m.rows).toEqual(joined(rows));
  }, MS);

  it("with no rules, every other row shaded: each band is one row, and each row between two bands", async () => {
    const m = await made(table(JOBS, { xs: [72, 110, 260, 360, 420], under: () => false, down: false, pad: 0.5, fill: (k) => (k % 2 === 1 ? 0.85 : null) }));
    expect(m.rows).toEqual(joined(JOBS));
  }, MS);

  it("with a rule under its head only, its rows of one line close together stay rows", async () => {
    const rows: Cells[] = [
      [["What"], ["Who"], ["Hours"]],
      [["Oars"], ["the crew"], ["12"]],
      [["Hinges and locks"], ["the warden"], ["3"]],
      [["Ropes"], ["the crew and a friend"], ["45"]],
      [["Path"], ["whoever is late"], ["7"]],
    ];
    const m = await made(table(rows, { xs: [72, 172, 300, 360], under: (k) => k === -1 || k === 0 || k === 4, down: true, pad: 0.5 }));
    expect(m.rows).toEqual(joined(rows));
    // A line of 12 pt and half a point over and under it: not the height between the two rules round all four rows.
    expect(m.heights.length).toBeGreaterThan(0);
    for (const h of m.heights) expect(h).toBeLessThanOrEqual(14);
  }, MS);
});

describe("a head row parted from the rows by its shade alone", () => {
  it("is a row of its own above rows parted by thin rules", async () => {
    const rows: Cells[] = [
      [["What"], ["Cost"]],
      [["Rope"], ["12.00"]],
      [["Varnish"], ["31.50"]],
      [["Hinges"], ["8.75"]],
    ];
    const m = await made(table(rows, { xs: [72, 212, 300], under: (k) => k > 0, down: false, fill: (k) => (k === 0 ? 0.8 : null) }));
    expect(m.rows).toEqual(joined(rows));
  }, MS);
});

describe("a ruled table whose last column holds short words set left", () => {
  it("keeps its rules and the column's width", async () => {
    const rows: Cells[] = [
      [["Boat"], ["Where it lies"], ["Paid"]],
      [["Quoit"], ["Inner wall, third ring"], ["Yes"]],
      [["Wherry"], ["Outer wall, by the crane"], ["No"]],
      [["Tansley"], ["On the slope"], ["Yes"]],
    ];
    const m = await made(table(rows, { xs: [72, 192, 402, 522], under: () => true, down: true }));
    expect(m.rows).toEqual(joined(rows));
    expect(m.open).toEqual([]);
    expect(m.widths.map((w) => Math.round(w / 5) * 5)).toEqual([120, 210, 120]);
  }, MS);
});
