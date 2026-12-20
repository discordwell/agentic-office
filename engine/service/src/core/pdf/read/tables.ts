// Tables on a page: a grid of rule line paths over two rows or more, or text in aligned columns over three rows or more,
// as two rows of text alone align by chance. Each table is one block, found before columns are cut so its cells never
// become columns of their own (inferred rules).
import type { EngineDoc } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import type { LineInfo } from "./lines.ts";

type PageObject = Awaited<ReturnType<EngineDoc["objects"]>>[number];

const THIN = 2.5;
const ALIGN = 2.5;
const MIN_ROWS = 3;
/** A head row and one row under it, ruled as a grid, are a table. */
const MIN_RULED_ROWS = 2;

interface RuleLine {
  readonly horizontal: boolean;
  /** The rule line's position across it, and its extent along it. */
  readonly at: number;
  readonly from: number;
  readonly to: number;
}

/** Thin paths, and the four edges of each stroked rectangle, as rule lines. */
export function ruleLines(objects: readonly PageObject[]): RuleLine[] {
  const out: RuleLine[] = [];
  for (const o of objects) {
    if (o.kind !== "path") continue;
    const { x0, top, x1, bottom } = o.rect;
    const w = x1 - x0;
    const h = bottom - top;
    if (h <= THIN && w > 10)
      out.push({ horizontal: true, at: (top + bottom) / 2, from: x0, to: x1 });
    else if (w <= THIN && h > 6)
      out.push({ horizontal: false, at: (x0 + x1) / 2, from: top, to: bottom });
    else if (o.stroke !== null && o.fill === null && w > 10 && h > 6) {
      out.push(
        { horizontal: true, at: top, from: x0, to: x1 },
        { horizontal: true, at: bottom, from: x0, to: x1 },
      );
      out.push(
        { horizontal: false, at: x0, from: top, to: bottom },
        { horizontal: false, at: x1, from: top, to: bottom },
      );
    }
  }
  return out;
}

const distinct = (values: readonly number[]): number[] => {
  const out: number[] = [];
  for (const v of [...values].sort((a, b) => a - b))
    if (out.length === 0 || v - (out.at(-1) ?? 0) > ALIGN) out.push(v);
  return out;
};

/**
 * Vertical rule lines at one place that meet end to end as one: a table drawn as a box a row, each with its own column
 * rules, has columns that run its whole height.
 */
function joined(rs: readonly RuleLine[]): RuleLine[] {
  const out: RuleLine[] = rs.filter((r) => r.horizontal);
  const vs = rs.filter((r) => !r.horizontal).sort((a, b) => a.at - b.at || a.from - b.from);
  for (const v of vs) {
    const k = out.findIndex(
      (w) => !w.horizontal && Math.abs(w.at - v.at) <= ALIGN && v.from <= w.to + ALIGN && v.to >= w.from - ALIGN,
    );
    const w = out[k];
    if (w === undefined) out.push(v);
    else out[k] = { ...w, from: Math.min(w.from, v.from), to: Math.max(w.to, v.to) };
  }
  return out;
}

/** Grids of rule lines: two rows or more between horizontal rule lines, crossed by two vertical rule lines or more. */
function ruledGrids(rs: readonly RuleLine[]): Rect[] {
  const hs = rs.filter((r) => r.horizontal);
  const vs = rs.filter((r) => !r.horizontal);
  const grids: Rect[] = [];
  const used = new Set<RuleLine>();
  for (const v of vs) {
    if (used.has(v)) continue;
    const crossing = vs.filter(
      (w) => !used.has(w) && w.from < v.to - ALIGN && w.to > v.from + ALIGN,
    );
    const top = Math.min(...crossing.map((w) => w.from));
    const bottom = Math.max(...crossing.map((w) => w.to));
    const x0 = Math.min(...crossing.map((w) => w.at));
    const x1 = Math.max(...crossing.map((w) => w.at));
    const rows = distinct(
      hs
        .filter(
          (h) =>
            h.at >= top - ALIGN &&
            h.at <= bottom + ALIGN &&
            h.from <= x0 + ALIGN &&
            h.to >= x1 - ALIGN,
        )
        .map((h) => h.at),
    );
    if (distinct(crossing.map((w) => w.at)).length >= 2 && rows.length >= MIN_RULED_ROWS + 1) {
      crossing.forEach((w) => used.add(w));
      grids.push({ x0, top, x1, bottom });
    }
  }
  return grids;
}

/** Rows of a page: lines that share a baseline, left to right. */
function rows(lines: readonly LineInfo[]): LineInfo[][] {
  const flat = lines
    .filter((l) => l.dir === 0)
    .sort((a, b) => a.base - b.base || a.rect.x0 - b.rect.x0);
  const out: LineInfo[][] = [];
  for (const l of flat) {
    const row = out.at(-1);
    const head = row?.[0];
    if (row !== undefined && head !== undefined && Math.abs(head.base - l.base) <= 0.4 * l.size)
      row.push(l);
    else out.push([l]);
  }
  return out.map((row) => row.sort((a, b) => a.rect.x0 - b.rect.x0));
}

const starts = (row: readonly LineInfo[]): number[] => row.map((l) => l.rect.x0);
/** Two rows align when they start at the same place and share a second cell start. */
function aligned(a: readonly number[], b: readonly number[]): boolean {
  const near = (x: number, ys: readonly number[]): boolean =>
    ys.some((y) => Math.abs(x - y) <= ALIGN * 2);
  return near(a[0] ?? Number.NaN, b.slice(0, 1)) && a.slice(1).some((x) => near(x, b.slice(1)));
}
// Prose in columns and margin notes beside a paragraph also align; their cells hold many words (inferred bar).
const MAX_WORDS_PER_CELL = 4;
const wordsPerCell = (cells: readonly LineInfo[]): number =>
  cells.reduce((n, l) => n + l.text.split(" ").length, 0) / Math.max(1, cells.length);

/** Runs of three rows or more whose cells start at the same places, two cells a row or more, of few words each. */
function alignedTables(lines: readonly LineInfo[]): Rect[] {
  const out: Rect[] = [];
  const all = rows(lines);
  for (let i = 0; i < all.length;) {
    const first = all[i] ?? [];
    let j = i + 1;
    while (first.length >= 2 && j < all.length) {
      const next = all[j] ?? [];
      const prev = all[j - 1] ?? [];
      const close = (next[0]?.base ?? 0) - (prev[0]?.base ?? 0) <= 2.5 * (next[0]?.size ?? 0);
      if (next.length < 2 || !close || !aligned(starts(first), starts(next))) break;
      j++;
    }
    const cells = all.slice(i, j).flat();
    if (j - i >= MIN_ROWS && wordsPerCell(cells) <= MAX_WORDS_PER_CELL) {
      out.push({
        x0: Math.min(...cells.map((l) => l.rect.x0)),
        top: Math.min(...cells.map((l) => l.rect.top)),
        x1: Math.max(...cells.map((l) => l.rect.x1)),
        bottom: Math.max(...cells.map((l) => l.rect.bottom)),
      });
    }
    i = j;
  }
  return out;
}

const inside = (l: LineInfo, r: Rect): boolean => {
  const cx = (l.rect.x0 + l.rect.x1) / 2;
  const cy = (l.rect.top + l.rect.bottom) / 2;
  return cx >= r.x0 - 1 && cx <= r.x1 + 1 && cy >= r.top - 1 && cy <= r.bottom + 1;
};

/** Each table's lines, from ruled grids first, then aligned text. A grid that holds no line is no table. */
export function tablesOf(lines: readonly LineInfo[], objects: readonly PageObject[]): LineInfo[][] {
  const out: LineInfo[][] = [];
  const taken = new Set<LineInfo>();
  for (const grid of ruledGrids(joined(ruleLines(objects)))) {
    const held = lines.filter((l) => !taken.has(l) && inside(l, grid));
    if (held.length < MIN_ROWS) continue;
    held.forEach((l) => taken.add(l));
    out.push(held);
  }
  for (const r of alignedTables(lines.filter((l) => !taken.has(l)))) {
    const held = lines.filter((l) => !taken.has(l) && inside(l, r));
    held.forEach((l) => taken.add(l));
    out.push(held);
  }
  return out;
}

/** A table's lines row by row, left to right: a header cell set a little higher still opens its row. */
export const rowOrder = (lines: readonly LineInfo[]): LineInfo[] => [
  ...rows(lines).flat(),
  ...lines.filter((l) => l.dir !== 0),
];
