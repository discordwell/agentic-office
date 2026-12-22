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

/** The lower edge of each filled band, as the fill behind a table's head row: it parts that row from the next. */
function bandEdges(objects: readonly PageObject[]): RuleLine[] {
  return objects.flatMap((o): RuleLine[] => {
    if (o.kind !== "path" || o.fill === null) return [];
    const { x0, top, x1, bottom } = o.rect;
    return bottom - top > THIN && x1 - x0 > 10 ? [{ horizontal: true, at: bottom, from: x0, to: x1 }] : [];
  });
}

const distinct = (values: readonly number[]): number[] => {
  const out: number[] = [];
  for (const v of [...values].sort((a, b) => a - b))
    if (out.length === 0 || v - (out.at(-1) ?? 0) > ALIGN) out.push(v);
  return out;
};

/**
 * Rule lines at one place that meet end to end as one: a table drawn as a box a row, or with a line for each edge of
 * each cell, has column rules that run its whole height and row rules that run its whole width.
 */
function joined(rs: readonly RuleLine[]): RuleLine[] {
  const out: RuleLine[] = [];
  const meets = (w: RuleLine, r: RuleLine): boolean =>
    w.horizontal === r.horizontal && r.from <= w.to + ALIGN && r.to >= w.from - ALIGN;
  for (const r of [...rs].sort((a, b) => a.at - b.at || a.from - b.from)) {
    // Those at its place are the last of `out`: a drawing of thousands of lines is not gone through for each.
    const met: number[] = [];
    for (let j = out.length - 1; j >= 0 && r.at - (out[j]?.at ?? 0) <= ALIGN; j--) if (meets(out[j] as RuleLine, r)) met.unshift(j);
    const parts = met.flatMap((j) => out[j] ?? []);
    const [first] = parts;
    if (first === undefined) out.push(r);
    else {
      for (const j of met.slice(1).reverse()) out.splice(j, 1);
      out[met[0] ?? 0] = { ...first, from: Math.min(r.from, ...parts.map((w) => w.from)), to: Math.max(r.to, ...parts.map((w) => w.to)) };
    }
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

const near = (x: number, ys: readonly number[]): boolean =>
  ys.some((y) => Math.abs(x - y) <= ALIGN * 2);

/**
 * Where a run of rows' cells stand: its first column's start and the farthest its words reach, and where each later
 * column's cells start and end, as words set left start at one place and figures set right end at one.
 */
interface Columns {
  readonly start: number;
  readonly firstEnd: number;
  readonly lefts: readonly number[];
  readonly rights: readonly number[];
}

const columnsOf = (row: readonly LineInfo[]): Columns => {
  const [head, ...rest] = row;
  return {
    start: head?.rect.x0 ?? Number.NaN,
    firstEnd: head?.rect.x1 ?? Number.NaN,
    lefts: rest.map((l) => l.rect.x0),
    rights: rest.map((l) => l.rect.x1),
  };
};

/**
 * How a row goes on a run of rows: "row" when it starts at the first column and a later cell starts or ends where a
 * column's do, or when it holds only figures that stand in later columns (set beside a label of two lines, centred top
 * to bottom); "wrap" when it holds words of the first column alone, as a label's wrapped line; null when it is no row
 * of the run.
 */
function fit(c: Columns, row: readonly LineInfo[]): "row" | "wrap" | null {
  const lined = (l: LineInfo): boolean => near(l.rect.x0, c.lefts) || near(l.rect.x1, c.rights);
  const [head, ...rest] = row;
  if (head === undefined) return null;
  if (near(head.rect.x0, [c.start])) {
    if (rest.some(lined)) return "row";
    return rest.length === 0 && head.rect.x1 < Math.min(...c.lefts) - ALIGN ? "wrap" : null;
  }
  return row.every((l) => l.rect.x0 > c.firstEnd) && row.some(lined) ? "row" : null;
}

const grown = (c: Columns, row: readonly LineInfo[], kind: "row" | "wrap"): Columns => {
  if (kind === "wrap") return c;
  const own = near(row[0]?.rect.x0 ?? Number.NaN, [c.start]);
  const later = own ? row.slice(1) : row;
  return {
    ...c,
    firstEnd: own ? Math.max(c.firstEnd, row[0]?.rect.x1 ?? 0) : c.firstEnd,
    lefts: [...c.lefts, ...later.map((l) => l.rect.x0)],
    rights: [...c.rights, ...later.map((l) => l.rect.x1)],
  };
};

// Prose in columns and margin notes beside a paragraph also align; their cells hold many words (inferred bar).
const MAX_WORDS_PER_CELL = 4;
const wordsPerCell = (cells: readonly LineInfo[]): number =>
  cells.reduce((n, l) => n + l.text.split(" ").length, 0) / Math.max(1, cells.length);
/** A label's wrapped line follows its first at a line's pitch, closer than rows stand apart (inferred). */
const WRAP_PITCH = 1.3;

/** Rows set this many type sizes apart or less follow one another; up to LOOSE where a rule line parts them. */
const TIGHT = 2.5;
const LOOSE = 4;

/** A horizontal rule line between two rows that runs under most of the upper row: a table's row rule. */
function ruled(prev: readonly LineInfo[], next: readonly LineInfo[], rules: readonly RuleLine[]): boolean {
  const [from, to] = [Math.min(...prev.map((l) => l.rect.x0)), Math.max(...prev.map((l) => l.rect.x1))];
  const [top, bottom] = [prev[0]?.base ?? 0, next[0]?.rect.top ?? 0];
  return rules.some(
    (r) => r.horizontal && r.at > top && r.at < bottom && r.from <= from + ALIGN && r.to >= to - ALIGN,
  );
}

/**
 * The rows from `i` that go on the run `all[i]` starts: close together, or a rule line parting each from the next,
 * each a row of its columns or a first column's wrapped line, a run's last lines only where they follow at a line's
 * pitch. Its rows of cells, besides the wraps, are counted.
 */
function runFrom(
  all: readonly (readonly LineInfo[])[],
  i: number,
  rules: readonly RuleLine[],
): { end: number; rows: number } {
  const first = all[i] ?? [];
  if (first.length < 2) return { end: i + 1, rows: 1 };
  let c = columnsOf(first);
  let end = i + 1;
  let n = 1;
  for (let j = i + 1; j < all.length; j++) {
    const next = all[j] ?? [];
    const prev = all[j - 1] ?? [];
    const step = (next[0]?.base ?? 0) - (prev[0]?.base ?? 0);
    const size = next[0]?.size ?? 0;
    const close = step <= TIGHT * size || (step <= LOOSE * size && ruled(prev, next, rules));
    const kind = close ? fit(c, next) : null;
    if (kind === null) break;
    c = grown(c, next, kind);
    if (kind === "row") [end, n] = [j + 1, n + 1];
    else if (step <= WRAP_PITCH * size && end === j) end = j + 1;
  }
  return { end, rows: n };
}

/** Whether the first cells of a run of rows are bullets alone, as Word's "o": a list, and no table. */
const bulleted = (firsts: readonly LineInfo[]): boolean => firsts.every((l) => /^(?:o|[^\p{L}\p{N}\s])$/u.test(l.text.trim()));

/**
 * Runs of three rows or more whose cells start, or end, at the same places, two cells a row or more, of few words
 * each; a label's wrapped lines and figures centred beside them go with their row. Rows set wide apart still follow
 * one another where a rule line parts each from the next, as a table with a rule under every row is drawn.
 */
function alignedAt(lines: readonly LineInfo[], rules: readonly RuleLine[]): Rect[] {
  const out: Rect[] = [];
  const all = rows(lines);
  for (let i = 0; i < all.length;) {
    const { end: j, rows: n } = runFrom(all, i, rules);
    const cells = all.slice(i, j).flat();
    const marks = all.slice(i, j).flatMap((r) => (r.length > 1 ? r.slice(0, 1) : []));
    if (n >= MIN_ROWS && !bulleted(marks) && wordsPerCell(cells) <= MAX_WORDS_PER_CELL) {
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

/** The lines of each ruled grid. A grid that holds no line is no table. */
export function ruledTables(lines: readonly LineInfo[], objects: readonly PageObject[]): LineInfo[][] {
  const out: LineInfo[][] = [];
  const taken = new Set<LineInfo>();
  for (const grid of ruledGrids(joined(ruleLines(objects)))) {
    const held = lines.filter((l) => !taken.has(l) && inside(l, grid));
    if (held.length < MIN_ROWS) continue;
    held.forEach((l) => taken.add(l));
    out.push(held);
  }
  return out;
}

/** The lines of each table of aligned text, among lines no grid holds. */
export function alignedTables(lines: readonly LineInfo[], objects: readonly PageObject[]): LineInfo[][] {
  const out: LineInfo[][] = [];
  const taken = new Set<LineInfo>();
  for (const r of alignedAt(lines, [...ruleLines(objects), ...bandEdges(objects)])) {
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
