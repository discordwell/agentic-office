// The rows of a table of a PDF's page, from its lines of words: where the page draws edges across the table, a rule or
// a shaded row's side, and the lines between two edges stand as one row's do, they are one row, however many lines its
// cells wrap to; else a line closer to the one above than lines are pitched is that row's, as a cell's wrapped line or
// figures centred beside a label of two lines.
import type { Drawn } from "../../core/pdf/read/index.ts";
import type { LinePart } from "./text.ts";
import type { Span } from "./widths.ts";

/** A word of a table's line: its characters in the line's text, and where it is drawn. */
export interface Word extends LinePart {
  readonly x0: number;
  readonly x1: number;
  readonly size: number;
}

/** The words a table draws on one baseline, left to right. */
export interface Row {
  readonly base: number;
  readonly top: number;
  readonly bottom: number;
  readonly size: number;
  readonly words: readonly Word[];
}

/** Lines closer than this share of their size are one row: no row's text can stand so close to the next. */
const TOUCHING = 0.8;
/** A cell's next line follows at a line's pitch, no more than this share of its size (single to 1.15 spacing). */
const PITCH = 1.3;
/** A cell's next line follows closer than rows stand apart, by at least this share of its size (inferred). */
const ROOM = 0.15;

/** A word space's share of its words' size. */
const SPACE = 0.28;

/** A figure: digits, maybe grouped, signed, in brackets, with a decimal part, a currency sign or a percent. */
export const FIGURE: RegExp = /^[-+−(]?\p{Sc}?\d[\d,.'\u00A0\u202F]*\)?[%\p{Sc}]?\)?$/u;

/** Lengths across the table, at one height, that together span half its columns or more, as the cells of a row do. */
function wideEnough(parts: readonly Span[], x0: number, x1: number): boolean {
  let [covered, reach] = [0, x0];
  for (const p of [...parts].sort((a, b) => a.x0 - b.x0)) {
    const [from, to] = [Math.max(p.x0, reach), Math.min(p.x1, x1)];
    if (to > from) covered += to - from;
    reach = Math.max(reach, to);
  }
  return covered >= 0.5 * (x1 - x0);
}

/**
 * The heights at which the page draws an edge across the table, top down: a rule, or the top or foot of its cells'
 * fills (`shaded`), cell by cell or whole, over half its columns or more. Edges within 2 pt of each other are one, as
 * two cells' borders drawn on one line.
 */
export function acrossOf(strokes: readonly Drawn[], shaded: readonly Drawn[], spans: readonly Span[]): number[] {
  const [x0, x1] = [spans[0]?.x0 ?? 0, spans.at(-1)?.x1 ?? 0];
  const edges = [
    ...strokes.filter((s) => s.bottom - s.top <= 3).map((s) => ({ y: (s.top + s.bottom) / 2, x0: s.x0, x1: s.x1 })),
    ...shaded.filter((f) => f.bottom - f.top > 6).flatMap((f) => [f.top, f.bottom].map((y) => ({ y, x0: f.x0, x1: f.x1 }))),
  ].sort((a, b) => a.y - b.y);
  const out: (typeof edges)[] = [];
  for (const e of edges) {
    const last = out.at(-1);
    if (last !== undefined && e.y - (last.at(-1)?.y ?? e.y) <= 2) last.push(e);
    else out.push([e]);
  }
  return out
    .filter((g) => wideEnough(g, x0, x1))
    .map((g) => g.reduce((a, e) => a + e.y, 0) / g.length);
}

/** A table's columns as its rows are read: where each stands, whether rules part them, and the column of each word. */
export interface Columns {
  readonly spans: readonly Span[];
  readonly ruled: boolean;
  readonly at: ReadonlyMap<Word, number>;
}

/** One column's lines among some of a table's: each its words there, top down. */
const columnLines = (lines: readonly Row[], c: Columns, j: number): (readonly Word[])[] =>
  lines.map((r) => r.words.filter((w) => c.at.get(w) === j)).filter((ws) => ws.length > 0);

/**
 * Whether a column's lines run on as one cell's do: each line after the first starts with a word the line above had no
 * room for. `null` for a column of one line; a figure under a figure starts a row of its own.
 */
function runsDown(lines: readonly (readonly Word[])[], span: Span, margin: number): boolean | null {
  if (lines.length < 2) return null;
  const text = (ws: readonly Word[]): string => ws.map((w) => w.line.text.slice(w.from, w.to)).join(" ");
  return lines.slice(1).every((next, k) => {
    const above = lines[k] ?? [];
    const [head, first, last] = [next[0], above[0], above.at(-1)];
    if (head === undefined || first === undefined || last === undefined) return true;
    if (FIGURE.test(text(above)) && FIGURE.test(text(next))) return false;
    const wide = last.x1 - first.x0 + SPACE * head.size + (head.x1 - head.x0);
    return wide > span.x1 - span.x0 - 2 * margin - 0.5 * head.size;
  });
}

/** Whether the lines between two edges are one row: one line, or no two columns whose lines each start afresh. */
function oneRow(lines: readonly Row[], c: Columns, margin: number): boolean {
  if (lines.length === 1) return true;
  const runs = c.spans.map((s, j) => runsDown(columnLines(lines, c, j), s, margin));
  const afresh = runs.filter((r) => r === false).length;
  const down = runs.filter((r) => r !== null).length;
  return c.ruled ? afresh === 0 || (afresh === 1 && down === 1) : afresh === 0;
}

/** The least room between the rules down the table and the words beside them: its cells' margin; none without rules. */
function cellMargin(rows: readonly Row[], c: Columns): number {
  if (!c.ruled) return 0;
  const room = rows.flatMap((r) => r.words.map((w) => w.x0 - (c.spans[c.at.get(w) ?? 0]?.x0 ?? 0)));
  return Math.max(0, Math.min(5.4, ...room));
}

/** Rows of `rows`, each its lines: parted at an edge across the table (`across`), and as lines are pitched (see the head). */
export function rowGroups(rows: readonly Row[], across: readonly number[], columns: Columns): Row[][] {
  const edged = (a: Row, b: Row): boolean => across.some((y) => y > a.base && y <= b.top + 1);
  const parts: Row[][] = [];
  rows.forEach((r, k) => {
    const prev = rows[k - 1];
    if (prev === undefined || edged(prev, r)) parts.push([r]);
    else parts.at(-1)?.push(r);
  });
  const margin = cellMargin(rows, columns);
  const whole = parts.map((p) => oneRow(p, columns, margin));
  const rowsWhole = whole.filter((w) => w).length;
  // Edges under most rows are under every one: a cell of typed lines beside another is a row still.
  if (parts.length >= 4 && rowsWhole >= 0.75 * parts.length) return parts;
  if (parts.length > 1 && parts.length - 1 >= 0.5 * (rows.length - 1)) return parts;
  const trusted = columns.ruled && parts.length > 1;
  const pitched = byPitch(rows);
  return parts.flatMap((p, k) => (p.length === 1 || (trusted && whole[k] === true) ? [p] : pitched(p)));
}

/** The rows of lines no edge parts, by how close they stand against the pitch of the whole table's rows. */
function byPitch(rows: readonly Row[]): (part: readonly Row[]) => Row[][] {
  const pairs = rows.slice(1).map((b, k) => ({ a: rows[k] as Row, b }));
  const steps = pairs.map((p) => p.b.base - p.a.base).filter((d, k) => d >= TOUCHING * (pairs[k]?.b.size ?? 10));
  const sorted = [...steps].sort((a, b) => a - b);
  const rowStep = sorted[Math.floor(0.75 * (sorted.length - 1))] ?? 0;
  const sameRow = (a: Row, b: Row): boolean => {
    const d = b.base - a.base;
    return d < TOUCHING * b.size || (d <= PITCH * b.size && d <= rowStep - ROOM * b.size);
  };
  return (part) => {
    const out: Row[][] = [];
    part.forEach((r, k) => {
      const prev = part[k - 1];
      const group = out.at(-1);
      if (prev !== undefined && group !== undefined && sameRow(prev, r)) group.push(r);
      else out.push([r]);
    });
    return out;
  };
}

/**
 * How high the table's rows of one line stand, in points, the median of them: from the rule across the table above
 * one to the rule below it, where both are drawn; else from one such row's baseline to the next's. Null where no such
 * row stands between two rules or after another.
 */
export function lineRowHeight(groups: readonly (readonly Row[])[], across: readonly number[]): number | null {
  const heights = groups.flatMap((g, k): number[] => {
    const [row] = g;
    if (row === undefined || g.length > 1) return [];
    const above = across.filter((y) => y <= row.top + 1).at(-1);
    const below = across.find((y) => y >= row.bottom - 1);
    const prev = groups[k - 1];
    const next = groups[k + 1]?.[0];
    // Rules round several rows give no one row's height.
    const alone = (prev?.at(-1)?.base ?? -Infinity) < (above ?? 0) && (next?.top ?? Infinity) >= (below ?? 0) - 1;
    if (above !== undefined && below !== undefined && alone) return [below - above];
    return prev?.length === 1 && prev[0] !== undefined ? [row.base - prev[0].base] : [];
  });
  const sorted = heights.sort((a, b) => a - b);
  const mid = sorted[Math.floor(sorted.length / 2)];
  return mid === undefined ? null : Math.round(mid * 2) / 2;
}

