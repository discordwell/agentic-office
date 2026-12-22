// A table of a PDF's page read as a grid of rows and columns. Its words stand in columns: where the page draws rules
// down the table, between them, but for a frame round it or a room whose words stand in columns of their own; else where
// the most of its lines part their words into as many cells (a gap wider than most of a letter), and each word goes in
// the column it stands in, so figures set close together still part. Its lines are rows as rows.ts parts them. A table
// whose words do not fall into columns is no grid. Its look is grid-look.ts's.
import type { Drawn, PageModel, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import { gridIn, shadedOn, type Grid } from "./grid-look.ts";
import { acrossOf, FIGURE, rowGroups, type Row, type Word } from "./rows.ts";
import { charXs } from "./text.ts";
import type { Face } from "./types.ts";
import type { Span } from "./widths.ts";

/** A gap between words wider than this share of their size parts two cells; a word space is narrower (inferred). */
const CELL_GAP = 0.8;
/** A gap narrower than this share of the words' size is a word space, as one cell's words stand (inferred). */
const WORD_SPACE = 0.4;
/** A rule within this many points of the table's words is the table's. */
const NEAR = 12;

/** A line's words, where its characters are drawn; a word no span draws stands where its line does. */
function wordsOf(line: TextLine): Word[] {
  const xs = charXs(line);
  const size = line.spans[0]?.size ?? 10;
  return [...line.text.matchAll(/\S+/gu)].map((m) => {
    const [from, to] = [m.index, m.index + m[0].length];
    const drawn = xs.slice(from, to).filter((x): x is readonly [number, number] => x !== null);
    if (drawn.length === 0) return { line, from, to, size, x0: line.rect.x0, x1: line.rect.x1 };
    return { line, from, to, size, x0: Math.min(...drawn.map((x) => x[0])), x1: Math.max(...drawn.map((x) => x[1])) };
  });
}

/** Words grouped by the baseline of their lines, top down, each one's left to right. */
export function rowsOfWords(words: readonly Word[]): Row[] {
  const out: { base: number; words: Word[] }[] = [];
  for (const w of [...words].sort((a, b) => a.line.base - b.line.base)) {
    const row = out.at(-1);
    if (row !== undefined && Math.abs(row.base - w.line.base) <= 0.4 * (w.line.spans[0]?.size ?? 10)) row.words.push(w);
    else out.push({ base: w.line.base, words: [w] });
  }
  return out.map((r) => {
    const sizes = r.words.map((w) => w.size).sort((a, b) => a - b);
    return {
      base: r.base,
      top: Math.min(...r.words.map((w) => w.line.rect.top)),
      bottom: Math.max(...r.words.map((w) => w.line.rect.bottom)),
      size: sizes[Math.floor(sizes.length / 2)] ?? 10,
      words: r.words.sort((a, b) => a.x0 - b.x0),
    };
  });
}

/** The table's lines grouped by baseline, top down, each one's words left to right. */
export const baselines = (lines: readonly TextLine[]): Row[] => rowsOfWords(lines.flatMap(wordsOf));

/** A line's words as the cells they stand in: words a gap narrower than CELL_GAP apart are one. */
function chunks(words: readonly Word[]): Span[] {
  const out: Span[] = [];
  for (const w of words) {
    const last = out.at(-1);
    if (last !== undefined && w.x0 - last.x1 <= CELL_GAP * w.size) out[out.length - 1] = { ...last, x1: w.x1 };
    else out.push({ x0: w.x0, x1: w.x1 });
  }
  return out;
}

/**
 * How far the table reaches across the page: its words, and the rules drawn across it from side to side, each beside
 * or over the last, as cells' borders are. A last column of short words ends well inside its rule.
 */
function reachOf(words: Span, top: number, bottom: number, strokes: readonly Drawn[]): Span {
  const flat = strokes
    .filter((s) => s.bottom - s.top <= 3 && s.x1 - s.x0 > 6 && s.bottom >= top - NEAR && s.top <= bottom + NEAR)
    .sort((a, b) => a.x0 - b.x0);
  let [x0, x1] = [words.x0, words.x1];
  for (const s of flat) if (s.x0 <= x1 + 2 && s.x1 >= x0 - 2) [x0, x1] = [Math.min(x0, s.x0), Math.max(x1, s.x1)];
  for (const s of [...flat].reverse()) if (s.x0 <= x1 + 2 && s.x1 >= x0 - 2) [x0, x1] = [Math.min(x0, s.x0), Math.max(x1, s.x1)];
  return { x0, x1 };
}

/**
 * Columns where the page draws rules down the table across at least half its height: the room between each two rules,
 * an empty column too. Null where it draws fewer than two, or a word stands across one or outside them.
 */
export function ruledColumns(rows: readonly Row[], strokes: readonly Drawn[]): Span[] | null {
  const words = rows.flatMap((r) => r.words);
  const top = Math.min(...rows.map((r) => r.top));
  const bottom = Math.max(...rows.map((r) => r.bottom));
  const [x0, x1] = [Math.min(...words.map((w) => w.x0)), Math.max(...words.map((w) => w.x1))];
  const reach = reachOf({ x0, x1 }, top, bottom, strokes);
  const upright = strokes.filter((s) => s.x1 - s.x0 <= 3 && s.bottom - s.top > 6);
  const within = upright.filter((s) => s.x1 >= Math.min(reach.x0 - 2, x0 - NEAR) && s.x0 <= Math.max(reach.x1 + 2, x1 + NEAR));
  // With no rule across, a side as high as the rules between the columns is the table's.
  const downs = upright.filter(
    (s) => within.includes(s) || within.some((o) => Math.abs(o.top - s.top) <= 2 && Math.abs(o.bottom - s.bottom) <= 2),
  );
  const xs: { at: number; length: number }[] = [];
  for (const s of [...downs].sort((a, b) => a.x0 - b.x0)) {
    const at = (s.x0 + s.x1) / 2;
    const length = Math.max(0, Math.min(s.bottom, bottom) - Math.max(s.top, top));
    const near = xs.find((x) => Math.abs(x.at - at) <= 2);
    if (near === undefined) xs.push({ at, length });
    else near.length += length;
  }
  const edges = xs.filter((x) => x.length >= 0.5 * (bottom - top)).map((x) => x.at);
  if (edges.length < 2) return null;
  const across = (w: Word): boolean => edges.some((e) => w.x0 < e - 1 && w.x1 > e + 1);
  const outside = (w: Word): boolean => (w.x0 + w.x1) / 2 < (edges[0] ?? 0) || (w.x0 + w.x1) / 2 > (edges.at(-1) ?? 0);
  if (words.some((w) => across(w) || outside(w))) return null;
  // Two rules a hair apart are one drawn double, no column between.
  return edges.slice(1).flatMap((e, k) => (e - (edges[k] ?? 0) < 4 ? [] : [{ x0: edges[k] ?? 0, x1: e }]));
}

/** How many lines part their words into each number of cells, two or more. */
function cellCounts(rows: readonly Row[]): Map<number, number> {
  const counts = new Map<number, number>();
  for (const r of rows) {
    const n = chunks(r.words).length;
    if (n >= 2) counts.set(n, (counts.get(n) ?? 0) + 1);
  }
  return counts;
}

/** Columns from the lines of `n` cells: each from the left and right of the cells in its place. Null where they overlap. */
function columnsBy(rows: readonly Row[], n: number): Span[] | null {
  const full = rows.map((r) => chunks(r.words)).filter((c) => c.length === n);
  const spans = Array.from({ length: n }, (_, j) => ({
    x0: Math.min(...full.map((c) => c[j]?.x0 ?? Infinity)),
    x1: Math.max(...full.map((c) => c[j]?.x1 ?? -Infinity)),
  }));
  return spans.every((s, j) => j === 0 || (spans[j - 1]?.x1 ?? 0) < s.x0) ? spans : null;
}

/** Columns from the lines that part their words into the most common number of cells; null where fewer than two lines do. */
export function textColumns(rows: readonly Row[]): Span[] | null {
  const [n, lines] = [...cellCounts(rows)].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0] ?? [0, 0];
  return lines < 2 ? null : columnsBy(rows, n);
}

/** A cell's sign alone, as a currency's before its figure, is no column's word. */
const SAYS = /[\p{L}\p{N}]/u;

/**
 * The columns the words of one room between two rules stand in, where no rule parts them: the most cells two lines or
 * more part them into that every line's words fit, each with words of its own, and with `headed` one on the first line,
 * as columns with a head have. Null where they are one column's.
 */
function columnsWithin(rows: readonly Row[], room: Span, headed: boolean): Span[] | null {
  const own = rows
    .map((r) => ({ ...r, words: r.words.filter((w) => w.x0 >= room.x0 - 1 && w.x1 <= room.x1 + 1) }))
    .filter((r) => r.words.length > 0);
  const says = (s: Span): boolean =>
    own.filter((r) => r.words.some((w) => w.x1 > s.x0 && w.x0 < s.x1 && SAYS.test(w.line.text.slice(w.from, w.to)))).length >= 2;
  const most = [...cellCounts(own)].filter(([, lines]) => lines >= 2).sort((a, b) => b[0] - a[0]);
  for (const [n] of most) {
    const spans = columnsBy(own, n);
    if (spans === null || !spans.every(says) || own.some((r) => placed(r.words, spans) === null)) continue;
    if (!headed || new Set(placed(own[0]?.words ?? [], spans)).size === n) return spans;
  }
  return null;
}

/** A table's columns: between its rules (`ruled`), or as its words stand, with the rules drawn down it all the same. */
export interface Standing {
  readonly columns: readonly Span[];
  readonly ruled: boolean;
  readonly rules: readonly number[];
}

/**
 * Where a table's columns stand: in each room between two rules as its words do, for a frame round a table, or a rule
 * beside its first column alone, parts none of the others. Between more rules a room is one column, a cell's words set
 * apart or not, unless its first line heads several. Null where most lines of a framed table part their words and some
 * run across, as a table with a row of one wide cell: it is no grid.
 */
export function standingOf(rows: readonly Row[], strokes: readonly Drawn[]): Standing | null {
  const rooms = ruledColumns(rows, strokes);
  if (rooms === null) {
    const columns = textColumns(rows);
    return columns === null ? null : { columns, ruled: false, rules: [] };
  }
  const within = rooms.map((r) => columnsWithin(rows, r, rooms.length > 2));
  if (within.every((c) => c === null)) {
    const parted = [...cellCounts(rows).values()].reduce((a, b) => a + b, 0);
    return rooms.length === 1 && parted > 0.5 * rows.length ? null : { columns: rooms, ruled: true, rules: [] };
  }
  const rules = [...rooms.map((r) => r.x0), rooms.at(-1)?.x1 ?? 0];
  return { columns: rooms.flatMap((r, k) => within[k] ?? [r]), ruled: false, rules };
}

/**
 * The column each of a line's words stands in: the one it overlaps most. A word in the room between two columns goes
 * with the word beside it in its cell (closer than CELL_GAP), the one before it first, else with the nearest column.
 * Null where a word stands across two columns, or words a word space apart fall in two, as a sentence run across them.
 */
export function placed(words: readonly Word[], spans: readonly Span[]): number[] | null {
  const overlaps = words.map((w) => spans.map((s) => Math.min(s.x1, w.x1) - Math.max(s.x0, w.x0)));
  const across = (w: Word, k: number): boolean =>
    (overlaps[k] ?? []).filter((o) => o > 0.25 * Math.max(1, w.x1 - w.x0)).length > 1;
  if (words.some(across)) return null;
  const at = overlaps.map((o) => ((o[o.indexOf(Math.max(...o))] ?? 0) > 0 ? o.indexOf(Math.max(...o)) : null));
  const beside = (a: Word | undefined, b: Word | undefined): boolean =>
    a !== undefined && b !== undefined && b.x0 - a.x1 <= CELL_GAP * b.size;
  for (let k = 1; k < words.length; k++)
    if (at[k] === null && beside(words[k - 1], words[k])) at[k] = at[k - 1] ?? null;
  for (let k = words.length - 2; k >= 0; k--)
    if (at[k] === null && beside(words[k], words[k + 1])) at[k] = at[k + 1] ?? null;
  const out = words.map((w, k) => {
    const distance = spans.map((s) => Math.max(s.x0 - w.x1, w.x0 - s.x1));
    return at[k] ?? distance.indexOf(Math.min(...distance));
  });
  return words.some((b, k) => k > 0 && out[k] !== out[k - 1] && runsOn(words[k - 1] as Word, b)) ? null : out;
}

/** Whether two words of a line run on as one cell's words: a word space apart, not both figures. */
const runsOn = (a: Word, b: Word): boolean => {
  const text = (w: Word): string => w.line.text.slice(w.from, w.to);
  return b.x0 - a.x1 < WORD_SPACE * b.size && !(FIGURE.test(text(a)) && FIGURE.test(text(b)));
};

/**
 * A table's lines read as a grid, its cells' words marked bold or italic against `own`, the body text's face, and
 * each cell's fill as the page draws it; null where its words do not fall into columns, a word stands across two, or a
 * line is turned. `before`: the table it goes on from over a page's end, whose columns one row alone takes.
 */
export function gridOf(
  lines: readonly TextLine[],
  page: Pick<PageModel, "strokes" | "fills">,
  own: Face,
  face: (s: TextSpan) => Face,
  before: Grid | null = null,
): Grid | null {
  if (lines.some((l) => l.dir !== 0)) return null;
  const rows = baselines(lines);
  if (rows.length < 2 && before === null) return null;
  const standing = standingOf(rows, page.strokes);
  const columns = standing?.columns ?? before?.columns ?? null;
  if (columns === null) return null;
  const at = new Map<Word, number>();
  for (const r of rows) {
    const columnsAt = placed(r.words, columns);
    if (columnsAt === null) return null;
    r.words.forEach((w, k) => at.set(w, columnsAt[k] ?? 0));
  }
  const ruled = standing?.ruled === true;
  const groups = rowGroups(rows, acrossOf(page.strokes, shadedOn(page), columns), { spans: columns, ruled, at });
  return gridIn({ groups, columns, ruled, rules: standing?.rules ?? [], at, wide: new Map(), lines: null }, page, own, face);
}
