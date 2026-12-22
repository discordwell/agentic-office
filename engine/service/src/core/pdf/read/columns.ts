// Text a page sets in columns, found by the white gutter that runs down between them: lines end before it and lines
// start after it over three lines or more, and none crosses it. What crosses it, a title, a table or a line across the
// page, ends the set of columns above it, and another may start under it. A set whose paragraphs all part at the same
// heights is rows of cells, read across, and lines of a word or two (labels, figures, line numbers) make no column.
import type { Rect } from "@agentic-office/types";
import { CAPTION } from "./kinds.ts";

export interface ColumnItem {
  readonly rect: Rect;
  /** A line's words; null for what is placed whole, a table or a stamp. */
  readonly text: string | null;
  readonly size: number;
  readonly bold: boolean;
}

export interface ColumnSet<T> {
  readonly top: number;
  readonly bottom: number;
  /** What stands in each column, from the left, top to bottom. */
  readonly columns: readonly (readonly T[])[];
  readonly lefts: readonly number[];
  /** The widest column's width, and the least white between two. */
  readonly width: number;
  readonly gap: number;
  /** Two or three columns of one width, as a word processor sets them. */
  readonly even: boolean;
}

/** The least white between two columns, in body ems; and the white across all of them that ends a set. */
const GUTTER = 0.8;
const APART = 3;
/** The least lines a column has, and the least letters in most of its lines. */
const LINES = 3;
const LETTERS = 12;
/** How far left of most of a column's lines, in body ems, its first may start: a list's text under a line of prose. */
const HANG = 5;
/** The most white between two paragraphs of a column, and next to a heading; and how far a later column starts over the first. */
const PARTED = 1.5;
const HEADED = 2.5;
const RISE = 5;
/** How far a column's lines start from its edge. */
const EDGE = 1.5;

const median = (xs: readonly number[]): number => [...xs].sort((a, b) => a - b)[Math.floor(xs.length / 2)] ?? 0;
const topDown = (a: ColumnItem, b: ColumnItem): number => a.rect.top - b.rect.top || a.rect.x0 - b.rect.x0;
const lowest = (items: readonly ColumnItem[]): number => Math.max(...items.map((i) => i.rect.bottom));

/** Where lines start with three or more at that place or a little further in, but for the first. */
function edgesOf(items: readonly ColumnItem[], body: number): number[] {
  const starts = items.filter((i) => i.text !== null).map((i) => i.rect.x0).sort((a, b) => a - b);
  const places = starts.filter((x, k) => k === 0 || x - (starts[k - 1] ?? x) > EDGE);
  return places.slice(1).filter((x) => starts.filter((y) => y >= x && y - x <= HANG * body).length >= LINES);
}

const leftOf = (i: ColumnItem, edge: number): boolean => i.rect.x0 < edge - EDGE;
const crosses = (i: ColumnItem, edge: number, body: number): boolean =>
  leftOf(i, edge) && i.rect.x1 > edge - GUTTER * body;

/** The items between what crosses an edge, or a gap across the page, and the next. `items`: top to bottom. */
function runsAt<T extends ColumnItem>(items: readonly T[], edge: number, body: number): T[][] {
  const runs: T[][] = [[]];
  let low: number | null = null;
  for (const i of items) {
    const cross = crosses(i, edge, body);
    if (cross || (low !== null && i.rect.top - low > APART * body)) runs.push([]);
    if (!cross) runs.at(-1)?.push(i);
    low = cross ? null : Math.max(low ?? 0, i.rect.bottom);
  }
  return runs.filter((r) => r.length > 0);
}

/** A line set apart from its text: a heading, a caption. */
const setApart = (i: ColumnItem, body: number): boolean =>
  i.bold || Math.abs(i.size - body) > 0.05 * body || CAPTION.test(i.text ?? "");

/** The items without a first or a last line of each column that a gap across the page parts from the rest: running heads. */
function withoutHeads<T extends ColumnItem>(run: readonly T[], body: number): readonly T[] {
  const bands: T[][] = [];
  let low = -Infinity;
  for (const i of run) {
    if (i.rect.top - low >= PARTED * body) bands.push([]);
    bands.at(-1)?.push(i);
    low = Math.max(low, i.rect.bottom);
  }
  const row = (b: readonly T[] | undefined): boolean =>
    b !== undefined && Math.max(...b.map((i) => i.rect.top)) - Math.min(...b.map((i) => i.rect.top)) < 0.5 * body;
  const from = bands.length > 1 && row(bands[0]) ? 1 : 0;
  const [over = [], last = []] = bands.slice(-2);
  const heading = last.some((i) => i.bold || i.size > 1.05 * body) && Math.min(...last.map((i) => i.rect.top)) - lowest(over) <= HEADED * body;
  const to = bands.length > from + 1 && row(last) && !heading ? -1 : undefined;
  return bands.slice(from, to).flat();
}

/**
 * Where one side of an edge starts beside the other, whose top is at `from`: a title over it is no part of its column.
 * The right side (`later`) may start a little higher, as where the space over the first paragraph moves the left down.
 */
function startOf(side: readonly ColumnItem[], from: number, body: number, later: boolean): number {
  let start = side.findIndex((i) => i.rect.bottom > from);
  for (let k = start - 1; k >= 0; k--) {
    const [i, under] = [side[k], side[k + 1]];
    if (i === undefined || under === undefined) break;
    const gap = under.rect.top - i.rect.bottom;
    const goes = later && gap <= HEADED * body && from - i.rect.top <= RISE * body;
    if (!goes && (gap > 0.45 * body || setApart(i, body) || setApart(under, body))) break;
    start = k;
  }
  return start;
}

/** Whether more than a page's foot, a row or two well apart, comes under a run. `under`: top to bottom. */
function goesOn(under: readonly ColumnItem[], low: number, body: number): boolean {
  const rows = under.filter((i, k) => k === 0 || i.rect.top - (under[k - 1]?.rect.top ?? 0) > 0.5 * body);
  return rows.length > 2 || (rows[0]?.rect.top ?? Infinity) - low <= PARTED * body;
}

/**
 * One side of an edge without what stands over or under the other alone and is no part of its column: a title over it, and
 * where more comes across the page next (`more`), what a wide gap parts from it and a heading or a caption under it.
 */
function trimmed<T extends ColumnItem>(side: readonly T[], other: readonly T[], body: number, of: { more: boolean; later: boolean }): T[] {
  const [from, to] = [Math.min(...other.map((i) => i.rect.top)), lowest(other)];
  const start = startOf(side, from, body, of.later);
  if (start < 0) return [];
  let end = side.length;
  for (let k = side.length - 1; of.more && k > start; k--) {
    const [i, over] = [side[k], side[k - 1]];
    if (i === undefined || over === undefined || i.rect.top < to) break;
    if (i.rect.top - over.rect.bottom > PARTED * body) end = k;
  }
  while (of.more && end > start && setApart(side[end - 1] as T, body) && (side[end - 1]?.rect.top ?? 0) >= to) end--;
  return side.slice(start, end);
}

const gapsOf = (column: readonly ColumnItem[]): number[] =>
  column.slice(1).map((i, k) => i.rect.top - (column[k]?.rect.bottom ?? 0));

/** Where a column's paragraphs start: the tops of its lines after a gap wider than the `usual` one between lines. */
function starts(column: readonly ColumnItem[], usual: number, body: number): number[] {
  const gaps = gapsOf(column);
  return column.slice(1).flatMap((i, k) => ((gaps[k] ?? 0) > usual + 0.25 * body ? [i.rect.top] : []));
}

/** Whether a sentence runs from the foot of a column to the head of the next, as no cell's does. */
const cutBetween = (columns: readonly (readonly ColumnItem[])[]): boolean =>
  columns.slice(1).some((c, j) => /[\p{L}\p{N},]$/u.test(columns[j]?.at(-1)?.text?.trim() ?? "") && /^\p{Ll}/u.test(c[0]?.text?.trim() ?? ""));

/** Whether the columns' paragraphs start beside one another, time after time, as the cells of a table's rows do. */
function rowwise(columns: readonly (readonly ColumnItem[])[], body: number): boolean {
  if (cutBetween(columns)) return false;
  const gaps = columns.flatMap(gapsOf).sort((a, b) => a - b);
  const usual = gaps[Math.floor(gaps.length / 4)] ?? 0;
  const [fewest, ...rest] = columns.map((c) => starts(c, usual, body)).sort((a, b) => a.length - b.length);
  if (fewest === undefined || fewest.length < 2) return false;
  const beside = fewest.filter((t) => rest.every((r) => r.some((u) => Math.abs(u - t) <= 0.3 * body)));
  return beside.length >= 0.8 * fewest.length && rest.every((r) => beside.length >= 0.5 * r.length);
}

/** Lines long enough to be text, or in a narrow column running on. */
const prose = (column: readonly ColumnItem[]): boolean => {
  const lines = column.flatMap((i) => (i.text === null ? [] : [i.text.trim().length]));
  return lines.length >= LINES && (median(lines) >= LETTERS || runs(column) >= 0.5);
};

const rightmost = (items: readonly ColumnItem[]): number => Math.max(...items.map((i) => i.rect.x1));
const leftmost = (items: readonly ColumnItem[]): number => Math.min(...items.map((i) => i.rect.x0));

/** The share of a column's lines that end where the next one's first word had no room, and that word starts small. */
function runs(column: readonly ColumnItem[]): number {
  const right = rightmost(column);
  const on = column.slice(1).filter((next, k) => {
    const [over, text] = [column[k], next.text?.trim() ?? ""];
    const word = (text.split(" ")[0]?.length ?? 0) + 1;
    const room = right - (over?.rect.x1 ?? 0);
    return over?.text !== null && /^\p{Ll}/u.test(text) && room < (word * (next.rect.x1 - next.rect.x0)) / text.length + 0.5 * next.size;
  });
  return on.length / column.length;
}

const wordsIn = (column: readonly ColumnItem[]): number => median(column.map((i) => i.text?.trim().split(/\s+/u).length ?? 0));

/** A sign that ends or parts a sentence, after a letter: figures have their own. */
const SENTENCE = /\p{L}["'”’)]*[.,;:!?。，、؟،]/u;

/**
 * Whether columns hold running text and no cells: sentences, with less white between the columns than half of one, and
 * each by its share of lines that run on and the words in its lines, as cells of a word or two seem to run on by
 * chance, in one column more than in the next. Columns of different widths, as a table's mostly are, are text only
 * where each shows it; a last one of a few lines need not.
 */
function textual(columns: readonly (readonly ColumnItem[])[], even: boolean, gap: number): boolean {
  if (gap > 0.5 * Math.max(...columns.map((c) => rightmost(c) - leftmost(c)))) return false;
  if (!columns.flat().some((i) => SENTENCE.test(i.text ?? ""))) return false;
  const full = columns.filter((c, j) => j === 0 || j < columns.length - 1 || c.length > LINES);
  const shares = full.map(runs);
  const [mean, most] = [shares.reduce((n, x) => n + x, 0) / shares.length, Math.max(...shares)];
  if (!even) return Math.min(...shares) >= 0.4 && full.every((c) => wordsIn(c) >= 2) && full.some((c) => wordsIn(c) >= 3);
  return mean >= 0.3 && most >= 0.35 && full.every((c, j) => (shares[j] ?? 0) >= 0.6 || ((shares[j] ?? 0) >= 0.1 && wordsIn(c) >= 2));
}

/** A last column of a few short lines: what is left of the text that runs down the columns before it. */
const left = (parts: readonly (readonly ColumnItem[])[]): boolean =>
  parts.slice(0, -1).some((p) => runs(p) >= 0.35) && (parts.at(-1) ?? []).length >= LINES && (parts.at(-1) ?? []).some((i) => (i.text?.length ?? 0) >= LETTERS);

/** The parts of a run with those that are no column of text, as a list's markers, put to the part next to them. */
function joined<T extends ColumnItem>(parts: readonly (readonly T[])[], body: number): (readonly T[])[] | null {
  const k = parts.findIndex((p, j) => !prose(p) && !(j > 0 && j === parts.length - 1 && left(parts)));
  const own = parts[k];
  if (own === undefined) return [...parts];
  const [before, after] = [parts[k - 1], parts[k + 1]];
  const gaps = [before === undefined ? Infinity : leftmost(own) - rightmost(before), after === undefined ? Infinity : leftmost(after) - rightmost(own)];
  if (Math.min(...gaps) > HANG * body) return null;
  const at = (gaps[0] ?? 0) < (gaps[1] ?? 0) ? k - 1 : k;
  return joined([...parts.slice(0, at), [...(parts[at] ?? []), ...(parts[at + 1] ?? [])].sort(topDown), ...parts.slice(at + 2)], body);
}

/** The columns a run of items stands in, between the edges none of them crosses; null where they are none. */
function setOf<T extends ColumnItem>(run: readonly T[], edges: readonly number[], body: number): ColumnSet<T> | null {
  const cuts = edges.filter((e) => run.every((i) => !crosses(i, e, body)));
  const parts = [-Infinity, ...cuts].map((from, j) =>
    run.filter((i) => (j === 0 || !leftOf(i, from)) && (cuts[j] === undefined || leftOf(i, cuts[j]))),
  );
  const columns = joined(parts.filter((p) => p.length > 0), body);
  if (columns === null || columns.length < 2 || rowwise(columns, body)) return null;
  const lefts = columns.map(leftmost);
  const own = columns.map((c, j) => rightmost(c) - (lefts[j] ?? 0));
  const steps = lefts.slice(1).map((x, j) => x - (lefts[j] ?? 0));
  const width = Math.max(...own);
  const gap = Math.min(...steps) - width;
  const alike = Math.max(...steps) - Math.min(...steps) <= 0.6 * body && Math.min(...own) >= 0.75 * width;
  const even = columns.length <= 3 && alike && gap >= 0.5 * body;
  if (!textual(columns, even, gap)) return null;
  return { top: Math.min(...run.map((i) => i.rect.top)), bottom: lowest(run), columns, lefts, width, gap, even };
}

/** The sets of columns the lines of a page show by themselves, from the top. */
function shown<T extends ColumnItem>(items: readonly T[], body: number): ColumnSet<T>[] {
  const sorted = [...items].sort(topDown);
  const edges = edgesOf(sorted, body);
  const sets = edges.flatMap((e) =>
    runsAt(sorted, e, body).flatMap((whole) => {
      const run = withoutHeads(whole, body);
      const [left, right] = [run.filter((i) => leftOf(i, e)), run.filter((i) => !leftOf(i, e))];
      if (left.length < LINES || right.length < LINES) return [];
      const low = lowest(run);
      const more = goesOn(sorted.filter((i) => i.rect.top >= low - 1), low, body);
      const kept = new Set<T>([...trimmed(left, right, body, { more, later: false }), ...trimmed(right, left, body, { more, later: true })]);
      const set = setOf(run.filter((i) => kept.has(i)), edges, body);
      return set === null ? [] : [set];
    }),
  );
  const size = (s: ColumnSet<T>): number => s.columns.flat().length;
  const best = sets.sort((a, b) => b.columns.length - a.columns.length || size(b) - size(a))[0];
  if (best === undefined) return [];
  const within = new Set(best.columns.flat());
  const rest = sorted.filter((i) => !within.has(i));
  const above = rest.filter((i) => (i.rect.top + i.rect.bottom) / 2 < best.top);
  return [...shown(above, body), best, ...shown(rest.filter((i) => !above.includes(i)), body)];
}

/** Where a document's columns stand. */
export type Columns = Pick<ColumnSet<ColumnItem>, "lefts" | "width" | "gap">;

/** The columns the pages of a document show, each once, those of the most sets first. `pages`: each one's items. */
export function columnsOf(pages: readonly (readonly ColumnItem[])[], body: number): Columns[] {
  const out: { readonly of: Columns; count: number }[] = [];
  for (const s of pages.flatMap((items) => shown(items, body)).filter((s) => s.even)) {
    const same = out.find(({ of }) => of.lefts.length === s.lefts.length && of.lefts.every((x, j) => Math.abs(x - (s.lefts[j] ?? 0)) <= EDGE));
    if (same === undefined) out.push({ of: s, count: 1 });
    else same.count++;
  }
  return out.sort((a, b) => b.count - a.count).map((o) => o.of);
}

/** All a page has in the columns of other pages, where it stands in them and fills the first or goes on in the next: a text's last page. */
function goneOn<T extends ColumnItem>(items: readonly T[], { lefts, width, gap }: Columns, body: number): ColumnSet<T> | null {
  const run = withoutHeads([...items].sort(topDown), body);
  const at = (i: T): number => lefts.findLastIndex((x) => i.rect.x0 >= x - EDGE);
  const end = (i: T): number => (lefts[at(i)] ?? -Infinity) + width;
  const columns = lefts.map((_x, j) => run.filter((i) => at(i) === j));
  const [first = [], ...later] = columns;
  const full = first.filter((i) => i.text !== null && i.rect.x1 >= end(i) - 0.15 * width).length >= 2;
  const next = later.some((c, j) => c.some((i) => i.text !== null && Math.abs(i.rect.x0 - (lefts[j + 1] ?? 0)) <= EDGE));
  if (first.length === 0 || !(full || next) || run.some((i) => i.rect.x1 > end(i) + EDGE)) return null;
  return { top: Math.min(...run.map((i) => i.rect.top)), bottom: lowest(run), columns, lefts, width, gap, even: true };
}

/**
 * The sets of columns on a page, from the top. `items`: its lines and what is placed whole; `body`: its usual size;
 * `known`: the document's columns, which a page too short to show them may stand in.
 */
export function columnSets<T extends ColumnItem>(items: readonly T[], body: number, known: readonly Columns[] = []): ColumnSet<T>[] {
  const sets = shown(items, body);
  return sets.length > 0 ? sets : known.flatMap((k) => goneOn(items, k, body) ?? []).slice(0, 1);
}
