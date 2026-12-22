// Reading order and paragraphs on an untagged page: the text it sets in columns (columns.ts) reads down each column in
// turn, after what stands over it and before what stands under it; elsewhere columns split at vertical white channels,
// bands at horizontal gaps, recursively, top to bottom; inside, lines join a block until a gap above
// 1.2 line heights, a change of size or weight, an indent, a contents entry's end or a list marker starts the next. Tables and stamps arrive
// as whole items. Inferred rules.
import type { Rect } from "@agentic-office/types";
import { columnSets, type ColumnItem, type Columns } from "./columns.ts";
import { isCaps, LIST_MARKER, unquoted } from "./kinds.ts";
import type { LineInfo } from "./lines.ts";
import { runsLeft } from "../../styles/direction.ts";

/** A line, or a table or stamp placed and kept as one block. */
export interface Item {
  readonly rect: Rect;
  readonly lines: readonly LineInfo[];
  readonly whole: boolean;
}

// A column gutter is at least this many body ems wide; a band gap, at least this many (inferred).
const GUTTER_EM = 0.9;
const BAND_EM = 0.5;

/** Groups split where the sweep along one axis finds a gap of at least `gap`. */
function cut(items: readonly Item[], gap: number, vertical: boolean): Item[][] {
  const lo = (r: Rect): number => (vertical ? r.x0 : r.top);
  const hi = (r: Rect): number => (vertical ? r.x1 : r.bottom);
  const sorted = [...items].sort((a, b) => lo(a.rect) - lo(b.rect));
  const groups: Item[][] = [];
  let reach = -Infinity;
  for (const item of sorted) {
    if (groups.length === 0 || lo(item.rect) - reach >= gap) groups.push([]);
    groups.at(-1)?.push(item);
    reach = Math.max(reach, hi(item.rect));
  }
  return groups;
}

/** Most of a page's letters run to the left, as Hebrew's do: its first column is the right one. */
function leftward(items: readonly Item[]): boolean {
  const letters = items.flatMap((i) => i.lines).flatMap((l) => [...l.text]).filter((ch) => /\p{L}/u.test(ch));
  return letters.filter(runsLeft).length > letters.length / 2;
}

/** What the search for columns needs of a page's items; a page that runs to the left turned over, its first column left. */
export function placedIn(items: readonly Item[], body: number): (ColumnItem & { readonly of: Item })[] {
  const turned = leftward(items);
  return items.map((of) => {
    const [first] = of.lines;
    const rect = turned ? { ...of.rect, x0: -of.rect.x1, x1: -of.rect.x0 } : of.rect;
    return { of, rect, text: of.whole ? null : (first?.text ?? ""), size: first?.size ?? body, bold: first?.bold === true };
  });
}

/** The items in reading order, in parts that no paragraph runs across: each column its own, and what is between sets. */
export function readingParts(items: readonly Item[], body: number, known: readonly Columns[]): Item[][] {
  const sets = columnSets(placedIn(items, body), body, known);
  const placed = new Set(sets.flatMap((s) => s.columns.flat().map((f) => f.of)));
  let rest = items.filter((i) => !placed.has(i));
  const parts: Item[][] = [];
  for (const set of sets) {
    const over = rest.filter((i) => (i.rect.top + i.rect.bottom) / 2 < set.top);
    parts.push(over, ...set.columns.map((c) => c.map((f) => f.of)));
    rest = rest.filter((i) => !over.includes(i));
  }
  return [...parts, rest].filter((p) => p.length > 0).map((p) => readingOrder(p, body));
}

/** Recursive XY-cut: columns first, then bands; a region that splits neither way reads top to bottom. */
function readingOrder(items: readonly Item[], body: number, depth = 0): Item[] {
  if (items.length <= 1 || depth > 24) return [...items];
  const columns = cut(items, GUTTER_EM * body, true);
  if (columns.length > 1) return columns.flatMap((c) => readingOrder(c, body, depth + 1));
  const bands = cut(items, BAND_EM * body, false);
  if (bands.length > 1) return bands.flatMap((b) => readingOrder(b, body, depth + 1));
  return byRow(items, body);
}

/** Items top to bottom, and those on one baseline in the order they are read: tall letters do not put a word first. */
function byRow(items: readonly Item[], body: number): Item[] {
  const at = ({ rect, lines: [line] }: Item): number => (line === undefined || line.dir !== 0 ? rect.top + 0.8 * body : line.base);
  const rows: Item[][] = [];
  for (const i of [...items].sort((a, b) => at(a) - at(b))) {
    const row = rows.at(-1);
    if (row?.[0] !== undefined && at(i) - at(row[0]) <= 0.1 * body) row.push(i);
    else rows.push([i]);
  }
  return rows.flatMap((r) => r.sort((a, b) => (leftward(r) ? b.rect.x1 - a.rect.x1 : a.rect.x0 - b.rect.x0)));
}

/**
 * The usual distance between baselines for each font size: for each line, the nearest line of its size below it in the
 * same column, the median over the page. Margin notes and body lines interleave, so neighbours in page order mislead.
 */
export function pitches(lines: readonly LineInfo[]): Map<number, number> {
  const bySize = new Map<number, number[]>();
  const flat = lines.filter((l) => l.dir === 0);
  for (const a of flat) {
    let best = Infinity;
    for (const b of flat) {
      const d = b.base - a.base;
      const overlap = Math.min(a.rect.x1, b.rect.x1) - Math.max(a.rect.x0, b.rect.x0);
      if (b.size === a.size && overlap > 0 && d > 0.5 * a.size && d < best) best = d;
    }
    if (best < 2.5 * a.size) bySize.set(a.size, [...(bySize.get(a.size) ?? []), best]);
  }
  const out = new Map<number, number>();
  for (const [size, ds] of bySize)
    out.set(size, [...ds].sort((x, y) => x - y)[Math.floor(ds.length / 2)] ?? size * 1.2);
  return out;
}

/** Where a list item's text starts after its marker: continuation lines of a hanging indent start there. */
function textStart(line: LineInfo): number | null {
  const m = LIST_MARKER.exec(`${unquoted(line.text)} `);
  if (m === null) return null;
  const quotes = line.text.length - unquoted(line.text).length;
  const after = line.chars[quotes + m[0].replace(/\s/gu, "").length];
  return after === undefined ? null : after.c.rect.x0;
}

const along = (l: LineInfo): number =>
  l.dir === 0 ? l.base : l.dir === 90 ? -l.rect.x1 : l.rect.x0;

/**
 * A line that ends a sentence, a clause or a list item ("; and"), or stops well short of the block's right edge: the
 * next may start anew.
 */
const ends = (prev: LineInfo, right: number): boolean =>
  /(?:[.;:!?)"”’—–]|[;,] (?:and|or))$/u.test(prev.text.trim()) ||
  prev.rect.x1 < right - 2 * prev.size;

/** A line that fills its block and stops within a sentence, the next going on small: bold words may fill either. */
const within = (prev: LineInfo, cur: LineInfo, right: number): boolean =>
  /[\p{L}\p{N},]$/u.test(prev.text.trim()) && /^\p{Ll}/u.test(cur.text.trim()) && prev.rect.x1 >= right - 4 * prev.size;

/** The page's body column: its width and its usual size. */
export interface Column {
  readonly width: number;
  readonly body: number;
}

/** Centred capitals at body size, the first shorter than a wrapped line would fill: a contents' separate entries. */
const entries = (prev: LineInfo, cur: LineInfo, column: Column): boolean =>
  !prev.bold &&
  isCaps(prev.text) &&
  isCaps(cur.text) &&
  prev.size <= column.body &&
  prev.rect.x1 - prev.rect.x0 < 0.85 * column.width;

/** A contents entry's last line: dots up to its page number, after which the next entry starts. */
const ENTRY_END = /(?:\.\s*){4}(?:\d{1,4}|[ivxlc]+)$/u;

/** Whether a line goes on beside the large first letter of its block, whose text `first` begins, or back under it. */
function roundInitial(first: LineInfo, prev: LineInfo, cur: LineInfo, right: number): boolean {
  const foot = first.chars[0]?.initial?.foot;
  if (foot === undefined || prev.base > foot + 0.5 * prev.size) return false;
  return cur.base <= foot + 0.5 * cur.size || prev.rect.x1 >= right - 2 * prev.size;
}

function startsNewBlock(
  first: LineInfo,
  prev: LineInfo,
  cur: LineInfo,
  pitch: number,
  right: number,
  column: Column,
): boolean {
  if (prev.dir !== cur.dir || prev.invisible !== cur.invisible || ENTRY_END.test(prev.text.trim())) return true;
  if (Math.max(prev.size, cur.size) > 1.12 * Math.min(prev.size, cur.size)) return true;
  if (prev.bold !== cur.bold && !within(prev, cur, right)) return true;
  const em = 0.5 * cur.size;
  // Lines centred on one axis, a title's or a margin note's ("Aug. 7, 2023" over "[H.R. 4004]"), start no block by
  // where they start, and stack a little apart.
  const centre = (l: LineInfo): number => (l.rect.x0 + l.rect.x1) / 2;
  const centred =
    Math.abs(centre(cur) - centre(prev)) <= em && Math.abs(cur.rect.x0 - prev.rect.x0) > em;
  const step = along(cur) - along(prev);
  if (step > (centred ? 1.5 : 1.2) * pitch || step < -0.3 * pitch) return true;
  const hanging = textStart(prev);
  if (hanging !== null && Math.abs(cur.rect.x0 - hanging) <= 1.2 * em) return false;
  if (centred) return LIST_MARKER.test(`${unquoted(cur.text)} `) || entries(prev, cur, column);
  // An indented line after a full one is a hanging continuation, as in a contents entry; after a short one, a new
  // paragraph's first line. A line that starts further left after a short one starts anew too, as centred titles do.
  if (Math.abs(cur.rect.x0 - prev.rect.x0) > em) return !roundInitial(first, prev, cur, right) && ends(prev, right);
  return LIST_MARKER.test(`${unquoted(cur.text)} `) && ends(prev, right);
}

const overlaps = (a: LineInfo, b: LineInfo): boolean =>
  a.dir !== 0 || Math.min(a.rect.x1, b.rect.x1) - Math.max(a.rect.x0, b.rect.x0) > 0;

/**
 * The lines of a region in reading order, joined into blocks; a whole item is one block. A line joins the latest
 * block in its column, a few blocks back at most: margin notes set beside body lines alternate with them in order.
 */
export function paragraphs(
  ordered: readonly Item[],
  pitchOf: ReadonlyMap<number, number>,
  column: Column,
): LineInfo[][] {
  const blocks: { readonly lines: LineInfo[]; readonly whole: boolean }[] = [];
  for (const item of ordered) {
    const line = item.lines[0];
    if (item.whole || line === undefined) {
      if (item.lines.length > 0) blocks.push({ lines: [...item.lines], whole: true });
      continue;
    }
    const host = blocks.slice(-4).findLast((b) => {
      const last = b.lines.at(-1);
      return last !== undefined && overlaps(last, line);
    });
    const prev = host?.lines.at(-1);
    const pitch = pitchOf.get(line.size) ?? line.size * 1.2;
    const right = Math.max(line.rect.x1, ...(host?.lines ?? []).map((l) => l.rect.x1));
    if (
      host !== undefined &&
      !host.whole &&
      prev !== undefined &&
      !startsNewBlock(host.lines[0] ?? prev, prev, line, pitch, right, column)
    )
      host.lines.push(line);
    else blocks.push({ lines: [line], whole: false });
  }
  return blocks.map((b) => b.lines);
}
