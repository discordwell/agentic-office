// Where the rows and columns of a sheet stand in a newer version of it, blank ones with the filled ones round them, and
// which of them stand in another order. Of the ways to read the two versions, the one that leaves the least to tell is
// taken: a figure typed three rows further down is no row that moved.
import { MAX_COLS, MAX_ROWS } from "@agentic-office/types";
import type { SheetModel } from "../sml/index.ts";
import { lineMap, rising, SAME, type LineMap, type Reordered } from "./line-map.ts";
import { pairLines } from "./lines.ts";
import { beginAlike, FORMULA, heldLines, isReworded, lineAt, rowLines, signOf, type Line } from "./signs.ts";

export interface AxisMap extends LineMap {
  readonly reordered: readonly Reordered[];
  /** The same map read from the newer sheet to the older. */
  readonly inverse: () => AxisMap;
}
export interface SheetMap {
  readonly rows: AxisMap;
  readonly cols: AxisMap;
  /** Blocks of columns whose rows went elsewhere by themselves, and not as `rows` has it for the other columns. */
  readonly strips?: readonly Strip[];
  /** Every block of columns that a blank one parts from the others, where there are two and more: a row may be blank in one alone. */
  readonly blocks?: () => readonly Strip[];
}
export interface Span {
  readonly left: number;
  readonly right: number;
}
/** One of two lists side by side, as one that was sorted, or got a row, while the other stood still. */
export interface Strip {
  /** Its columns in each of the two sheets. */
  readonly old: Span;
  readonly now: Span;
  /** Where the rows went within these columns. */
  readonly rows: AxisMap;
}

export const isWithin = (x: Span, left: number, right: number = left): boolean => left >= x.left && right <= x.right;
/** Where the rows of some columns of the older sheet went. */
export const rowsOf = (map: SheetMap, left: number, right: number = left): AxisMap => map.blocks?.().find((x) => isWithin(x.old, left, right))?.rows ?? map.rows;
/** The same, of columns of the newer sheet. */
export const rowsOfNow = (map: SheetMap, left: number, right: number = left): AxisMap => map.blocks?.().find((x) => isWithin(x.now, left, right))?.rows ?? map.rows;
/** The map read from the newer sheet to the older. */
export const inverseMap = ({ rows, cols, strips, blocks }: SheetMap): SheetMap => {
  const back = (all: readonly Strip[]): readonly Strip[] => all.map((s) => ({ old: s.now, now: s.old, rows: s.rows.inverse() }));
  return { rows: rows.inverse(), cols: cols.inverse(), ...(strips === undefined ? {} : { strips: back(strips) }), ...(blocks === undefined ? {} : { blocks: once(() => back(blocks())) }) };
};
const once = <T>(make: () => T): (() => T) => { let made: { readonly is: T } | null = null; return () => (made ??= { is: make() }).is; };
/** The map of rows, with who says which of them are blank in each of the two sheets. */
export const blankBy = (rows: AxisMap, isBlank: (n: number) => boolean, isBlankNow: (n: number) => boolean): AxisMap => ({ ...rows, isBlank, inverse: () => blankBy(rows.inverse(), isBlankNow, isBlank) });

const unmoved = (isBlank: (n: number) => boolean, isBlankNow: (n: number) => boolean): AxisMap => ({ ...SAME, isBlank, reordered: [], inverse: () => unmoved(isBlankNow, isBlank) });
const UNMOVED: AxisMap = unmoved(() => false, () => false);
/** The map of a sheet none of whose lines went anywhere, where nobody asks which of them were blank. */
export const UNMOVED_SHEET: SheetMap = { rows: UNMOVED, cols: UNMOVED };

/** A sheet's filled lines, by number, along one axis. */
type Filled = ReadonlyMap<number, Line>;

/** Whether a blank line of the older sheet looks as one of the newer does: its cells' looks, and its size. */
type Alike = (old: number, now: number) => boolean;

/**
 * Pairs the blank lines between known ones too, and lines that were written over where they stand. Where there are more of
 * them in one of the two sheets, `by` says from which end they are taken to stand where they stood; left out, only blank
 * ones are.
 */
function filledIn(pairs: Map<number, number>, old: Filled, now: Filled, max: number, alike: Alike = () => true, by?: "top" | "bottom"): AxisMap {
  const byOld = [...pairs].sort((a, b) => a[0] - b[0]);
  const keep = rising(byOld.map(([, to]) => to));
  const kept = byOld.filter((_, k) => keep.has(k));
  const taken = new Set(pairs.values());
  let [oldEnd, newEnd] = [0, 0];
  for (const n of old.keys()) oldEnd = Math.max(oldEnd, n);
  for (const n of now.keys()) newEnd = Math.max(newEnd, n);
  // What stands under the last line known goes as far as that one's place, whichever line has it now.
  let [lastOld, lastNew] = [0, 0];
  for (const [from, to] of pairs) [lastOld, lastNew] = [Math.max(lastOld, from), Math.max(lastNew, to)];
  const past = lastNew - lastOld;
  oldEnd = Math.min(max, Math.max(oldEnd, newEnd - past));
  newEnd = oldEnd + past;
  const free = (from: number, to: number, isTaken: (n: number) => boolean): number[] => {
    const out: number[] = [];
    for (let n = from; n < to; n++) if (!isTaken(n)) out.push(n);
    return out;
  };
  const pair = (a: number | undefined, b: number | undefined): void => {
    if (a !== undefined && b !== undefined) pairs.set(a, b);
  };
  let [x, y] = [1, 1];
  for (const [i, j] of kept) {
    const [a, b] = [free(x, i, (n) => pairs.has(n)), free(y, j, (n) => taken.has(n))];
    [x, y] = [i + 1, j + 1];
    if (a.length === b.length) {
      for (const [k, n] of a.entries()) pair(n, b[k]);
      continue;
    }
    if (by !== undefined) {
      const less = Math.min(a.length, b.length);
      const [i, j] = by === "top" ? [0, 0] : [a.length - less, b.length - less];
      for (let k = 0; k < less; k++) pair(a[i + k], b[j + k]);
      continue;
    }
    const [p, q] = [(n: number | undefined) => n !== undefined && !old.has(n), (n: number | undefined) => n !== undefined && !now.has(n)];
    // The one that is new or gone among blank ones is known by the looks of the others, above it and under it.
    for (const isMet of [alike, () => true]) {
      while (p(a[0]) && q(b[0]) && isMet(a[0] ?? 0, b[0] ?? 0)) pair(a.shift(), b.shift());
      while (p(a.at(-1)) && q(b.at(-1)) && isMet(a.at(-1) ?? 0, b.at(-1) ?? 0)) pair(a.pop(), b.pop());
    }
    const [blankA, blankB] = [a.filter(p), b.filter(q)];
    for (const [k, n] of blankA.entries()) pair(n, blankB[k]);
  }
  // Under the last known line: rows written under a list stand where blank ones stood, and blank ones where its last did.
  const [a, b] = [free(x, oldEnd + 1, (n) => pairs.has(n)), free(y, newEnd + 1, (n) => taken.has(n))];
  const [wasFilled, isFilled] = [a.filter((n) => old.has(n)), b.filter((n) => now.has(n))];
  const over = wasFilled.length === isFilled.length && wasFilled.every((n, k) => n + past === isFilled[k]);
  const isFree = new Set(b);
  for (const n of a) if ((over || !old.has(n) || !now.has(n + past)) && isFree.has(n + past)) pair(n, n + past);
  return axisMap(pairs, { end: oldEnd, isBlank: (n) => !old.has(n) }, { end: newEnd, isBlank: (n) => !now.has(n) });
}

/** One sheet's lines along an axis: the last that the map tells of, and those with nothing on them. */
interface Side {
  readonly end: number;
  readonly isBlank: (n: number) => boolean;
}
function axisMap(pairs: ReadonlyMap<number, number>, old: Side, now: Side, kept?: ReadonlySet<number>): AxisMap {
  const all = [...pairs].sort((a, b) => a[0] - b[0]);
  const order = kept === undefined ? rising(all.map(([, to]) => to)) : null;
  const stays = order === null ? kept : new Set(all.filter((_, k) => order.has(k)).map(([n]) => n));
  const isInOrder = stays === undefined || stays.size === all.length;
  return {
    ...lineMap(pairs, isInOrder ? null : stays, old.end, now.end, old.isBlank),
    reordered: isInOrder ? [] : reorderedIn(all),
    inverse: once(() => axisMap(new Map(all.map(([a, b]) => [b, a])), now, old, new Set(all.filter(([a]) => stays === undefined || stays.has(a)).map(([, b]) => b)))),
  };
}

/** Which of two versions is read as the older one: any one, but the same whichever the caller names first. */
function isLater(old: readonly Line[], now: readonly Line[]): boolean {
  if (old.length !== now.length) return old.length > now.length;
  for (const [k, a] of old.entries()) {
    const b = now[k];
    if (b === undefined) break;
    if (a === b) continue;
    const [x, y] = [`${a.n} ${a.at.join()} ${a.signs.join("\u0001")}`, `${b.n} ${b.at.join()} ${b.signs.join("\u0001")}`];
    if (x !== y) return x > y;
  }
  return false;
}

/** The least runs of lines that hold only one another's places once what was taken out and put in is left aside. */
function reorderedIn(pairs: readonly (readonly [number, number])[]): Reordered[] {
  const byNew = [...pairs].sort((a, b) => a[1] - b[1]);
  const rank = new Map(byNew.map(([n], k) => [n, k]));
  const out: Reordered[] = [];
  let [start, far] = [0, -1];
  for (const [k, [n]] of pairs.entries()) {
    far = Math.max(far, rank.get(n) ?? 0);
    if (far > k) continue;
    if (k > start) out.push({ first: pairs[start]?.[0] ?? 0, last: n, to: byNew[start]?.[1] ?? 0 });
    start = k + 1;
  }
  return out;
}

type Pair = readonly [older: number, newer: number];
/** What it costs to tell a row that has a name of its own as gone and as new. */
const SPLIT = 3;
const COPIED = 1;
/** And the same of one of two lists side by side, whose rows may have gone by themselves. */
const TORN = 0.5;
/** The rows that begin with the same words in both sheets, which no other row of either begins with. */
function namesakes(old: readonly Line[], now: readonly Line[]): Pair[] {
  const by = (lines: readonly Line[]): Map<string, number | null> => {
    const out = new Map<string, number | null>();
    for (const l of lines) {
      const k = l.signs.findIndex((s) => s !== FORMULA);
      const sign = l.signs[k];
      if (sign?.startsWith("t") !== true) continue;
      const key = `${l.at[k] ?? 0} ${sign}`;
      out.set(key, out.has(key) ? null : l.n);
    }
    return out;
  };
  const has = by(now);
  return [...by(old)].flatMap(([key, a]) => { const b = has.get(key); return a === null || b == null ? [] : [[a, b] as const]; });
}

/** The columns that begin with the same words in both sheets, which no other column of either begins with. */
function sameHeadings(old: readonly Line[], now: readonly Line[]): Pair[] {
  const by = (lines: readonly Line[]): Map<string, number | null> => {
    const [met, all] = [new Set<number>(), filledCols(lines).size];
    const out = new Map<string, number | null>();
    for (const l of lines) {
      if (met.size === all) break;
      for (const [k, at] of l.at.entries()) {
        const sign = l.signs[k] ?? "";
        if (met.has(at)) continue;
        met.add(at);
        if (sign.startsWith("t")) out.set(sign, out.has(sign) ? null : at);
      }
    }
    return out;
  };
  const has = by(now);
  return [...by(old)].flatMap(([sign, a]) => { const b = has.get(sign); return a === null || b == null ? [] : [[a, b] as const]; });
}

/** What a whole line that is new or gone costs to tell, against 1 for a cell that differs. */
const LINE = 1.5;
/** What it takes to tell the newer sheet from the older one by these maps: cells that differ, and lines that moved. */
function costOf(old: readonly Line[], had: Filled, now: Filled, rows: AxisMap, cols: AxisMap, counts: ReadonlySet<number>, named: readonly Pair[] = []): number {
  let cost = 0;
  // A column that was blank, or is blank now, costs what a line does, or its cells where these are fewer.
  const [fOld, fNow] = [filledCols(old), colsFilled(now)];
  const isEmptied = (col: number): boolean => { const to = cols.to(col); return to !== null && !fNow.has(to); };
  const isWritten = (col: number): boolean => { const was = cols.from(col); return was !== null && !fOld.has(was); };
  const hasOwn = [...fOld].some(isEmptied) || [...fNow].some(isWritten);
  const own = new Map<string, number>();
  const count = (key: string): void => void own.set(key, (own.get(key) ?? 0) + 1);
  // One that is told to be gone, and new, though its name stands there.
  for (const [a, b] of named) {
    const [isGone, isNew] = [rows.to(a) === null, rows.from(b) === null];
    // Or of which the one that holds the rest of it goes for it, as where a row was copied under another name.
    if (rows.to(a) !== b && (isGone || isNew)) cost += isGone && isNew ? SPLIT : COPIED;
  }
  const met = new Set<number>();
  for (const l of old) {
    const to = rows.to(l.n);
    const is = to === null ? undefined : now.get(to);
    if (is === undefined) {
      // One that left a blank row, as the last of a list does, is gone as well.
      cost += to === null ? LINE : Math.min(LINE, l.at.length);
      continue;
    }
    met.add(is.n);
    let [same, gone] = [0, 0];
    let [emptied, written] = [0, 0];
    if (hasOwn) {
      for (const at of l.at) if (isEmptied(at)) { emptied++; count(`old ${at}`); }
      for (const at of is.at) if (isWritten(at)) { written++; count(`now ${at}`); }
    }
    // Another number in a column that only counts the rows says nothing of which row it is.
    for (const col of counts) {
      const [i, j] = [l.at.indexOf(col), is.at.indexOf(cols.to(col) ?? 0)];
      if (i >= 0 && j >= 0 && l.signs[i] !== is.signs[j]) same += 0.9;
    }
    if (cols.same) {
      let j = 0;
      for (let i = 0; i < l.at.length; i++) {
        while (j < is.at.length && (is.at[j] ?? 0) < (l.at[i] ?? 0)) j++;
        if (is.at[j] === l.at[i] && is.signs[j] === l.signs[i]) same++;
      }
    } else
      for (let i = 0; i < l.at.length; i++) {
        const col = cols.to(l.at[i] ?? 0);
        const j = col === null ? -1 : is.at.indexOf(col);
        if (col === null) gone++;
        else if (j >= 0 && is.signs[j] === l.signs[i]) same++;
      }
    const added = cols.same ? 0 : is.at.filter((c) => cols.from(c) === null).length;
    cost += Math.max(l.at.length - gone - emptied, is.at.length - added - written) - same;
  }
  for (const n of now.keys()) if (!met.has(n)) cost += LINE;
  for (const n of own.values()) cost += Math.min(LINE, n);
  return cost + tellingOf(rows, had, now);
}

/** The columns that count the rows in both sheets: each figure one more than the one above it. */
function countingIn(old: readonly Line[], now: readonly Line[]): Set<number> {
  const all = (lines: readonly Line[]): Set<number> => {
    const by = new Map<number, { last: number; n: number; steps: number }>();
    for (const l of lines)
      for (let k = 0; k < l.at.length; k++) {
        const sign = l.signs[k] ?? "";
        if (!sign.startsWith("n")) continue;
        const [at, n] = [l.at[k] ?? 0, Number(sign.slice(1))];
        const c = by.get(at);
        if (c === undefined) by.set(at, { last: n, n: 1, steps: 0 });
        else {
          c.n++;
          if (n === c.last + 1) c.steps++;
          c.last = n;
        }
      }
    return new Set([...by].filter(([, c]) => c.n > 2 && c.steps >= (c.n - 1) * 0.9).map(([at]) => at));
  };
  const [x, y] = [all(old), all(now)];
  return new Set([...x].filter((at) => y.has(at)));
}

/** Each place where lines went in or were taken out, a little less than a cell that differs; a block in another order. */
function tellingOf(map: AxisMap, old: Filled | null, now: Filled | null): number {
  if (map.same) return 0;
  const places = (line: (n: number) => number | null, end: number): number => {
    let [count, isIn] = [0, false];
    for (let n = 1; n <= end; n++) {
      const isGone = line(n) === null;
      if (isGone && !isIn) count++;
      isIn = isGone;
    }
    return count;
  };
  const last = (f: Filled | null): number => (f === null ? 400 : lastOf(f));
  return 0.9 * (places(map.to, last(old)) + places(map.from, last(now))) + 3 * map.reordered.length;
}
/** The same of the columns, of which `had` and `has` hold something in each sheet: each that is new or gone costs what a row does, and more where one of its heading is there. */
const tellingOfCols = (cols: AxisMap, had: ReadonlySet<number>, has: ReadonlySet<number>, named: readonly Pair[]): number =>
  cols.same
    ? 0
    : tellingOf(cols, null, null) + LINE * ([...had].filter((c) => cols.to(c) === null).length + [...has].filter((c) => cols.from(c) === null).length) + SPLIT * named.filter(([a, b]) => cols.to(a) === null && cols.from(b) === null).length;
const lastOf = (f: ReadonlyMap<number, unknown>): number => {
  let last = 0;
  for (const n of f.keys()) last = Math.max(last, n);
  return last;
};

const byNumber = (lines: readonly Line[]): Filled => new Map(lines.map((l) => [l.n, l]));

/** The lines with their cells at the places `cols` gives them, those of a column that is gone left out. */
const through = (lines: readonly Line[], cols: LineMap): Line[] =>
  cols.same
    ? [...lines]
    : lines.flatMap((l) => {
        const cells = l.at.flatMap((at, k) => { const to = cols.to(at); return to === null ? [] : [[to, l.signs[k] ?? ""] as const]; }).sort((a, b) => a[0] - b[0]);
        return cells.length === 0 ? [] : [{ n: l.n, at: cells.map(([to]) => to), signs: cells.map(([, sign]) => sign) }];
      });
const ofOld = (lines: readonly Line[], cols: LineMap): Line[] =>
  cols.same
    ? [...lines]
    : lines.flatMap((l) => {
        const keep = l.at.flatMap((at, k) => (cols.from(at) === null ? [] : [k]));
        return keep.length === 0 ? [] : [{ n: l.n, at: keep.map((k) => l.at[k] ?? 0), signs: keep.map((k) => l.signs[k] ?? "") }];
      });

/** Rows enough to tell a sheet's columns by, where its rows are known. */
const ROWS = 2_000;
/** From which likeness on a column is the same one, changed. */
const SAME_COLUMN = 0.5;
/** A sign that stands in more columns than this is not what a column is looked for by. */
const COMMON = 24;

interface Col {
  readonly n: number;
  /** Its first word or figure, which most often is its heading. */
  readonly heading: string;
  /** The row that stands in. */
  readonly top: number;
  readonly size: number;
  /** How often each sign stands in it: with its row's number before it, where the rows are known. */
  readonly bag: ReadonlyMap<string, number>;
}
function colsIn(rows: readonly Line[], rowOf: ((n: number) => number | null) | null): Map<number, Col> {
  const out = new Map<number, { n: number; heading: string; top: number; size: number; bag: Map<string, number> }>();
  for (const l of rowOf === null ? rows : rows.slice(0, ROWS)) {
    const row = rowOf === null ? null : rowOf(l.n);
    if (rowOf !== null && row === null) continue;
    for (let k = 0; k < l.at.length; k++) {
      const [at, sign] = [l.at[k] ?? 0, l.signs[k] ?? ""];
      let col = out.get(at);
      if (col === undefined) out.set(at, (col = { n: at, heading: "", top: 0, size: 0, bag: new Map() }));
      if (col.heading === "" && sign !== FORMULA) [col.heading, col.top] = [sign, l.n];
      col.size++;
      const key = row === null ? sign : `${row} ${sign}`;
      col.bag.set(key, (col.bag.get(key) ?? 0) + 1);
    }
  }
  return out;
}

/** The same of all rows, each column's bag made as it is asked for: that of a long sheet holds every text of it. */
function headsIn(rows: readonly Line[]): Map<number, Col> {
  const out = new Map<number, { heading: string; top: number; size: number }>();
  for (const l of rows)
    for (let k = 0; k < l.at.length; k++) {
      const at = l.at[k] ?? 0;
      let col = out.get(at);
      if (col === undefined) out.set(at, (col = { heading: "", top: 0, size: 0 }));
      if (col.heading === "" && l.signs[k] !== FORMULA) [col.heading, col.top] = [l.signs[k] ?? "", l.n];
      col.size++;
    }
  const bagOf = (n: number): ReadonlyMap<string, number> => {
    const bag = new Map<string, number>();
    for (const l of rows) {
      const sign = l.signs[l.at.indexOf(n)];
      if (sign !== undefined) bag.set(sign, (bag.get(sign) ?? 0) + 1);
    }
    return bag;
  };
  return new Map([...out].map(([n, { heading, top, size }]) => {
    const bag = once(() => bagOf(n));
    return [n, { n, heading, top, size, get bag() { return bag(); } }] as const;
  }));
}

/** The columns by what stands in them: by row where the rows are known, else by how often each thing does. */
function pairCols(old: readonly Line[], now: readonly Line[], rows: LineMap | null): AxisMap {
  const [had, has] = [colsIn(old, rows === null ? null : (n) => rows.to(n)), colsIn(now, rows === null ? null : (n) => n)];
  const having = new Map<string, number[]>();
  const add = (key: string, n: number): void => {
    const list = having.get(key);
    if (list === undefined) having.set(key, [n]);
    else if (list.length <= COMMON) list.push(n);
  };
  for (const c of has.values()) {
    add(`heading ${c.heading}`, c.n);
    for (const key of c.bag.keys()) add(key, c.n);
  }
  const likes: { a: number; b: number; s: number }[] = [];
  for (const x of had.values()) {
    const near = new Set([x.n]);
    for (const key of [`heading ${x.heading}`, ...x.bag.keys()]) {
      const list = having.get(key);
      if (list !== undefined && list.length <= COMMON) for (const n of list) near.add(n);
    }
    for (const n of near) {
      const y = has.get(n);
      if (y === undefined) continue;
      let both = 0;
      for (const [key, times] of x.bag) both += Math.min(times, y.bag.get(key) ?? 0);
      // Of two as much alike, the one in the same place.
      const s = 0.6 * (both / Math.max(x.size, y.size)) + (x.heading !== "" && x.heading === y.heading ? 0.4 : 0) + (x.n === y.n ? 0.001 : 0);
      if (s >= SAME_COLUMN) likes.push({ a: x.n, b: y.n, s });
    }
  }
  const pairs = new Map<number, number>();
  const taken = new Set<number>();
  for (const { a, b } of likes.sort((x, y) => y.s - x.s || Math.abs(x.a - x.b) - Math.abs(y.a - y.b)))
    if (!pairs.has(a) && !taken.has(b)) {
      pairs.set(a, b);
      taken.add(b);
    }
  const lines = (of: ReadonlyMap<number, Col>): Filled => new Map([...of.keys()].map((n) => [n, { n, at: [], signs: [] }]));
  return filledIn(pairs, lines(had), lines(has), MAX_COLS);
}

/**
 * Whether the column in the place of another is another one: under another heading, or with none and another cell, and
 * nothing of what stood there is left.
 */
function isOtherCol(x: Col, y: Col): boolean {
  const isText = (c: Col): boolean => c.heading.startsWith("t");
  if (x.heading === "" || y.heading === "" || x.heading === y.heading || !(isText(x) || isText(y))) return false;
  // Two headings with next to nothing under them, and one cell that was typed over, may be one that was worded anew.
  if (isText(x) && isText(y) ? Math.max(x.size, y.size) < 3 || isReworded(x.heading, y.heading) : x.top === y.top) return false;
  let both = 0;
  for (const [sign, n] of x.bag) if (sign !== FORMULA) both += Math.min(n, y.bag.get(sign) ?? 0);
  // Two columns of formulas may be one: only what was typed in them tells.
  const isTyped = (c: Col): boolean => (c.bag.get(FORMULA) ?? 0) * 2 <= c.size;
  return both === 0 && isTyped(x) && isTyped(y);
}
/** The columns of the older sheet in whose place a map has another. */
const othersBy = (cols: LineMap, had: ReadonlyMap<number, Col>, has: ReadonlyMap<number, Col>): number[] =>
  [...had.values()].flatMap((x) => { const y = has.get(cols.to(x.n) ?? 0); return y !== undefined && isOtherCol(x, y) ? [x.n] : []; });

/** The map without the columns in whose place another stands. */
function withoutOthers(cols: AxisMap, had: ReadonlyMap<number, Col>, has: ReadonlyMap<number, Col>): AxisMap {
  const gone = new Set(othersBy(cols, had, has));
  if (gone.size === 0) return cols;
  const end = Math.max(0, ...had.keys(), ...has.keys());
  const pairs = new Map(Array.from({ length: end }, (_, k) => k + 1).flatMap((n) => { const to = cols.to(n); return to === null || gone.has(n) ? [] : [[n, to] as const]; }));
  return axisMap(pairs, { end, isBlank: (n) => !had.has(n) }, { end: cols.to(end + 1) === null ? end : (cols.to(end + 1) ?? end + 1) - 1, isBlank: (n) => !has.has(n) });
}

/** The share of an older sheet's cells found where they stood, from which on its columns are taken to be where they were. */
const FOUND = 0.95;

/** So few cells that it takes no time to read them twice more. */
const SMALL = 20_000;

export function mapSheets(old: SheetModel, now: SheetModel): SheetMap {
  const [a, b] = [old, now].map((s) => (n: number): string => {
    const line = s.rows.get(n);
    return `${line?.size ?? ""} ${line?.hidden === true} ${line?.xf ?? ""} ${s.cells.row(n).map((c) => `${c.at.col}:${c.xf}`).join()}`;
  }) as [(n: number) => string, (n: number) => string];
  return mapLines(rowLines(old), old.cells === now.cells ? null : rowLines(now), (x, y) => a(x) === b(y));
}

/** Where a program that put lines in and took lines out itself says each went; null for one it took out. */
export interface KnownMoves {
  readonly row: (n: number) => number | null;
  readonly col: (n: number) => number | null;
  /** From this row, and this column, on they all go as far. */
  readonly past: { readonly row: number; readonly col: number };
}
/** The map of two sheets by what a program did to the one, not by what stands in them. */
export function mapKnown(old: SheetModel, now: SheetModel, by: KnownMoves): SheetMap {
  const [had, has] = [heldLines(old), heldLines(now)];
  const axis = (at: (n: number) => number | null, past: number, last: number, is: number, isBlank: (n: number) => boolean, isBlankNow: (n: number) => boolean, max: number): AxisMap => {
    const far = (at(past) ?? past) - past;
    const end = Math.min(max, Math.max(last, is - far, past));
    const pairs = new Map<number, number>();
    for (let n = 1; n <= end; n++) { const to = at(n); if (to !== null) pairs.set(n, to); }
    return axisMap(pairs, { end, isBlank }, { end: end + far, isBlank: isBlankNow });
  };
  const isBlankIn = (s: SheetModel) => (n: number): boolean => n > MAX_ROWS || !s.cells.row(n).some((c) => signOf(c) !== "");
  const lastOf = (cols: ReadonlySet<number>): number => [...cols].reduce((a, b) => Math.max(a, b), 0);
  const cols = axis(by.col, by.past.col, lastOf(had.cols), lastOf(has.cols), (n) => !had.cols.has(n), (n) => !has.cols.has(n), MAX_COLS);
  const map = { rows: axis(by.row, by.past.row, had.last, has.last, isBlankIn(old), isBlankIn(now), MAX_ROWS), cols };
  const isGone = (n: number, to: number): boolean => {
    if (old.cells === now.cells || beginAlike(old, n, now, to)) return false;
    const [a, b] = [lineAt(old, n), lineAt(now, to)];
    return a !== undefined && b !== undefined && isOther(a, b, cols, had.cols, has.cols);
  };
  return withoutGone(map, Math.max(had.last, has.last), isGone, isBlankIn(now));
}

/** `now` null: the sheets hold the same cells. The map is the same read from either of the two. */
export function mapLines(old: readonly Line[], now: readonly Line[] | null, alike: Alike = () => true): SheetMap {
  if (now === null) return stillOf(old, old);
  if (isEdited(old, now)) { const still = stillOf(old, now); return { ...still, blocks: once(() => blocksBy(still, old, now)) }; }
  if (!isLater(old, now)) return mapOneWay(old, now, alike);
  return inverseMap(mapOneWay(now, old, (x, y) => alike(y, x)));
}

/** Columns that follow one another, as runs. */
function runsIn(cols: Iterable<number>): { left: number; right: number }[] {
  const out: { left: number; right: number }[] = [];
  for (const c of [...cols].sort((a, b) => a - b)) {
    const last = out.at(-1);
    if (last !== undefined && last.right === c - 1) last.right = c;
    else out.push({ left: c, right: c });
  }
  return out;
}
/**
 * The ways to part a sheet's columns into blocks, by those that hold something in each of the two versions: where a column
 * is blank in both, and where it is so in one of them, as when somebody wrote between two lists. What stands there then is
 * of the list before it.
 */
function blocksOf(old: ReadonlySet<number>, now: ReadonlySet<number>): (readonly Span[])[] {
  const wide = runsIn(new Set([...old, ...now]));
  const narrow = wide.flatMap((run) => {
    const own = runsIn([...old].filter((c) => now.has(c) && isWithin(run, c)));
    return own.length < 2 ? [run] : own.map((x, k) => ({ left: k === 0 ? run.left : x.left, right: (own[k + 1]?.left ?? run.right + 1) - 1 }));
  });
  return [wide, ...(narrow.length > wide.length ? [narrow] : [])].filter((blocks) => blocks.length > 1);
}

/** The lines with their cells in some columns alone. */
const linesIn = (lines: readonly Line[], span: Span): Line[] =>
  lines.flatMap((l) => {
    const keep = l.at.flatMap((at, k) => (isWithin(span, at) ? [k] : []));
    return keep.length === 0 ? [] : [{ n: l.n, at: keep.map((k) => l.at[k] ?? 0), signs: keep.map((k) => l.signs[k] ?? "") }];
  });
const FILLED_NOW = new WeakMap<Filled, ReadonlySet<number>>();
function colsFilled(lines: Filled): ReadonlySet<number> {
  const known = FILLED_NOW.get(lines);
  if (known !== undefined) return known;
  const out = filledCols([...lines.values()]);
  FILLED_NOW.set(lines, out);
  return out;
}
const FILLED = new WeakMap<readonly Line[], ReadonlySet<number>>();
function filledCols(lines: readonly Line[]): ReadonlySet<number> {
  const known = FILLED.get(lines);
  if (known !== undefined) return known;
  const out = new Set<number>();
  for (const l of lines) for (const at of l.at) out.add(at);
  FILLED.set(lines, out);
  return out;
}
/** The columns that hold something in the older sheet, at the places `cols` gives them, and those that the newer one has besides. */
const filledBoth = (old: readonly Line[], now: ReadonlySet<number>, cols: LineMap): Set<number> => new Set([...filledCols(old)].flatMap((c) => cols.to(c) ?? []).concat([...now].filter((c) => cols.from(c) === null)));
/** Where some columns of the newer sheet stood in the older. */
const spanBefore = (now: Span, cols: LineMap): Span => {
  const was = Array.from({ length: now.right - now.left + 1 }, (_, k) => cols.from(now.left + k)).filter((c) => c !== null);
  return { left: was.reduce((a, b) => Math.min(a, b), MAX_COLS), right: was.reduce((a, b) => Math.max(a, b), 0) };
};
/** Where the blocks of the newer sheet stood in the older, each with the columns right beside it that are gone; `filled`: those that held something. */
function spansBefore(blocks: readonly Span[], cols: LineMap, filled: ReadonlySet<number>): Span[] {
  const isGone = (c: number): boolean => filled.has(c) && cols.to(c) === null;
  let past = 0;
  return blocks.map((span) => {
    let { left, right } = spanBefore(span, cols);
    if (right === 0) return { left, right };
    while (left - 1 > past && isGone(left - 1)) left--;
    while (isGone(right + 1)) right++;
    past = right;
    return { left, right };
  });
}
/** Whether every line begins with words of its own at one place: a list whose rows are known by their names. */
function hasNames(lines: readonly Line[]): boolean {
  const first = lines[0]?.at[0];
  const names = new Set<string>();
  for (const l of lines) {
    const [name] = l.signs;
    if (l.at[0] !== first || name?.startsWith("t") !== true) return false;
    names.add(name);
  }
  return lines.length > 1 && names.size === lines.length;
}
/** The blocks of a sheet all of whose rows went as `map` has them. */
function blocksBy({ rows, cols }: SheetMap, old: readonly Line[], now: readonly Line[]): readonly Strip[] {
  const filled = filledCols(now);
  const [blocks] = cols.reordered.length > 0 ? [] : blocksOf(filledBoth(old, filled, cols), filled);
  const before = spansBefore(blocks ?? [], cols, filledCols(old));
  return (blocks ?? []).map((span, k) => {
    const was = before[k] ?? spanBefore(span, cols);
    const [had, has] = [once(() => byNumber(linesIn(old, was))), once(() => byNumber(linesIn(now, span)))];
    return { old: was, now: span, rows: blankBy(rows, (n) => !had().has(n), (n) => !has().has(n)) };
  });
}

/** What a map saves in telling before it is taken for one that leaves a block of columns where it stood. */
const SAVED = 1;
/** The lines that a map says are gone, or new, and in how many places they are. */
function goneBy(rows: AxisMap, old: Filled, now: Filled): { readonly old: ReadonlySet<number>; readonly now: ReadonlySet<number> } {
  return { old: new Set([...old.keys()].filter((n) => rows.to(n) === null)), now: new Set([...now.keys()].filter((n) => rows.from(n) === null)) };
}
const placesIn = (lines: ReadonlySet<number>): number => [...lines].filter((n) => !lines.has(n - 1)).length;

/**
 * The maps by which some blocks of columns went by themselves, where the rows of the others went as one of `commons` has
 * them, and what the best of them leaves to tell; null for none. `telling`: what the columns cost.
 */
function byBlocks(old: readonly Line[], now: readonly Line[], spans: readonly Span[], commons: readonly AxisMap[], cols: AxisMap, telling: number, filledOld: ReadonlySet<number>, isSmall: boolean): { readonly cost: number; readonly map: SheetMap } | null {
  const [hadAll, hasAll] = [byNumber(old), byNumber(now)];
  const before = spansBefore(spans, cols, filledOld);
  const blocks = spans.map((span, k) => {
    const [a, b] = [linesIn(old, span), linesIn(now, span)];
    const [had, has] = [byNumber(a), byNumber(b)];
    const counts = countingIn(a, b);
    // Where somebody wrote in blank columns, or emptied some, no row went anywhere for that.
    const isWritten = a.length === 0 || b.length === 0;
    return {
      a, had, has, counts, span, was: before[k] ?? spanBefore(span, cols), isNamed: hasNames(a),
      written: isWritten ? [...a, ...b].reduce((n, l) => n + l.at.length, 0) : null,
      own: once(() => apart({ rows: filledIn(new Map(pairLines(a, b)), had, has, MAX_ROWS), cols: UNMOVED }, had, has).rows),
    };
  });
  let best: { readonly cost: number; readonly map: SheetMap } | null = null;
  const all = isSmall ? [...commons, ...blocks.flatMap((x) => (x.written === null && !x.own().same ? [x.own()] : []))] : commons;
  for (const common of all) {
    const lines = goneBy(common, hadAll, hasAll);
    const read = blocks.map(({ a, had, has, counts, span, was, written, own, isNamed }): { x: Strip; cost: number; hasMoved: boolean } => {
      const still: Strip = { old: was, now: span, rows: blankBy(common, (n) => !had.has(n), (n) => !has.has(n)) };
      if (written !== null) return { x: still, cost: written, hasMoved: false };
      // What the common way of the rows tells is told once.
      const by = goneBy(common, had, has);
      const here = isNamed ? apart({ rows: common, cols: UNMOVED }, had, has).rows : common;
      const stood = costOf(a, had, has, here, UNMOVED, counts) - (common.same ? 0 : tellingOf(common, had, has) + LINE * (by.old.size + by.now.size));
      if (stood > SAVED) {
        const rows = own();
        const mine = goneBy(rows, had, has);
        const [both, bothNow] = [new Set([...mine.old].filter((n) => by.old.has(n))), new Set([...mine.now].filter((n) => by.now.has(n)))];
        const went = costOf(a, had, has, rows, UNMOVED, counts) - LINE * (both.size + bothNow.size) - 0.9 * (placesIn(both) + placesIn(bothNow));
        if (!(rows.same && common.same) && went + SAVED <= stood) return { x: { ...still, rows }, cost: went, hasMoved: true };
      }
      return { x: here === common ? still : { ...still, rows: here }, cost: stood, hasMoved: here !== common };
    });
    // Blocks beside each other whose rows went the same way are one list with a blank column in it.
    const joined: typeof read = [];
    for (const [k, own] of read.entries()) {
      const last = joined.at(-1);
      const block = blocks[k];
      /** What it leaves to tell of a block that its rows went as those of `others`: a line that is gone or new in these too is told with them. */
      const byOther = (b: (typeof blocks)[number] | undefined, rows: AxisMap, others: typeof blocks): number => {
        if (b === undefined || b.written !== null) return Infinity;
        const by = goneBy(rows, b.had, b.has);
        const told = [...by.old].filter((n) => others.some((o) => o.had.has(n))).length + [...by.now].filter((n) => others.some((o) => o.has.has(n))).length;
        return costOf(b.a, b.had, b.has, rows, UNMOVED, b.counts) - tellingOf(rows, b.had, b.has) - LINE * told;
      };
      const before = last === undefined ? [] : blocks.slice(0, k).filter((b) => isWithin(last.x.now, b.span.left));
      const isAfter = last !== undefined && last.hasMoved && byOther(block, last.x.rows, before) <= own.cost - (own.hasMoved ? 0 : SAVED);
      const isBefore = last !== undefined && !isAfter && own.hasMoved && block !== undefined && before.every((b) => byOther(b, own.x.rows, [block]) <= last.cost - (last.hasMoved ? 0 : SAVED));
      if (last === undefined || block === undefined || !(isAfter || isBefore)) {
        joined.push(own);
        continue;
      }
      const all = blocks.filter((b) => isWithin(last.x.now, b.span.left) || b === block);
      const rows = blankBy((isAfter ? last : own).x.rows, (n) => !all.some((b) => b.had.has(n)), (n) => !all.some((b) => b.has.has(n)));
      const cost = isAfter ? last.cost + byOther(block, last.x.rows, before) : own.cost + all.reduce((n, b) => (b === block ? n : n + byOther(b, own.x.rows, [block])), 0);
      joined[joined.length - 1] = { x: { old: { left: last.x.old.left, right: own.x.old.right }, now: { left: last.x.now.left, right: own.x.now.right }, rows }, cost, hasMoved: true };
    }
    const cost = joined.reduce((n, r) => n + r.cost, telling + tellingOf(common, hadAll, hasAll) + LINE * (lines.old.size + lines.now.size));
    const [only] = joined;
    // All of them together are the sheet.
    if (joined.length === 1 && only?.hasMoved === true) {
      if (best === null || cost < best.cost) best = { cost, map: { rows: only.x.rows, cols } };
      continue;
    }
    const strips = joined.flatMap((r) => (r.hasMoved ? [r.x] : []));
    if (strips.length > 0 && (best === null || cost < best.cost)) best = { cost, map: { rows: common, cols, strips, blocks: () => joined.map((r) => r.x) } };
  }
  return best;
}

/** So many rows differ at most in a long sheet that somebody typed in, and it has so many at least. */
const TYPED = 8;
const MANY = 200;
/** Whether a few rows of a long sheet hold other things where they stand, and most of what they held: nothing moved. */
function isEdited(old: readonly Line[], now: readonly Line[]): boolean {
  if (old.length !== now.length || old.length < MANY) return false;
  let apart = 0;
  for (const [k, a] of old.entries()) {
    const b = now[k];
    if (a === b) continue;
    if (b === undefined || a.n !== b.n) return false;
    const same = a.at.filter((at, i) => { const j = b.at.indexOf(at); return j >= 0 && a.signs[i] === b.signs[j]; }).length;
    if (same === a.at.length && same === b.at.length) continue;
    if (++apart > TYPED || same * 2 <= Math.max(a.at.length, b.at.length)) return false;
  }
  return true;
}
/** The map of two versions of a sheet in which every line stands where it stood. */
function stillOf(old: readonly Line[], now: readonly Line[]): SheetMap {
  const filled = (lines: readonly Line[], of: (l: Line) => readonly number[]): (() => ReadonlySet<number>) => {
    let made: Set<number> | null = null;
    return () => (made ??= new Set(lines.flatMap(of)));
  };
  const axis = (of: (l: Line) => readonly number[]): AxisMap => {
    const [had, has] = [filled(old, of), filled(now, of)];
    return unmoved((n) => !had().has(n), (n) => !has().has(n));
  };
  return { rows: axis((l) => [l.n]), cols: axis((l) => l.at) };
}

function mapOneWay(old: readonly Line[], now: readonly Line[], alike: Alike): SheetMap {
  const had = byNumber(old);
  const has = byNumber(now);
  const [cols, colsNow] = [filledCols(old), filledCols(now)];
  const still: SheetMap = { rows: unmoved((n) => !had.has(n), (n) => !has.has(n)), cols: unmoved((n) => !cols.has(n), (n) => !colsNow.has(n)) };
  const cells = old.reduce((n, l) => n + l.at.length, 0);
  const [counts, named, headed] = [countingIn(old, now), namesakes(old, now), sameHeadings(old, now)];
  const [hadCols, hasCols] = [headsIn(old), headsIn(now)];
  let best: { cost: number; map: SheetMap } = { cost: Infinity, map: still };
  /** The best way of the rows by each way of the columns. */
  const byCols = new Map<AxisMap, { readonly cost: number; readonly rows: AxisMap }>();
  const offer = (read: SheetMap): void => {
    const map = apart(read, had, has);
    const cost = costOf(old, had, has, map.rows, map.cols, counts, named) + tellingOfCols(map.cols, cols, colsNow, headed) + SPLIT * othersBy(map.cols, hadCols, hasCols).length;
    if (cost < best.cost) best = { cost, map };
    if (!map.rows.same && cost < (byCols.get(read.cols)?.cost ?? Infinity)) byCols.set(read.cols, { cost, rows: map.rows });
  };
  offer(still);
  /** `map` with its blocks; one of these may have another row in the place of one, though the rest of the row is what it was. */
  const parted = (map: SheetMap): SheetMap => {
    if (map.blocks !== undefined) return map;
    const blocks = once(() => blocksBy(map, old, now));
    if (map.rows.same && map.cols.same && best.cost < 2) return { ...map, blocks };
    const all = blocks().map((x) => {
      const [a, b] = [linesIn(through(old, map.cols), x.now), linesIn(ofOld(now, map.cols), x.now)];
      const { rows } = hasNames(a) ? apart({ rows: x.rows, cols: UNMOVED }, byNumber(a), byNumber(b)) : x;
      return rows === x.rows ? x : { ...x, rows };
    });
    const strips = all.filter((x, k) => x !== blocks()[k]);
    return { ...map, ...(strips.length === 0 ? {} : { strips }), blocks: () => all };
  };
  if (best.cost === 0) return parted(still);
  const byRows = (cols: AxisMap): AxisMap => {
    const pairs = pairLines(through(old, cols), ofOld(now, cols));
    const rows = filledIn(new Map(pairs), had, has, MAX_ROWS, alike);
    offer({ rows, cols });
    const isUneven = [...had.keys()].some((n) => rows.to(n) === null) && [...has.keys()].some((n) => rows.from(n) === null);
    if (isUneven) for (const by of ["top", "bottom"] as const) offer({ rows: filledIn(new Map(pairs), had, has, MAX_ROWS, alike, by), cols });
    if (rows.reordered.length > 0) {
      const all = [...pairs].sort((a, b) => a[0] - b[0]);
      const keep = rising(all.map(([, to]) => to));
      offer({ rows: filledIn(new Map(all.filter((_, k) => keep.has(k))), had, has, MAX_ROWS, alike), cols });
    }
    return rows;
  };
  const rows = byRows(still.cols);
  const tried = [still.cols];
  const other = withoutOthers(still.cols, hadCols, hasCols);
  if (other !== still.cols) {
    byRows(other);
    tried.push(other);
  }
  // Of a small sheet every reading is tried; in a large one a column that went elsewhere leaves half of its rows apart.
  if (best.cost > (cells < SMALL ? 1 : Math.min(cells * (1 - FOUND), Math.min(had.size, has.size) / 2)))
    for (const by of [rows, null]) {
      const cols = pairCols(old, now, by);
      if (cols.same) continue;
      // Of those that moved up one may have gone while another came in its place.
      for (const way of new Set([cols, withoutOthers(cols, hadCols, hasCols)])) {
        byRows(way);
        if (way.reordered.length === 0) tried.push(way);
      }
    }
  for (const by of tried) {
    const [a, b] = [through(old, by), ofOld(now, by)];
    // A column that is new in one of them is of the block that it was put into.
    for (const blocks of blocksOf(filledBoth(old, colsNow, by), colsNow)) {
      const names = blocks.map((span) => ({ span, pairs: namesakes(linesIn(a, span), linesIn(b, span)) }));
      /** What it costs that a map tells rows of a block as others than those of their names. */
      const torn = (map: SheetMap): number => TORN * names.reduce((n, { span, pairs }) => { const rows = map.strips?.find((s) => isWithin(s.now, span.left))?.rows ?? map.rows; return n + pairs.filter(([x, y]) => rows.to(x) !== y).length; }, 0);
      const common = byCols.get(by);
      const is = byBlocks(a, b, blocks, [still.rows, ...(common === undefined ? [] : [common.rows])], by, tellingOfCols(by, cols, colsNow, headed) + SPLIT * othersBy(by, hadCols, hasCols).length, cols, cells < SMALL);
      // Where every block went the same way the rows did, that is less to tell.
      if (is !== null && is.cost + SAVED + torn(is.map) <= best.cost + torn(best.map)) best = is;
    }
  }
  return parted(best.map);
}

/**
 * Whether a row in the place of another is another row and not that one changed: its first word is another one, and less
 * than half of what it held stands there.
 */
function isOther(a: Line, b: Line, cols: LineMap, inOld: ReadonlySet<number>, inNow: ReadonlySet<number>): boolean {
  const word = (l: Line): string | undefined => l.signs.find((s) => s.startsWith("t"));
  // What stands in a column that the other sheet has not, or has blank, says nothing of which row it is.
  const typed = (l: Line): number => l.signs.filter((s, k) => { const at = l.at[k] ?? 0; return s !== FORMULA && (l === a ? inNow.has(cols.to(at) ?? 0) : inOld.has(cols.from(at) ?? 0)); }).length;
  const [x, y] = [word(a), word(b)];
  if (x === undefined || y === undefined || x === y || Math.min(typed(a), typed(b)) < 2 || isReworded(x, y)) return false;
  // Its name stands where it stood, though something was written before it.
  if (b.signs[b.at.indexOf(cols.to(a.at[a.signs.indexOf(x)] ?? 0) ?? 0)] === x) return false;
  const kept = a.at.filter((at, k) => { const j = b.at.indexOf(cols.to(at) ?? 0); return a.signs[k] !== FORMULA && j >= 0 && b.signs[j] === a.signs[k]; }).length;
  // One of which all still stands, with more beside it, is that row.
  return kept < Math.min(typed(a), typed(b)) && kept < Math.max(typed(a), typed(b)) / 2;
}

/** The map without the rows that are no longer there though another stands in their place. */
function apart(map: SheetMap, old: Filled, now: Filled): SheetMap {
  const [inOld, inNow] = [colsFilled(old), colsFilled(now)];
  const isGone = (n: number, to: number): boolean => {
    const [a, b] = [old.get(n), now.get(to)];
    return a !== undefined && b !== undefined && a !== b && isOther(a, b, map.cols, inOld, inNow);
  };
  return withoutGone(map, Math.max(lastOf(old), lastOf(now)), isGone, (n) => !now.has(n));
}

/** The map without the rows that `isGone` tells of. `last`: the last row that holds something in either sheet. */
function withoutGone(map: SheetMap, last: number, isGone: (n: number, to: number) => boolean, isBlankNow: (n: number) => boolean): SheetMap {
  const pairs = new Map<number, number>();
  let isApart = false;
  for (let n = 1; n <= last; n++) {
    const to = map.rows.to(n);
    if (to === null) continue;
    if (isGone(n, to)) isApart = true;
    else pairs.set(n, to);
  }
  if (!isApart) return map;
  const by = (map.rows.to(last + 1) ?? last + 1) - last - 1;
  return { ...map, rows: axisMap(pairs, { end: last, isBlank: map.rows.isBlank }, { end: last + by, isBlank: isBlankNow }) };
}
