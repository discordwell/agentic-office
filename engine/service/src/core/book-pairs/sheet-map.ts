// Where the rows and columns of a sheet stand in a newer version of it, blank ones with the filled ones round them, and
// which of them stand in another order. Of the ways to read the two versions, the one that leaves the least to tell is
// taken: a figure typed three rows further down is no row that moved.
import { MAX_COLS, MAX_ROWS } from "@agentic-office/types";
import type { SheetModel } from "../sml/index.ts";
import { lineMap, rising, SAME, type LineMap, type Reordered } from "./line-map.ts";
import { pairLines } from "./lines.ts";
import { FORMULA, rowLine, rowLines, type Line } from "./signs.ts";

export interface AxisMap extends LineMap {
  readonly reordered: readonly Reordered[];
  /** The same map read from the newer sheet to the older. */
  readonly inverse: () => AxisMap;
}
export interface SheetMap {
  readonly rows: AxisMap;
  readonly cols: AxisMap;
}

const unmoved = (isBlank: (n: number) => boolean, isBlankNow: (n: number) => boolean): AxisMap => ({ ...SAME, isBlank, reordered: [], inverse: () => unmoved(isBlankNow, isBlank) });
const UNMOVED: AxisMap = unmoved(() => false, () => false);
/** The map of a sheet none of whose lines went anywhere, where nobody asks which of them were blank. */
export const UNMOVED_SHEET: SheetMap = { rows: UNMOVED, cols: UNMOVED };

/** A sheet's filled lines, by number, along one axis. */
type Filled = ReadonlyMap<number, Line>;

/** Whether a blank line of the older sheet looks as one of the newer does: its cells' looks, and its size. */
type Alike = (old: number, now: number) => boolean;

/** Pairs the blank lines between known ones too, and lines that were written over where they stand. */
function filledIn(pairs: Map<number, number>, old: Filled, now: Filled, max: number, alike: Alike = () => true): AxisMap {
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
    inverse: () => axisMap(new Map(all.map(([a, b]) => [b, a])), now, old, new Set(all.filter(([a]) => stays === undefined || stays.has(a)).map(([, b]) => b))),
  };
}

/** Which of two versions is read as the older one: any one, but the same whichever the caller names first. */
function isLater(old: readonly Line[], now: readonly Line[]): boolean {
  if (old.length !== now.length) return old.length > now.length;
  for (const [k, a] of old.entries()) {
    const b = now[k];
    if (b === undefined) break;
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

/** What a whole line that is new or gone costs to tell, against 1 for a cell that differs. */
const LINE = 1.5;
/** What it takes to tell the newer sheet from the older one by these maps: cells that differ, and lines that moved. */
function costOf(old: readonly Line[], had: Filled, now: Filled, rows: AxisMap, cols: AxisMap, counts: ReadonlySet<number>): number {
  let cost = 0;
  const met = new Set<number>();
  for (const l of old) {
    const to = rows.to(l.n);
    const is = to === null ? undefined : now.get(to);
    if (is === undefined) {
      cost += to === null ? LINE : l.at.length;
      continue;
    }
    met.add(is.n);
    let [same, gone] = [0, 0];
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
    cost += Math.max(l.at.length - gone, is.at.length - added) - same;
  }
  for (const n of now.keys()) if (!met.has(n)) cost += LINE;
  return cost + tellingOf(rows, had, now) + tellingOf(cols, null, null);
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
  readonly size: number;
  /** How often each sign stands in it: with its row's number before it, where the rows are known. */
  readonly bag: ReadonlyMap<string, number>;
}
function colsIn(rows: readonly Line[], rowOf: ((n: number) => number | null) | null): Map<number, Col> {
  const out = new Map<number, { n: number; heading: string; size: number; bag: Map<string, number> }>();
  for (const l of rowOf === null ? rows : rows.slice(0, ROWS)) {
    const row = rowOf === null ? null : rowOf(l.n);
    if (rowOf !== null && row === null) continue;
    for (let k = 0; k < l.at.length; k++) {
      const [at, sign] = [l.at[k] ?? 0, l.signs[k] ?? ""];
      let col = out.get(at);
      if (col === undefined) out.set(at, (col = { n: at, heading: "", size: 0, bag: new Map() }));
      if (col.heading === "" && sign !== FORMULA) col.heading = sign;
      col.size++;
      const key = row === null ? sign : `${row} ${sign}`;
      col.bag.set(key, (col.bag.get(key) ?? 0) + 1);
    }
  }
  return out;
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

/** The share of an older sheet's cells found where they stood, from which on its columns are taken to be where they were. */
const FOUND = 0.95;

/** So many cells that differ where they stand are fewer than any lines that moved would take to tell. */
const IN_PLACE = 2;

/**
 * Whether all but a few cells stand where they stood, seen by the rows that a workbook shares with the one it was made
 * from: every way to read lines as moved takes more to tell then, so that none is looked for.
 */
function isInPlace(old: SheetModel, now: SheetModel): boolean {
  const [had, has] = [old.cells.rowNumbers(), now.cells.rowNumbers()];
  if (has.length < had.length) return false;
  let apart = 0;
  for (const [k, n] of had.entries()) {
    if (has[k] !== n) return false;
    if (old.cells.row(n) === now.cells.row(n)) continue;
    const [a, b] = [rowLine(old, n), rowLine(now, n)];
    if (a.at.length !== b.at.length || a.at.some((c, j) => c !== b.at[j]) || isOther(a, b, UNMOVED)) return false;
    apart += a.signs.filter((s, j) => s !== b.signs[j]).length;
    if (apart > IN_PLACE) return false;
  }
  // Rows under all the others are new ones, where none of those is another than it was.
  return had.length === has.length || (had.length > 0 && apart === 0);
}

export function mapSheets(old: SheetModel, now: SheetModel): SheetMap {
  if (old.cells !== now.cells && isInPlace(old, now)) {
    const blank = (s: SheetModel): AxisMap["isBlank"] => (n) => rowLine(s, n).at.length === 0;
    const blankCol = (s: SheetModel): AxisMap["isBlank"] => {
      let filled: Set<number> | null = null;
      return (c) => !(filled ??= new Set(rowLines(s).flatMap((l) => l.at))).has(c);
    };
    return { rows: unmoved(blank(old), blank(now)), cols: unmoved(blankCol(old), blankCol(now)) };
  }
  const [a, b] = [old, now].map((s) => (n: number): string => {
    const line = s.rows.get(n);
    return `${line?.size ?? ""} ${line?.hidden === true} ${line?.xf ?? ""} ${s.cells.row(n).map((c) => `${c.at.col}:${c.xf}`).join()}`;
  }) as [(n: number) => string, (n: number) => string];
  return mapLines(rowLines(old), old.cells === now.cells ? null : rowLines(now), (x, y) => a(x) === b(y));
}

/** `now` null: the sheets hold the same cells. The map is the same read from either of the two. */
function mapLines(old: readonly Line[], now: readonly Line[] | null, alike: Alike): SheetMap {
  if (now === null || !isLater(old, now)) return mapOneWay(old, now ?? old, alike);
  const { rows, cols } = mapOneWay(now, old, (x, y) => alike(y, x));
  return { rows: rows.inverse(), cols: cols.inverse() };
}

function mapOneWay(old: readonly Line[], now: readonly Line[], alike: Alike): SheetMap {
  const had = byNumber(old);
  const has = byNumber(now);
  const [cols, colsNow] = [old, now].map((lines) => {
    const out = new Set<number>();
    for (const l of lines) for (const at of l.at) out.add(at);
    return out;
  }) as [Set<number>, Set<number>];
  const still: SheetMap = { rows: unmoved((n) => !had.has(n), (n) => !has.has(n)), cols: unmoved((n) => !cols.has(n), (n) => !colsNow.has(n)) };
  if (old === now) return still;
  const cells = old.reduce((n, l) => n + l.at.length, 0);
  const counts = countingIn(old, now);
  let best: { cost: number; map: SheetMap } = { cost: Infinity, map: still };
  const offer = (read: SheetMap): void => {
    const map = apart(read, had, has);
    const cost = costOf(old, had, has, map.rows, map.cols, counts);
    if (cost < best.cost) best = { cost, map };
  };
  offer(still);
  if (best.cost === 0) return still;
  const byRows = (cols: AxisMap): AxisMap => {
    const pairs = pairLines(through(old, cols), ofOld(now, cols));
    const rows = filledIn(new Map(pairs), had, has, MAX_ROWS, alike);
    offer({ rows, cols });
    if (rows.reordered.length > 0) {
      const all = [...pairs].sort((a, b) => a[0] - b[0]);
      const keep = rising(all.map(([, to]) => to));
      offer({ rows: filledIn(new Map(all.filter((_, k) => keep.has(k))), had, has, MAX_ROWS, alike), cols });
    }
    return rows;
  };
  const rows = byRows(still.cols);
  // In a small sheet a few cells are a whole column, which then stands where none did.
  if (best.cost > Math.max(4, cells * (1 - FOUND)) || (best.cost > LINE && [...colsNow].some((n) => !cols.has(n)) && [...cols].some((n) => !colsNow.has(n))))
    for (const by of [rows, null]) {
      const cols = pairCols(old, now, by);
      if (!cols.same) byRows(cols);
    }
  return best.map;
}

/**
 * Whether a row in the place of another is another row and not that one changed: its first word is another one, and less
 * than half of what it held stands there.
 */
function isOther(a: Line, b: Line, cols: LineMap): boolean {
  const word = (l: Line): string | undefined => l.signs.find((s) => s.startsWith("t"));
  const typed = (l: Line): number => l.signs.filter((s) => s !== FORMULA).length;
  if (word(a) === undefined || word(b) === undefined || word(a) === word(b) || Math.min(typed(a), typed(b)) < 2) return false;
  const kept = a.at.filter((at, k) => { const j = b.at.indexOf(cols.to(at) ?? 0); return a.signs[k] !== FORMULA && j >= 0 && b.signs[j] === a.signs[k]; }).length;
  return kept < Math.max(typed(a), typed(b)) / 2;
}

/** The map without the rows that are no longer there though another stands in their place. */
function apart(map: SheetMap, old: Filled, now: Filled): SheetMap {
  const pairs = new Map<number, number>();
  let isApart = false;
  const last = Math.max(lastOf(old), lastOf(now));
  for (let n = 1; n <= last; n++) {
    const to = map.rows.to(n);
    if (to === null) continue;
    const [a, b] = [old.get(n), now.get(to)];
    const isGone = a !== undefined && b !== undefined && a !== b && isOther(a, b, map.cols);
    if (isGone) isApart = true;
    else pairs.set(n, to);
  }
  if (!isApart) return map;
  const by = (map.rows.to(last + 1) ?? last + 1) - last - 1;
  return { ...map, rows: axisMap(pairs, { end: last, isBlank: map.rows.isBlank }, { end: last + by, isBlank: (n) => !now.has(n) }) };
}
