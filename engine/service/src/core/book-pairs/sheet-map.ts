// Where the rows and columns of a sheet stand in a newer version of it, blank ones with the filled ones round them, and
// which of them stand in another order. Of the ways to read the two versions, the one that leaves the least to tell is
// taken: a figure typed three rows further down is no row that moved.
import { MAX_COLS, MAX_ROWS } from "@agentic-office/types";
import type { SheetModel } from "../sml/index.ts";
import { lineMap, rising, SAME, type LineMap, type Reordered } from "./line-map.ts";
import { pairLines } from "./lines.ts";
import { FORMULA, rowLines, type Line } from "./signs.ts";

export interface AxisMap extends LineMap {
  readonly reordered: readonly Reordered[];
}
export interface SheetMap {
  readonly rows: AxisMap;
  readonly cols: AxisMap;
}

const UNMOVED: AxisMap = { ...SAME, reordered: [] };
export const UNMOVED_SHEET: SheetMap = { rows: UNMOVED, cols: UNMOVED };

/** A sheet's filled lines, by number, along one axis. */
type Filled = ReadonlyMap<number, Line>;

/** Pairs the blank lines between known ones too, and lines that were written over where they stand. */
function filledIn(pairs: Map<number, number>, old: Filled, now: Filled, max: number): AxisMap {
  const byOld = [...pairs].sort((a, b) => a[0] - b[0]);
  const keep = rising(byOld.map(([, to]) => to));
  const kept = byOld.filter((_, k) => keep.has(k));
  const taken = new Set(pairs.values());
  let [oldEnd, newEnd] = [0, 0];
  for (const n of old.keys()) oldEnd = Math.max(oldEnd, n);
  for (const n of now.keys()) newEnd = Math.max(newEnd, n);
  const [lastOld, lastNew] = kept.at(-1) ?? [0, 0];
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
    while (p(a[0]) && q(b[0])) pair(a.shift(), b.shift());
    while (p(a.at(-1)) && q(b.at(-1))) pair(a.pop(), b.pop());
    const [blankA, blankB] = [a.filter(p), b.filter(q)];
    for (const [k, n] of blankA.entries()) pair(n, blankB[k]);
  }
  // Under the last known line: rows written under a list stand where blank ones stood, and a list's last rows are gone.
  const [a, b] = [free(x, oldEnd + 1, (n) => pairs.has(n)), free(y, newEnd + 1, (n) => taken.has(n))];
  const [wasFilled, isFilled] = [a.filter((n) => old.has(n)), b.filter((n) => now.has(n))];
  const over = wasFilled.length === isFilled.length && wasFilled.every((n, k) => n + past === isFilled[k]);
  const free_ = new Set(b);
  for (const n of a) if ((over || !old.has(n)) && free_.has(n + past)) pair(n, n + past);
  const all = [...pairs].sort((c, d) => c[0] - d[0]);
  const order = rising(all.map(([, to]) => to));
  const stays = order.size === all.length ? null : new Set(all.filter((_, k) => order.has(k)).map(([n]) => n));
  return { ...lineMap(pairs, stays, oldEnd, newEnd), reordered: stays === null ? [] : reorderedIn(all) };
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

/** What it takes to tell the newer sheet from the older one by these maps: cells that differ, and lines that moved. */
function costOf(old: readonly Line[], now: Filled, rows: AxisMap, cols: AxisMap): number {
  let cost = 0;
  const met = new Set<number>();
  for (const l of old) {
    const to = rows.to(l.n);
    const is = to === null ? undefined : now.get(to);
    if (is === undefined) {
      cost += to === null ? 1 : l.at.length;
      continue;
    }
    met.add(is.n);
    let [same, gone] = [0, 0];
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
  for (const n of now.keys()) if (!met.has(n)) cost += 1;
  return cost + tellingOf(rows) + tellingOf(cols);
}

/** Each place where lines went in or were taken out, and each block in another order. */
function tellingOf(map: AxisMap): number {
  if (map.same) return 0;
  let [breaks, by] = [0, 0];
  for (const r of map.runs(MAX_ROWS)) {
    if (map.reordered.some((b) => r.from >= b.first && r.from <= b.last)) continue;
    if (r.to === null || r.to - r.from !== by) breaks++;
    if (r.to !== null) by = r.to - r.from;
  }
  return 2 * breaks + 3 * map.reordered.length;
}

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

/** Rows enough to tell a sheet's columns by. */
const ROWS = 2_000;
/** From which likeness on a column is the same one, changed. */
const SAME_COLUMN = 0.5;

/** The columns of the first rows, each as a line of the rows' numbers; `rowOf` gives the older sheet's rows the newer's numbers. */
function colLines(rows: readonly Line[], rowOf: (n: number) => number | null): Map<number, Map<number, string>> {
  const out = new Map<number, Map<number, string>>();
  for (const l of rows.slice(0, ROWS)) {
    const n = rowOf(l.n);
    if (n === null) continue;
    for (let k = 0; k < l.at.length; k++) {
      const at = l.at[k] ?? 0;
      let col = out.get(at);
      if (col === undefined) out.set(at, (col = new Map()));
      col.set(n, l.signs[k] ?? "");
    }
  }
  return out;
}

/** The columns by what stands in them: by row where the rows are known, else by how often each thing does. */
function pairCols(old: readonly Line[], now: readonly Line[], rows: LineMap | null): AxisMap | null {
  const [had, has] = [colLines(old, rows === null ? (n) => n : (n) => rows.to(n)), colLines(now, (n) => n)];
  if (had.size > 400 || has.size > 400) return null;
  const heading = (c: ReadonlyMap<number, string>): string => [...c.values()].find((s) => s !== FORMULA) ?? "";
  const bag = (c: ReadonlyMap<number, string>): Map<string, number> => {
    const out = new Map<string, number>();
    for (const s of c.values()) out.set(s, (out.get(s) ?? 0) + 1);
    return out;
  };
  const bags = new Map([...has].map(([n, c]) => [n, { bag: bag(c), heading: heading(c), cells: c }]));
  const like = (a: number, b: number): number => {
    const [x, y] = [had.get(a), bags.get(b)];
    if (x === undefined || y === undefined) return 0;
    let both = 0;
    if (rows === null) for (const [s, n] of bag(x)) both += Math.min(n, y.bag.get(s) ?? 0);
    else for (const [n, s] of x) if (y.cells.get(n) === s) both++;
    const h = heading(x);
    const named = h !== "" && h === y.heading ? 1 : 0;
    // Of two as much alike, the one in the same place.
    return 0.6 * (both / Math.max(x.size, y.cells.size)) + 0.4 * named + (a === b ? 0.001 : 0);
  };
  const [from, to] = [[...had.keys()].sort((a, b) => a - b), [...has.keys()].sort((a, b) => a - b)];
  const pairs = new Map<number, number>();
  const taken = new Set<number>();
  const likes: { a: number; b: number; s: number }[] = [];
  for (const a of from) for (const b of to) { const s = like(a, b); if (s >= SAME_COLUMN) likes.push({ a, b, s }); }
  for (const { a, b } of likes.sort((x, y) => y.s - x.s || Math.abs(x.a - x.b) - Math.abs(y.a - y.b)))
    if (!pairs.has(a) && !taken.has(b)) { pairs.set(a, b); taken.add(b); }
  const line = (c: ReadonlyMap<number, string>, n: number): Line => ({ n, at: [...c.keys()], signs: [...c.values()] });
  const lines = (of: ReadonlyMap<number, ReadonlyMap<number, string>>): Filled => new Map([...of].map(([n, c]) => [n, line(c, n)]));
  return filledIn(pairs, lines(had), lines(has), MAX_COLS);
}

/** The share of an older sheet's cells found where they stood, from which on its columns are taken to be where they were. */
const FOUND = 0.95;

export function mapSheets(old: SheetModel, now: SheetModel): SheetMap {
  if (old === now || old.cells === now.cells) return UNMOVED_SHEET;
  return mapLines(rowLines(old), rowLines(now));
}

export function mapLines(old: readonly Line[], now: readonly Line[]): SheetMap {
  const [had, has] = [byNumber(old), byNumber(now)];
  const cells = old.reduce((n, l) => n + l.at.length, 0);
  const plain = costOf(old, has, UNMOVED, UNMOVED);
  let best: { cost: number; map: SheetMap } = { cost: plain, map: UNMOVED_SHEET };
  if (plain === 0) return best.map;
  const offer = (rows: AxisMap, cols: AxisMap): void => {
    const cost = costOf(old, has, rows, cols);
    if (cost < best.cost) best = { cost, map: { rows, cols } };
  };
  const byRows = (cols: AxisMap): AxisMap => {
    const pairs = pairLines(through(old, cols), ofOld(now, cols));
    const rows = filledIn(new Map(pairs), had, has, MAX_ROWS);
    offer(rows, cols);
    if (rows.reordered.length > 0) {
      const all = [...pairs].sort((a, b) => a[0] - b[0]);
      const keep = rising(all.map(([, to]) => to));
      offer(filledIn(new Map(all.filter((_, k) => keep.has(k))), had, has, MAX_ROWS), cols);
    }
    return rows;
  };
  const rows = byRows(UNMOVED);
  if (best.cost > Math.max(4, cells * (1 - FOUND)))
    for (const by of [rows, null]) {
      const cols = pairCols(old, now, by);
      if (cols !== null && !cols.same) byRows(cols);
    }
  return best.map;
}
