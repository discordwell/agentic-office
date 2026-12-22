// How a sheet file's rows are read where the save inserts or deletes rows: by the number the folder shows, as the row's
// own, by the number the save leaves it, or as a new row under its insert line. A reading is judged by the words a
// row's lines share with the row laid out and by the rows the file then names, each once and in order: `A7: Lay paths`
// above the folder's own `A7: Plant hedge` is row 6's, which the folder showed as `A6: Lay paths`.
import { anchored, type Moving } from "./changed.ts";
import { backOf, type Back } from "./ops-back.ts";
import type { Parsed } from "./parse.ts";
import { shifted } from "./either-way.ts";
import { groupsOf, shared, words, type Group, type Insert, type Reads, type Words } from "./row-groups.ts";
import type { SheetLayout } from "./sheet.ts";

/** The file's row inserts and deletes at the layout, and each insert line's by its line. */
export interface Ops {
  readonly all: readonly Moving[];
  readonly inserts: ReadonlyMap<number, Insert>;
}

/**
 * The file's insert and delete lines of rows, and its `+ |` lines under a row line. `moved`: each insert line's row is
 * numbered as the inserts above it leave it.
 */
export function opsOf(parsed: readonly Parsed[], moved: boolean): Ops {
  const inserts = new Map<number, Insert>();
  const all: Moving[] = [];
  let [by, last] = [0, null as number | null];
  const insert = (after: number, count: number): Insert => {
    const o = { kind: "insert", axis: "rows", after: after - (moved ? by : 0), count } as const;
    by += count;
    all.push(o);
    return o;
  };
  for (const p of parsed) {
    if (p.kind === "row") last = p.row;
    if (p.kind === "new_row" && last !== null) insert(last, 1);
    if (p.kind !== "structure" || p.op.axis !== "rows") continue;
    if (p.op.verb === "insert") inserts.set(p.line, insert(p.op.after, p.op.count));
    else all.push({ kind: "delete", axis: "rows", first: p.op.first, last: p.op.last });
  }
  return { all, inserts };
}

/** A group's reading: the row laid out it is, or the new row; `at` is the row the file has come to with it. */
export interface Reading {
  readonly how: "laid" | "moved" | "new";
  /** The row its lines name in the folder's numbers. */
  readonly row: number;
  readonly at: number;
  readonly words: number;
}

/**
 * The new row each group may fill, by its place: the groups right under an insert line, while their rows go on. They
 * go by the folder's numbers, line `after`'s next, or by the save's; `moved` tries the save's first.
 */
function freshRows(groups: readonly Group[], ops: readonly Moving[], moved: boolean): (number | null)[] {
  let [under, from, last] = [null as Insert | null, null as number | null, 0];
  return groups.map((g) => {
    if (g.under !== under) [under, from, last] = [g.under, null, 0];
    if (under === null) return null;
    const { after, count } = under;
    const starts = [after, anchored(after, "rows", ops)];
    from ??= (moved ? starts.toReversed() : starts).find((s) => g.row > s && g.row <= s + count) ?? Infinity;
    // A row the lines above named again, or one past the new rows, ends them.
    if (g.row <= Math.max(from, last) || g.row > from + count) from = Infinity;
    if (from === Infinity) return null;
    last = g.row;
    return after + g.row - from;
  });
}

/**
 * The readings of a group: as written, as the new row `fresh`, as the row the save leaves at its number. Under an
 * insert line a row's lines are the new row's unless they are the folder's own, word for word.
 */
function readingsOf(
  base: SheetLayout,
  at: Words,
  [g, fresh]: readonly [Group, number | null],
  back: Back,
  now: Reads,
): Reading[] {
  const own = shared(base, at, g, g.row, null);
  const laid = fresh === null || own === words(base, g) ? own : 0;
  const out: Reading[] = [{ how: "laid", row: g.row, at: g.row, words: laid }];
  if (fresh !== null && g.under !== null) out.push({ how: "new", row: fresh, at: g.under.after, words: 0 });
  const row = back.laid(g.row);
  if (row !== null && row !== g.row)
    out.push({ how: "moved", row, at: row, words: shared(base, at, g, row, now) });
  return out;
}

/** What naming a row again, or one above a row named, costs beside the words a reading shares. */
const AGAIN = 1000;
/** What a reading other than the folder's costs, so that of two that say as much the folder's stands. */
const OTHER = 0.001;

/** The rows the layout shows cells on, and how many of them are at or above a row. */
function rowsShown(base: SheetLayout): (row: number) => number {
  const rows = new Set<number>();
  for (const e of base.entries.values())
    if (e.kind !== "range") rows.add(e.row);
    else if (e.area.top === e.area.bottom) rows.add(e.area.top);
  const sorted = [...rows].toSorted((a, b) => a - b);
  return (row) => {
    let [lo, hi] = [0, sorted.length];
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((sorted[mid] ?? 0) <= row) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  };
}

interface Path {
  readonly score: number;
  readonly at: number;
  readonly by: Path | null;
  readonly reading: Reading;
}

/** What a reading of the next group adds to a path, or null where it cannot follow it. */
function step(from: Path | null, r: Reading, upTo: (row: number) => number): number | null {
  const at = from?.at ?? 0;
  if (r.how === "new") return r.at < at ? null : upTo(at) - upTo(r.at) - OTHER;
  if (r.at <= at) return r.how === "moved" ? null : r.words - AGAIN;
  return r.words + upTo(at) - upTo(r.at - 1) - (r.how === "moved" ? OTHER : 0);
}

/** The readings of the groups, in order, that share the most words and name the most rows, each once and in order. */
function best(all: readonly (readonly Reading[])[], upTo: (row: number) => number): Path | null {
  let paths: Path[] = [];
  for (const readings of all) {
    const next: Path[] = [];
    for (const r of readings) {
      let top: Path | null = null;
      for (const from of paths.length === 0 ? [null] : paths) {
        const add = step(from, r, upTo);
        if (add === null) continue;
        const score = (from?.score ?? 0) + add;
        if (top === null || score > top.score)
          top = { score, at: Math.max(r.at, from?.at ?? 0), by: from, reading: r };
      }
      if (top !== null) next.push(top);
    }
    paths = next;
  }
  return paths.reduce<Path | null>((a, b) => (a === null || b.score > a.score ? b : a), null);
}

/**
 * Each group's reading: a run of groups read as moved rows is read so only where it shares a word with them, and as
 * many as with the rows of its own numbers.
 */
function settled(path: Path | null, laid: readonly Reading[]): Reading[] {
  const out: Reading[] = [];
  for (let p = path; p !== null; p = p.by) out.unshift(p.reading);
  for (let k = 0; k < out.length; k++) {
    if (out[k]?.how !== "moved") continue;
    let end = k;
    while (end < out.length && out[end]?.how !== "laid") end++;
    const sum = (xs: readonly Reading[]): number =>
      xs.slice(k, end).reduce((n, r, i) => n + (out[k + i]?.how === "moved" ? r.words : 0), 0);
    if (sum(out) === 0 || sum(out) < sum(laid))
      for (let i = k; i < end; i++) if (out[i]?.how === "moved") out[i] = laid[i] as Reading;
    k = end;
  }
  return out;
}

/** The file's groups with the reading of each, and the inserts and deletes they are read by. */
export interface Readings {
  readonly ops: Ops;
  readonly back: Back;
  /** A formula of the folder as the save leaves it. */
  readonly now: Reads;
  readonly groups: readonly (readonly [Group, Reading])[];
}

/** `plain` is the file's inserts and deletes as written. */
export function readingsIn(parsed: readonly Parsed[], base: SheetLayout, at: Words, sheet: string, plain: Ops): Readings {
  const upTo = rowsShown(base);
  const tries = (plain.all.length > 1 ? [plain, opsOf(parsed, true)] : [plain]).map((ops) => {
    const [back, now] = [backOf(ops.all, sheet, "rows"), shifted(ops.all, sheet)];
    const groups = groupsOf(parsed, base, ops.inserts);
    const fresh = freshRows(groups, ops.all, ops !== plain);
    const all = groups.map((g, k) => readingsOf(base, at, [g, fresh[k] ?? null], back, now));
    const path = best(all, upTo);
    const read = settled(path, all.map((r) => r[0] as Reading));
    return { ops, back, now, groups: groups.map((g, k) => [g, read[k] as Reading] as const), score: path?.score ?? 0 };
  });
  return tries.reduce((a, b) => (b.score > a.score ? b : a));
}
