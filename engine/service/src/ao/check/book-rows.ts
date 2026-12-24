// Which row and column of a changed workbook's sheet each of the old one's is, by the words and typed values of its
// cells: a row put in above it makes it no other row. Those with nothing of their own to tell them by go with the one
// before.
import type { CellModel, SheetModel } from "../../core/sml/index.ts";

/** What a cell holds that a change elsewhere leaves alone: a typed value; a formula only that it is one. */
const signOf = (c: CellModel): string =>
  c.formula !== null || c.input.kind === "formula"
    ? "="
    : c.input.kind === "text"
      ? c.input.s
      : c.input.kind === "number"
        ? String(c.input.n)
        : c.input.kind === "bool"
          ? String(c.input.b)
          : "";

function signs(s: SheetModel): Map<number, string> {
  const out = new Map<number, string>();
  for (const r of s.cells.rowNumbers()) {
    const cells = s.cells.row(r).flatMap((c) => {
      const sign = signOf(c);
      return sign === "" ? [] : [`${c.at.col}:${sign}`];
    });
    if (cells.length > 0) out.set(r, cells.join("|"));
  }
  return out;
}

/** A row's sign without the number it starts with, "5.10" or "12", which a row put in above it changes; null where it starts with none, or no word is left. */
function unnumbered(sign: string): string | null {
  const rest = sign.replace(/^\d+:\d{1,3}(?:\.\d{1,3})*\.?\p{L}?\|/u, "");
  return rest !== sign && /\p{L}{3}/u.test(rest) ? rest : null;
}
const withoutNumbers = (rows: ReadonlyMap<number, string>): Map<number, string> =>
  new Map([...rows].flatMap(([r, sign]) => { const rest = unnumbered(sign); return rest === null ? [] : [[r, rest] as const]; }));

/** The rows of a sheet whose words no other of its rows has, by them. */
function alone(rows: ReadonlyMap<number, string>): Map<string, number | null> {
  const by = new Map<string, number | null>();
  for (const [r, sign] of rows) by.set(sign, by.has(sign) ? null : r);
  return by;
}

export interface LineMap {
  /** Each old row, or column, with the one it is now, in their order; one with no like one in the new sheet is left out. */
  readonly now: ReadonlyMap<number, number>;
  /** Whether one that stayed stands on another number. */
  readonly moved: boolean;
}
export interface RowMap extends LineMap {
  /** Of a sorted sheet, each new row that is out of the old order, with the old row that held the same. */
  readonly sorted: ReadonlyMap<number, number>;
}

/** Whether a row stands on the number `to`, its own unless given, with all it held and maybe more: a form's line that was filled in. */
function stays(was: SheetModel, now: SheetModel, r: number, to = r): boolean {
  const cells = was.cells.row(r).filter((c) => signOf(c) !== "");
  const is = (c: CellModel): CellModel | undefined => now.cells.get(to, c.at.col);
  return cells.some((c) => signOf(c) !== "=") && cells.every((c) => signOf(is(c) ?? c) === signOf(c) && is(c) !== undefined);
}

/** A cell's words or value stand in no more rows than this, for the row to be looked for by them. */
const FEW = 20;

/** The rows without a like one that stand elsewhere between those with one, with more than they held: each with the one row that holds it all. */
function movedAndGrown(was: SheetModel, now: SheetModel, old: readonly number[], like: ReadonlyMap<number, number>): [number, number][] {
  const columns = new Map<number, Map<string, number[]>>();
  const rowsWith = (c: CellModel): readonly number[] => {
    let by = columns.get(c.at.col);
    if (by === undefined) {
      by = new Map();
      for (const r of now.cells.rowNumbers()) {
        const cell = now.cells.get(r, c.at.col);
        if (cell === undefined) continue;
        const rows = by.get(signOf(cell));
        if (rows === undefined) by.set(signOf(cell), [r]);
        else if (rows.length <= FEW) rows.push(r);
      }
      columns.set(c.at.col, by);
    }
    return by.get(signOf(c)) ?? [];
  };
  /** The rows that may hold all this one did: those with a cell of its own that few rows have. */
  const rowsLike = (r: number): readonly number[] => {
    for (const c of was.cells.row(r)) {
      if (signOf(c) === "" || signOf(c) === "=") continue;
      const rows = rowsWith(c);
      if (rows.length <= FEW) return rows.filter((n) => stays(was, now, r, n));
    }
    return [];
  };
  const below = new Map<number, number>();
  let next = Infinity;
  for (const r of old.toReversed()) {
    below.set(r, next);
    next = like.get(r) ?? next;
  }
  const out: [number, number][] = [];
  let above = 0;
  for (const r of old) {
    const to = like.get(r);
    if (to === undefined) {
      const [one, ...others] = rowsLike(r).filter((n) => n > above && n < (below.get(r) ?? Infinity));
      if (one === undefined || others.length > 0) continue;
      out.push([r, one]);
      above = one;
    } else above = to;
  }
  return out;
}

// Kept by the two sheets, which never change once read: several checks of one workbook ask for the same two.
const matched = new WeakMap<SheetModel, WeakMap<SheetModel, RowMap>>();

export function rowsNow(was: SheetModel, now: SheetModel): RowMap {
  const by = matched.get(was) ?? new WeakMap<SheetModel, RowMap>();
  matched.set(was, by);
  const rows = by.get(now) ?? matchedRows(was, now);
  by.set(now, rows);
  return rows;
}

function matchedRows(was: SheetModel, now: SheetModel): RowMap {
  const [old, own] = [signs(was), signs(now)];
  const [oldAlone, ownAlone] = [alone(old), alone(own)];
  const [oldRest, ownRest] = [withoutNumbers(old), withoutNumbers(own)];
  const [oldRestAlone, ownRestAlone] = [alone(oldRest), alone(ownRest)];
  /** The one row that holds all this one held, or all but the number that it starts with. */
  const like = (r: number, sign: string): number | null | undefined => {
    if (oldAlone.get(sign) === r && ownAlone.has(sign)) return ownAlone.get(sign);
    const rest = oldRest.get(r);
    return rest !== undefined && oldRestAlone.get(rest) === r ? ownRestAlone.get(rest) : undefined;
  };
  const out = new Map<number, number>();
  let last = 0;
  // Pairs that keep their order: a sorted sheet's rows are others, not moved ones.
  for (const [r, sign] of old) {
    const to = stays(was, now, r) ? r : like(r, sign);
    if (to !== undefined && to !== null && to > last) {
      out.set(r, to);
      last = to;
    }
  }
  for (const [r, to] of movedAndGrown(was, now, [...old.keys()], out)) out.set(r, to);
  const taken = new Set(out.values());
  const sorted = outOfOrder(old, own, out, taken);
  let down = 0;
  for (const r of old.keys()) {
    const to = out.get(r);
    if (to !== undefined) down = to - r;
    else if (own.has(r + down) && !taken.has(r + down)) out.set(r, r + down);
  }
  return { now: out, sorted, moved: [...out].some(([r, to]) => r !== to) };
}

/** The new rows not `taken` by an old one that hold what an old row without its pair held, wherever that stood. */
function outOfOrder(old: ReadonlyMap<number, string>, own: ReadonlyMap<number, string>, paired: ReadonlyMap<number, number>, taken: ReadonlySet<number>): Map<number, number> {
  const left = Map.groupBy([...old.keys()].filter((r) => !paired.has(r)), (r) => old.get(r) ?? "");
  return new Map([...own].flatMap(([r, sign]) => {
    const from = taken.has(r) ? undefined : left.get(sign)?.shift();
    return from === undefined ? [] : [[r, from] as const];
  }));
}

/** Rows whose cells tell the columns apart; a sheet's first ones hold its headings. */
const ROWS = 200;
/** A sheet wider than this is taken to have its columns where they were. */
const WIDEST = 120;

/** What a column's cells hold, by the row of the new sheet each stands in. */
function columnSigns(s: SheetModel, rowOf: (r: number) => number | undefined): Map<number, Map<number, string>> {
  const out = new Map<number, Map<number, string>>();
  for (const r of s.cells.rowNumbers().slice(0, ROWS)) {
    const row = rowOf(r);
    if (row === undefined) continue;
    for (const c of s.cells.row(r)) {
      const sign = signOf(c);
      if (sign !== "" && sign !== "=") out.set(c.at.col, (out.get(c.at.col) ?? new Map<number, string>()).set(row, sign));
    }
  }
  return out;
}

const shared = (a: ReadonlyMap<number, string> | undefined, b: ReadonlyMap<number, string> | undefined): number =>
  a === undefined || b === undefined ? 0 : [...a].filter(([r, sign]) => b.get(r) === sign).length;

/** Each old column with the column it is now, in their order, so that the most cells stand under their own. */
export function colsNow(was: SheetModel, now: SheetModel, rows: LineMap): LineMap {
  const old = columnSigns(was, (r) => rows.now.get(r));
  const own = columnSigns(now, (r) => r);
  const [from, to] = [[...old.keys()].toSorted((a, b) => a - b), [...own.keys()].toSorted((a, b) => a - b)];
  const stayed = from.every((c) => shared(old.get(c), own.get(c)) * 2 >= (old.get(c)?.size ?? 0));
  if (stayed || from.length > WIDEST || to.length > WIDEST) return { now: new Map(from.map((c) => [c, c])), moved: false };
  const best: number[][] = [Array.from({ length: to.length + 1 }, () => 0)];
  const at = (i: number, j: number): number => best[i]?.[j] ?? 0;
  const like = (i: number, j: number): number => shared(old.get(from[i - 1] ?? 0), own.get(to[j - 1] ?? 0));
  for (let i = 1; i <= from.length; i++) {
    const row = [0];
    best.push(row);
    for (let j = 1; j <= to.length; j++) row.push(Math.max(at(i - 1, j), row[j - 1] ?? 0, at(i - 1, j - 1) + like(i, j)));
  }
  const out = new Map<number, number>();
  for (let [i, j] = [from.length, to.length]; i > 0 && j > 0; ) {
    const n = like(i, j);
    if (n > 0 && at(i, j) === at(i - 1, j - 1) + n) out.set(from[--i] ?? 0, to[--j] ?? 0);
    else if (at(i, j) === at(i - 1, j)) i--;
    else j--;
  }
  const taken = new Set(out.values());
  let across = 0;
  for (let c = 1; c <= (was.used?.right ?? 0); c++) {
    const is = out.get(c);
    if (is !== undefined) across = is - c;
    else if (!taken.has(c + across)) out.set(c, c + across);
  }
  return { now: out, moved: [...out].some(([c, is]) => c !== is) };
}
