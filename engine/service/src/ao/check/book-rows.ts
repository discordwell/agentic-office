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

/** Where each old column stands now, undefined for one that was taken out; null where all stand where they stood. */
type Columns = ReadonlyMap<number, number> | null;

function signs(s: SheetModel, numberOf: (col: number) => number | undefined = (col) => col): Map<number, string> {
  const out = new Map<number, string>();
  for (const r of s.cells.rowNumbers()) {
    const cells = s.cells.row(r).flatMap((c) => {
      const [sign, col] = [signOf(c), numberOf(c.at.col)];
      return sign === "" || col === undefined ? [] : [`${col}:${sign}`];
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
  /** Each new row that is out of the old order, with the old row that held the same. */
  readonly sorted: ReadonlyMap<number, number>;
  /** Whether so many rows are that the list was sorted: its rows stand in one another's places. */
  readonly resorted: boolean;
}
/** The share of a sheet's rows out of the old order from which on its list was sorted; a few are rows that were moved. */
const SORTED = 0.2;

/** Whether a row stands on the number `to` with all it held and maybe more: a form's line that was filled in. */
function stays(was: SheetModel, now: SheetModel, r: number, to: number, cols: Columns): boolean {
  const cells = was.cells.row(r).filter((c) => signOf(c) !== "" && (cols === null || cols.has(c.at.col)));
  const is = (c: CellModel): CellModel | undefined => now.cells.get(to, cols?.get(c.at.col) ?? c.at.col);
  return cells.some((c) => signOf(c) !== "=") && cells.every((c) => signOf(is(c) ?? c) === signOf(c) && is(c) !== undefined);
}

/** A cell's words or value stand in no more rows than this, for the row to be looked for by them. */
const FEW = 20;

/** The rows of a sheet that hold all a row of `was` did, looked for by a cell of its own that few rows have. */
function rowsHolding(was: SheetModel, s: SheetModel, cols: Columns): (r: number) => readonly number[] {
  const columns = new Map<number, Map<string, number[]>>();
  const rowsWith = (c: CellModel): readonly number[] => {
    const col = cols === null ? c.at.col : cols.get(c.at.col);
    if (col === undefined) return [];
    let by = columns.get(col);
    if (by === undefined) {
      by = new Map();
      for (const r of s.cells.rowNumbers()) {
        const cell = s.cells.get(r, col);
        if (cell === undefined) continue;
        const rows = by.get(signOf(cell));
        if (rows === undefined) by.set(signOf(cell), [r]);
        else if (rows.length <= FEW) rows.push(r);
      }
      columns.set(col, by);
    }
    return by.get(signOf(c)) ?? [];
  };
  return (r) => {
    for (const c of was.cells.row(r)) {
      if (signOf(c) === "" || signOf(c) === "=" || cols?.has(c.at.col) === false) continue;
      const rows = rowsWith(c);
      if (rows.length <= FEW) return rows.filter((n) => stays(was, s, r, n, cols));
    }
    return [];
  };
}

/** How many cells of a column hold the same, worked out once a column. */
function timesIn(s: SheetModel): (col: number, sign: string) => number {
  const columns = new Map<number, Map<string, number>>();
  return (col, sign) => {
    const by = columns.get(col) ?? new Map<string, number>();
    if (!columns.has(col)) {
      for (const r of s.cells.rowNumbers()) {
        const cell = s.cells.get(r, col);
        if (cell !== undefined) by.set(signOf(cell), (by.get(signOf(cell)) ?? 0) + 1);
      }
      columns.set(col, by);
    }
    return by.get(sign) ?? 0;
  };
}
/** Whether a row still has a text that no other cell of its column holds, before or now: it is the row it was, whatever moved beside it. */
function standing(was: SheetModel, now: SheetModel, cols: Columns): (r: number) => boolean {
  const [had, has] = [timesIn(was), timesIn(now)];
  return (r) =>
    was.cells.row(r).some((c) => {
      const to = cols === null ? c.at.col : cols.get(c.at.col);
      const sign = signOf(c);
      const is = to === undefined ? undefined : now.cells.get(r, to);
      return to !== undefined && c.input.kind === "text" && sign !== "" && sign !== "=" && is !== undefined && signOf(is) === sign && had(c.at.col, sign) === 1 && has(to, sign) === 1;
    });
}

/** The rows without a like one that stand elsewhere between those with one, with more than they held: each with the one row that holds it all, and none where another such row held it all too. */
function movedAndGrown(was: SheetModel, now: SheetModel, old: readonly number[], like: ReadonlyMap<number, number>, cols: Columns): [number, number][] {
  const [holding, held, isStill] = [rowsHolding(was, now, cols), rowsHolding(was, was, null), standing(was, now, cols)];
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
      const [one, ...others] = holding(r).filter((n) => n > above && n < (below.get(r) ?? Infinity) && (n === r || !isStill(n)));
      if (one === undefined || others.length > 0 || held(r).some((q) => q !== r && !like.has(q))) continue;
      out.push([r, one]);
      above = one;
    } else above = to;
  }
  return out;
}

/** The rows without their own whose words one new row between those of the rows round them has, whatever its figures: a "Total" that rows were put in over, with another sum. */
function byWords(was: SheetModel, now: SheetModel, old: readonly number[], like: ReadonlyMap<number, number>, taken: ReadonlySet<number>, cols: Columns): [number, number][] {
  const wordsIn = (s: SheetModel, r: number, numberOf: (col: number) => number | undefined): string =>
    s.cells.row(r).flatMap((c) => (c.input.kind === "text" && c.formula === null && numberOf(c.at.col) !== undefined && c.input.s.trim() !== "" ? [`${numberOf(c.at.col) ?? 0}:${c.input.s.trim()}`] : [])).join("|");
  const left = old.flatMap((r) => (like.has(r) ? [] : [{ r, words: wordsIn(was, r, (col) => (cols === null ? col : cols.get(col))) }])).filter(({ words }) => words !== "");
  if (left.length === 0) return [];
  const own = Map.groupBy(now.cells.rowNumbers().filter((n) => !taken.has(n)), (n) => wordsIn(now, n, (col) => col));
  const ends = old.flatMap((r) => { const to = like.get(r); return to === undefined ? [] : [{ r, to }]; });
  let k = 0;
  const found = left.flatMap(({ r, words }) => {
    while ((ends[k]?.r ?? Infinity) < r) k++;
    const [above, below] = [ends[k - 1]?.to ?? 0, ends[k]?.to ?? Infinity];
    const [to, ...others] = (own.get(words) ?? []).filter((n) => n > above && n < below);
    return to === undefined || others.length > 0 ? [] : [[r, to] as [number, number]];
  });
  const times = Map.groupBy(found, ([, to]) => to);
  return found.filter(([, to]) => times.get(to)?.length === 1);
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

/** Rows that find their own by all they hold, from which share of a sheet's on its columns are taken to stand where they stood. */
const ENOUGH = 0.5;

function matchedRows(was: SheetModel, now: SheetModel): RowMap {
  const first = matchedBy(was, now, null);
  if (first.found >= first.of * ENOUGH) return first.rows;
  const cols = columnsMoved(was, now);
  const again = cols === null ? first : matchedBy(was, now, cols);
  return again.found > first.found ? again.rows : first.rows;
}

/** `found`: how many of the old sheet's rows, `of`, have one that holds what they held. */
function matchedBy(was: SheetModel, now: SheetModel, cols: Columns): { readonly rows: RowMap; readonly found: number; readonly of: number } {
  const stayed = cols === null ? null : new Set(cols.values());
  const [old, own] = [signs(was, cols === null ? undefined : (c) => cols.get(c)), signs(now, stayed === null ? undefined : (c) => (stayed.has(c) ? c : undefined))];
  const [oldAlone, ownAlone] = [alone(old), alone(own)];
  const [oldRest, ownRest] = [withoutNumbers(old), withoutNumbers(own)];
  const [oldRestAlone, ownRestAlone] = [alone(oldRest), alone(ownRest)];
  /** The one row that holds all this one held, or all but the number that it starts with. */
  const like = (r: number, sign: string): number | null | undefined => {
    if (oldAlone.get(sign) === r && ownAlone.has(sign)) return ownAlone.get(sign);
    const rest = oldRest.get(r);
    return rest !== undefined && oldRestAlone.get(rest) === r ? ownRestAlone.get(rest) : undefined;
  };
  const all = [...old.keys()];
  const out = new Map<number, number>();
  let last = 0;
  // Pairs that keep their order: a sorted sheet's rows are others, not moved ones.
  for (const [r, sign] of old) {
    // One of several alike, "1 | =", may stand where another of them did: the rows over and under it tell which it is.
    const isOneOfMany = oldAlone.get(sign) !== r && own.get(r) === sign;
    const to = isOneOfMany ? undefined : stays(was, now, r, r, cols) ? r : like(r, sign);
    if (to !== undefined && to !== null && to > last) {
      out.set(r, to);
      last = to;
    }
  }
  for (const [r, to] of movedAndGrown(was, now, all, out, cols)) out.set(r, to);
  const taken = new Set(out.values());
  /** Gives each row without its own the one next to that of the row before it, where that is free, in their order and `fits`; with `step` -1 from the last row up. */
  const follow = (step: 1 | -1, fits: (r: number, to: number) => boolean): void => {
    const rows = step === 1 ? all : all.toReversed();
    const ahead = new Map<number, number>();
    let next = step * Infinity;
    for (const r of rows.toReversed()) {
      ahead.set(r, next);
      next = out.get(r) ?? next;
    }
    let down = 0;
    for (const r of rows) {
      const to = out.get(r) ?? r + down;
      if (out.has(r)) down = to - r;
      else if (own.has(to) && !taken.has(to) && ((ahead.get(r) ?? 0) - to) * step > 0 && fits(r, to)) {
        out.set(r, to);
        taken.add(to);
      }
    }
  };
  // One of several alike goes with the row over it, or under it, before any is looked for elsewhere.
  const isLike = (r: number, to: number): boolean => old.get(r) === own.get(to);
  follow(1, isLike);
  follow(-1, isLike);
  const sorted = outOfOrder(old, own, out, taken);
  const [found, elsewhere] = [out.size + sorted.size, new Set(sorted.values())];
  for (const [r, to] of byWords(was, now, all.filter((r) => !elsewhere.has(r)), out, taken, cols)) {
    out.set(r, to);
    taken.add(to);
  }
  follow(1, (r) => !elsewhere.has(r));
  const resorted = sorted.size > 0 && sorted.size >= SORTED * old.size;
  return { rows: { now: out, sorted, resorted, moved: [...out].some(([r, to]) => r !== to) }, found, of: old.size };
}

/** How often each typed value stands in each column of a sheet, whatever its rows. */
function columnBags(s: SheetModel): Map<number, Map<string, number>> {
  const out = new Map<number, Map<string, number>>();
  for (const r of s.cells.rowNumbers().slice(0, ROWS))
    for (const c of s.cells.row(r)) {
      const sign = signOf(c);
      if (sign === "" || sign === "=") continue;
      const bag = out.get(c.at.col) ?? new Map<string, number>();
      out.set(c.at.col, bag.set(sign, (bag.get(sign) ?? 0) + 1));
    }
  return out;
}

/** The columns of a sheet that lost or got some, by what stands in each, whichever rows went or came too; null where all stand where they stood, or nothing tells. */
function columnsMoved(was: SheetModel, now: SheetModel): Columns {
  const [old, own] = [columnBags(was), columnBags(now)];
  if (old.size > WIDEST || own.size > WIDEST) return null;
  const both = (a: ReadonlyMap<string, number> | undefined, b: ReadonlyMap<string, number> | undefined): number =>
    a === undefined || b === undefined ? 0 : [...a].reduce((sum, [sign, n]) => sum + Math.min(n, b.get(sign) ?? 0), 0);
  const cols = inOrder(old, own, both, was.used?.right ?? 0);
  return [...cols].some(([c, is]) => c !== is) ? cols : null;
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

/** Each old column with the one it is now, in their order, so that the most of what they hold is alike; one without a value goes with the one before it, to column `right`. */
function inOrder<T>(old: ReadonlyMap<number, T>, own: ReadonlyMap<number, T>, alike: (a: T | undefined, b: T | undefined) => number, right: number): Map<number, number> {
  const [from, to] = [[...old.keys()].toSorted((a, b) => a - b), [...own.keys()].toSorted((a, b) => a - b)];
  const best: number[][] = [Array.from({ length: to.length + 1 }, () => 0)];
  const at = (i: number, j: number): number => best[i]?.[j] ?? 0;
  const like = (i: number, j: number): number => alike(old.get(from[i - 1] ?? 0), own.get(to[j - 1] ?? 0));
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
  for (let c = 1; c <= right; c++) {
    const is = out.get(c);
    if (is !== undefined) across = is - c;
    else if (!taken.has(c + across)) out.set(c, c + across);
  }
  return out;
}

// By the map of the two sheets' rows, of which there is one for the two.
const colsKnown = new WeakMap<LineMap, LineMap>();
/** Each old column with the column it is now, in their order, so that the most cells stand under their own. */
export function colsNow(was: SheetModel, now: SheetModel, rows: LineMap): LineMap {
  const cols = colsKnown.get(rows) ?? matchedCols(was, now, rows);
  colsKnown.set(rows, cols);
  return cols;
}
function matchedCols(was: SheetModel, now: SheetModel, rows: LineMap): LineMap {
  const old = columnSigns(was, (r) => rows.now.get(r));
  const own = columnSigns(now, (r) => r);
  const from = [...old.keys()];
  const stayed = from.every((c) => shared(old.get(c), own.get(c)) * 2 >= (old.get(c)?.size ?? 0));
  const right = was.used?.right ?? 0;
  if (stayed || from.length > WIDEST || own.size > WIDEST) {
    // One of formulas alone, which holds nothing to be told by, stands where it stood with the others.
    const reckoned = was.cells.rowNumbers().filter((r) => rows.now.has(r)).flatMap((r) => was.cells.row(r).flatMap((c) => (signOf(c) === "=" ? [c.at.col] : [])));
    return { now: new Map([...new Set([...from, ...reckoned])].toSorted((a, b) => a - b).map((c) => [c, c])), moved: false };
  }
  const out = inOrder(old, own, shared, right);
  return { now: out, moved: [...out].some(([c, is]) => c !== is) };
}
