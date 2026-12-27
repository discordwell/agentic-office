// Formulas, charts and rules that a script left where they were while rows or columns went in or out beside them: Excel
// moves each reference with the cells it reads, and a library that writes the file does not. The same words then read other cells,
// and nothing on the sheet shows it.
import { formatA1, MAX_COLS, MAX_ROWS, type Area, type RangeAt, type SheetKey } from "@agentic-office/types";
import type { FormulaRef } from "../../core/formula/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { LineMap, RowMap } from "./book-rows.ts";
import { newlyHidden } from "./book-under-merged.ts";
import { listed, type Finding } from "./things.ts";

/** Cells named one by one; past this many they are counted. */
const NAMED = 3;

export interface Sheets {
  readonly was: WorkbookModel;
  /** Each old sheet still there, with the sheet it is now. */
  readonly now: ReadonlyMap<SheetModel, SheetModel>;
  readonly rows: (s: SheetModel) => RowMap;
  readonly cols: (s: SheetModel) => LineMap;
}
/** The cell of the new sheet that an old one's is, by its row and column; none of a column that was taken out, where the next one stands. */
export function cellNow(x: Sheets, s: SheetModel, to: SheetModel, row: number, col: number): CellModel | undefined {
  const { now, moved } = x.cols(s);
  const is = now.get(col) ?? (moved ? undefined : col);
  return is === undefined ? undefined : to.cells.get(row, is);
}

const textOf = (c: CellModel): string => (c.input.kind === "text" ? c.input.s : "");
/** Whether a row still has one of the words it had, or never had any: the cells of another row are not these ones changed. */
export function sameRow(x: Sheets, was: SheetModel, now: SheetModel, r: number, to: number): boolean {
  const words = was.cells.row(r).filter((c) => textOf(c) !== "");
  const is = (c: CellModel): CellModel | undefined => cellNow(x, was, now, to, c.at.col);
  return words.length === 0 || words.some((c) => textOf(is(c) ?? c) === textOf(c) && is(c) !== undefined);
}

const a1 = (r: Area, sheet: string | null = null): string => formatA1(r, sheet);

/** The first and last row, or column, of a range. */
type Span = readonly [number, number];

/** Where the lines an old range read stand now, when the same range no longer holds them; null when it does. */
function standsNow(read: readonly number[], now: ReadonlyMap<number, number>, [top, bottom]: Span): Span | null {
  const to = read.flatMap((n) => now.get(n) ?? []);
  const [first, last] = [to[0], to.at(-1)];
  if (first === undefined || last === undefined || (first >= top && last <= bottom)) return null;
  // The ends of the range were blank rows as often as filled ones: they go as far as the filled ones went.
  const [a = top, b = bottom] = [read[0], read.at(-1)];
  return [top + (now.get(a) ?? a) - a, bottom + (now.get(b) ?? b) - b];
}

/** Rows gone from a range pull the total under it in, which adds itself up then: where what the range read stands now. */
function takesTotalIn(x: Sheets, on: SheetModel, r: Area): Span | null {
  const [{ now }, to, cols] = [x.rows(on), x.now.get(on), x.cols(on).now];
  const [left, right] = [cols.get(r.left) ?? r.left, cols.get(r.right) ?? r.right];
  const adds = (c: CellModel): boolean =>
    c.formula?.refs.some((f) => f.kind === "range" && (f.sheet === null || f.sheet === to?.key) && f.range.top === r.top && f.range.bottom === r.bottom && f.range.left <= c.at.col && f.range.right >= c.at.col) === true;
  for (let was = r.bottom + 1; was <= (on.used?.bottom ?? 0); was++) {
    const is = now.get(was);
    if (is === undefined) continue;
    if (is > r.bottom || is <= r.top) return null;
    if (to?.cells.row(is).some((c) => c.at.col >= left && c.at.col <= right && adds(c)) === true) return [r.top, r.bottom - (was - is)];
  }
  return null;
}

/**
 * Whether columns went in or out in one place, and all to the right of it by as many. Months rolled on by one, their
 * figures a column to the left and a new month last, are no such move: what reads the last month is to read the new one.
 */
function pushed(x: Sheets, on: SheetModel): boolean {
  const { now, moved } = x.cols(on);
  const by = (x.now.get(on)?.used?.right ?? 0) - (on.used?.right ?? 0);
  if (!moved || by === 0) return false;
  const first = Math.min(...[...now].flatMap(([c, is]) => (c === is ? [] : [c])));
  return [...now].every(([c, is]) => is - c === (c < first ? 0 : by));
}

/** Where each old row of a sorted list stands now, one that is out of the old order too. */
const placesNow = ({ now, sorted }: RowMap): ReadonlyMap<number, number> => new Map([...[...sorted].map(([row, from]) => [from, row] as const), ...now]);

/** So many rows, that stood in so many places, are one sort; fewer are rows that somebody moved. */
const SORTED_HERE = 3;
/** Whether the rows between two places are old ones in another order, as where one of a sheet's lists was sorted. */
function isSortedBetween({ sorted }: RowMap, a: number, b: number): boolean {
  const from = [...sorted].filter(([row]) => row >= Math.min(a, b) && row <= Math.max(a, b)).toSorted(([x], [y]) => x - y).map(([, old]) => old);
  return from.filter((old, i) => old !== (from[i - 1] ?? 0) + 1).length >= SORTED_HERE;
}

export interface Stands {
  readonly at: Area;
  /** What moved. */
  readonly moved: "rows" | "columns" | "rows and columns";
}

/** Where the filled cells an old range read stand now, when the same range no longer holds them alone; null when it does. */
export function movedOut(x: Sheets, on: SheetModel, r: Area, totals = true): Stands | null {
  const [rows, across] = [x.rows(on), pushed(x, on)];
  // In a list that was sorted a rule or a range goes with its place, and one cell that a formula reads with its row.
  const moved = rows.resorted ? totals && r.top === r.bottom : rows.moved;
  if (!x.now.has(on) || (!moved && !across)) return null;
  const numbers = r.top === r.bottom ? [r.top] : on.cells.rowNumbers().filter((n) => n >= r.top && n <= r.bottom);
  const read = numbers.flatMap((n) => on.cells.row(n).filter((c) => c.at.col >= r.left && c.at.col <= r.right));
  const stands = !moved ? null : (standsNow([...new Set(read.map((c) => c.at.row))], rows.resorted ? placesNow(rows) : rows.now, [r.top, r.bottom]) ?? (totals && r.top < r.bottom ? takesTotalIn(x, on, r) : null));
  const down = stands !== null && !totals && isSortedBetween(rows, r.top, stands[0]) ? null : stands;
  const filled = across ? [...new Set(read.filter(isFilled).map((c) => c.at.col))].toSorted((a, b) => a - b) : [];
  const beside = standsNow(filled, x.cols(on).now, [r.left, r.right]);
  if (down === null && beside === null) return null;
  const [[top, bottom], [left, right]] = [down ?? [r.top, r.bottom], beside ?? [r.left, r.right]];
  return { at: { top, left, bottom, right }, moved: down === null ? "columns" : beside === null ? "rows" : "rows and columns" };
}

/** Rows of a list by whose order it is known which end is the newest, and those looked at. */
const ORDERED = 3;
const ENTRIES = 60;
/**
 * Whether an entry left its place as its list went on by its days or numbers: newer ones came in on top, right under
 * the heading, or as many came in last as went out first. What reads the first or the last entry stays on its place then.
 */
export function wentOn(x: Sheets, on: SheetModel, { top: row, left, right }: Area, { at, moved }: Stands): boolean {
  const [is, { now }] = [x.now.get(on), x.rows(on)];
  const col = on.cells.row(row).find(isFilled)?.at.col ?? 0;
  const by = at.top - row;
  if (is === undefined || moved !== "rows" || left !== right || at.top !== at.bottom || by === 0) return false;
  const numberAt = (s: SheetModel, r: number): number | null => { const v = s.cells.get(r, col)?.input; return v?.kind === "number" ? v.n : null; };
  const [end, first] = [{ row }, { row }];
  while (row - first.row < ENTRIES && numberAt(on, first.row - 1) !== null) first.row--;
  while (end.row - first.row < ENTRIES && numberAt(on, end.row + 1) !== null) end.row++;
  const [from, to] = [first.row, end.row];
  /** Whether all rows down to `last` hold a number, none under the next one's, or none over it where `way` is -1. */
  const runs = (s: SheetModel, last: number, way: 1 | -1): boolean => {
    const all = Array.from({ length: last - from + 1 }, (_, k) => numberAt(s, from + k));
    return all.every((n, k) => n !== null && (k === 0 || ((all[k - 1] ?? 0) - n) * way >= 0)) && all[0] !== all.at(-1);
  };
  if (numberAt(on, row) === null || to - from + 1 < ORDERED) return false;
  if (by > 0) return from > 1 && now.get(from - 1) === from - 1 && now.get(from) === from + by && runs(on, to, 1) && runs(is, from + by, 1);
  return to - from < ENTRIES && now.get(from - by) === from && numberAt(is, to + 1) === null && runs(on, to, -1) && runs(is, to, -1);
}

interface Stuck {
  readonly cell: CellModel;
  readonly read: Area;
  readonly stands: Stands;
  /** The sheet it reads, where that is another, as it was called and as it is now. */
  readonly on: { readonly was: string; readonly is: string } | null;
}

/** The cells a reference names by themselves; null for a table's or a name's, which a formula reads wherever they are. */
function readBy(ref: FormulaRef): { readonly sheet: SheetKey | null; readonly area: Area } | null {
  switch (ref.kind) {
    case "cell":
    case "range":
      return { sheet: ref.sheet, area: ref.range };
    case "whole_cols":
      return { sheet: ref.sheet, area: { top: 1, bottom: MAX_ROWS, left: ref.first, right: ref.last } };
    case "whole_rows":
      return { sheet: ref.sheet, area: { top: ref.first, bottom: ref.last, left: 1, right: MAX_COLS } };
    default:
      return null;
  }
}

/** The words or the number typed in a cell; null for none. */
const typedIn = (c: CellModel): string | null => (c.formula === null && isFilled(c) ? JSON.stringify(c.input) : null);

type Where = (on: SheetModel, r: Area) => Stands | null;
/** `movedOut`, worked out once for a range that many formulas read. */
function whereStands(x: Sheets): Where {
  const known = new Map<string, Stands | null>();
  return (on, r) => {
    const key = `${String(on.key)} ${a1(r)}`;
    const had = known.get(key);
    if (had !== undefined) return had;
    const found = movedOut(x, on, r);
    known.set(key, found);
    return found;
  };
}

function stuckIn(x: Sheets, s: SheetModel, to: SheetModel, where: Where): Stuck[] {
  const byKey = new Map(x.was.sheets.map((o) => [o.key, o] as const));
  const { now } = x.rows(s);
  /** Whether a formula of a row that stayed reads one cell by its place in a list, and nothing beside it names the entry that stood there. */
  const readsPlace = (r: number, on: SheetModel, read: Area, stands: Stands): boolean => {
    if (now.get(r) !== r || read.top !== read.bottom || !wentOn(x, on, read, stands)) return false;
    const held = new Set(on.cells.row(read.top).flatMap((c) => typedIn(c) ?? []));
    return !s.cells.row(r).some((c) => held.has(typedIn(c) ?? ""));
  };
  return s.cells.rowNumbers().flatMap((r) => {
    const row = now.get(r);
    if (row === undefined || !sameRow(x, s, to, r, row)) return [];
    return s.cells.row(r).flatMap((c): Stuck[] => {
      const cell = c.formula === null ? undefined : cellNow(x, s, to, row, c.at.col);
      if (c.formula === null || cell?.formula?.stored !== c.formula.stored) return [];
      for (const ref of c.formula.refs) {
        const read = readBy(ref);
        const on = read === null ? undefined : byKey.get(read.sheet ?? s.key);
        if (read === null || on === undefined) continue;
        const stands = where(on, read.area);
        if (stands !== null && !readsPlace(r, on, read.area, stands)) return [{ cell, read: read.area, stands, on: on === s ? null : { was: on.name, is: x.now.get(on)?.name ?? on.name } }];
      }
      return [];
    });
  });
}

const cellsSaid = (all: readonly Stuck[]): string => {
  const ats = all.slice(0, NAMED).map(({ cell: { at } }) => a1({ top: at.row, bottom: at.row, left: at.col, right: at.col }));
  return all.length > NAMED ? `${ats.join(", ")} and ${all.length - NAMED} more` : listed(ats);
};

const MERGED = "merged cells";
interface Ruled {
  readonly what: string;
  /** What it does, whichever cells it stands on: Excel leaves one rule in many pieces where rows were copied. */
  readonly does: string;
  readonly at: readonly RangeAt[];
}
const wherever = (formulas: string): string => formulas.replaceAll(/(\$?\b[A-Z]{1,3})\d+/gu, "$1");
/** The areas a sheet's rules and charts hold, by what each is; not of a rule whose cells are gone, which does nothing. */
function areasOf(s: SheetModel): Ruled[] {
  return [
    ...s.conditional.flatMap((c) => (c.summary.includes("#REF!") ? [] : [{ what: `the colour rule "${c.summary}"`, does: wherever(c.summary), at: c.at }])),
    ...s.validations.map((v) => ({ what: v.type === "list" ? "a drop-down list" : "an input rule", does: [v.type, v.operator ?? "", wherever(v.formula1), wherever(v.formula2 ?? "")].join("|"), at: v.at })),
    ...(s.merges.length === 0 ? [] : [{ what: MERGED, does: MERGED, at: s.merges }]),
  ];
}
/** Whether pieces of one rule hold every row of an area between them. */
function holds(pieces: readonly Area[], { top, bottom, left, right }: Area): boolean {
  let next = top;
  for (const p of pieces.filter((a) => a.left <= left && a.right >= right).toSorted((a, b) => a.top - b.top)) if (p.top <= next) next = Math.max(next, p.bottom + 1);
  return next > bottom;
}

function rulesStuck(x: Sheets, s: SheetModel, to: SheetModel): string[] {
  // Merged cells that hide something since are named by what they hide.
  const hides = newlyHidden(s, to).length > 0;
  const ruled = areasOf(to);
  const now = new Set(ruled.flatMap((a) => a.at.flatMap((r) => [`${a.what} ${a1(r)}`, `${a.does} ${a1(r)}`])));
  const pieces = (does: string): Area[] => (does === MERGED ? [] : ruled.filter((a) => a.does === does).flatMap((a) => a.at));
  return areasOf(s).filter((a) => !(hides && a.what === MERGED)).flatMap(({ what, does, at }) => {
    const left = at.flatMap((r) => {
      // Another list on the cells where one stood is not that one.
      const stands = now.has(`${what} ${a1(r)}`) && now.has(`${does} ${a1(r)}`) ? movedOut(x, s, r, false) : null;
      return stands === null || now.has(`${what} ${a1(stands.at)}`) || holds(pieces(does), stands.at) ? [] : [[r, stands] as const];
    });
    const [first] = left;
    if (first === undefined) return [];
    const [range, { at: is, moved }] = first;
    const where = moved === "rows" ? `whose ${is.top === is.bottom ? `row is ${is.top}` : `rows are ${is.top} to ${is.bottom}`} now` : `whose cells are ${a1(is)} now`;
    return [`${moved} moved and left ${what} on ${a1(range)}, ${where}${left.length > 1 ? `, and ${left.length - 1} more` : ""}`];
  });
}

function chartsStuck(x: Sheets, s: SheetModel, to: SheetModel, read: (ref: string) => { readonly on: SheetModel; readonly area: Area } | null): string[] {
  return s.charts.flatMap((c) => {
    const same = to.charts.find((d) => d.title === c.title && d.series.map((y) => y.values).join() === c.series.map((y) => y.values).join());
    if (same === undefined) return [];
    for (const { values } of c.series) {
      const ref = values === null ? null : read(values);
      const stands = ref === null ? null : movedOut(x, ref.on, ref.area);
      if (ref !== null && stands !== null)
        return [`${stands.moved} moved, and the chart${c.title === null ? "" : ` "${c.title}"`} draws ${a1(ref.area, ref.on.name)}, whose figures stand in ${a1(stands.at, x.now.get(ref.on)?.name ?? ref.on.name)} now`];
    }
    return [];
  });
}

/** The formulas left as they were while the cells they read moved. */
export function stuckFormulas(x: Sheets): Set<CellModel> {
  const where = whereStands(x);
  return new Set([...x.now].flatMap(([s, to]) => stuckIn(x, s, to, where).map((k) => k.cell)));
}

export function shiftedIn(x: Sheets, read: (ref: string) => { readonly on: SheetModel; readonly area: Area } | null): Finding[] {
  const where = whereStands(x);
  return [...x.now].flatMap(([s, to]): Finding[] => {
    const at = `sheet "${to.name}"`;
    const stuck = stuckIn(x, s, to, where);
    const [first] = stuck;
    const formulas: Finding[] = first === undefined ? [] : [
      {
        key: `shifted formulas ${s.name}`,
        at: `${at}, ${cellsSaid(stuck)}`,
        seen: `${stuck.length === 1 ? "its formula reads" : "their formulas read"} other cells than before: ${first.stands.moved} moved and \`=${first.cell.formula?.stored ?? ""}\` stayed as it was, while what it read in ${a1(first.read, first.on?.was)} stands in ${a1(first.stands.at, first.on?.is)} now`,
        fix: `Make ${stuck.length === 1 ? "it read" : "each read"} the cells it read before`,
        rank: 1,
      },
    ];
    const rest = [...rulesStuck(x, s, to), ...chartsStuck(x, s, to, read)];
    return [
      ...formulas,
      ...rest.slice(0, NAMED).map((seen, k): Finding => ({
        ...{ key: `shifted ${s.name} ${seen.split(",")[0] ?? k}`, at, rank: 1 },
        seen,
        fix: "Move its range with the cells",
      })),
    ];
  });
}
