// Rows a save adds that a formula beside them leaves out: a total or a lookup of the workbook reads a range of cells
// that ends right above the new rows, or starts right below them, so their figures are in no total and nothing on the
// sheet shows it. Excel leaves such a range as it was, and so does the save; the receipt gives the range to write. A
// formula the save itself wrote reads what its line says, and is not named.
import { totalAbove } from "../../core/refs/widen.ts";
import { isFilled, regionsOf } from "../../core/regions/index.ts";
import type { CellModel, FormulaInfo, Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1, quoteSheet, type Area } from "@agentic-office/types";
import { origin } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";
import { labelsTotal } from "./joins-why.ts";
import { editsBySheet } from "./now-named.ts";
import { writtenCells } from "./written-cells.ts";

/** Formulas named one by one for a run of rows; past this many the rest are counted. */
const NAMED = 3;
const names = (s: string): ReadonlySet<string> => new Set(s.split(" "));
const LOOKUPS = names("INDEX MATCH XMATCH VLOOKUP HLOOKUP XLOOKUP LOOKUP FILTER SORT UNIQUE OFFSET");
const TOTALS = names(
  "SUM SUMIF SUMIFS SUMPRODUCT SUBTOTAL AGGREGATE PRODUCT AVERAGE AVERAGEIF AVERAGEIFS MEDIAN MIN MAX MINIFS MAXIFS COUNT COUNTA COUNTIF COUNTIFS",
);
/** Functions that leave the totals among what they read out of theirs. */
const OF_SECTIONS = names("SUBTOTAL AGGREGATE");
/** Functions that read a text as much as a number. */
const TEXTS = names("COUNTA COUNTIF COUNTIFS");
const uses = (f: FormulaInfo, of: ReadonlySet<string>): boolean => f.functions.some((n) => of.has(n));
const totals = (f: FormulaInfo): boolean => uses(f, TOTALS) && !uses(f, LOOKUPS);

/** A range of two rows or more that a formula reads, and the formula's cell. */
interface Reads {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
  readonly formula: FormulaInfo;
  readonly area: Area;
  /** Whether each of top, left, bottom and right carries $. */
  readonly dollars: readonly [boolean, boolean, boolean, boolean];
}
/** A range that leaves out the new rows first to last, right under it or right above it. */
interface LeftOut {
  readonly reads: Reads;
  readonly side: "under" | "above";
  readonly first: number;
  readonly last: number;
}

const readsOf = (after: WorkbookModel, on: SheetModel): Reads[] =>
  after.sheets.flatMap((sheet) =>
    sheet.cells.rowNumbers().flatMap((n) =>
      sheet.cells.row(n).flatMap((cell): Reads[] => {
        const formula = cell.formula;
        if (formula === null || cell.role !== "own") return [];
        return formula.refs.flatMap((r): Reads[] =>
          r.kind === "range" && (r.sheet ?? sheet.key) === on.key && r.range.top < r.range.bottom
            ? [{ sheet, cell, formula, area: r.range, dollars: r.absolute }]
            : [],
        );
      }),
    ),
  );

const inRows = (a: Area, row: number): boolean => row >= a.top && row <= a.bottom;
const overlapCols = (a: Area, b: Area): boolean => a.left <= b.right && b.left <= a.right;
const overlap = (a: Area, b: Area): boolean => a.top <= b.bottom && b.top <= a.bottom && overlapCols(a, b);

/** The first and the last of the filled cells side by side in a row that `a`'s columns are among. */
function blockOf(on: SheetModel, a: Area, row: number): readonly [left: number, right: number] {
  let [left, right] = [a.left, a.right];
  while (left > 1 && isFilled(on.cells.get(row, left - 1))) left--;
  while (isFilled(on.cells.get(row, right + 1))) right++;
  return [left, right];
}

/** Two rows hold values of the same kinds in the cells side by side that `a`'s columns are among. */
function alike(on: SheetModel, a: Area, row: number, other: number): boolean {
  const kind = (r: number, col: number): string | null => {
    const c = on.cells.get(r, col);
    return isFilled(c) ? (c.input.kind === "text" ? "text" : "value") : null;
  };
  const [left, right] = blockOf(on, a, row);
  for (let col = left; col <= right; col++) if (kind(row, col) !== kind(other, col)) return false;
  return true;
}

/** The rows one sheet's part of a save adds: those it inserted, and by row the columns of empty cells it filled. */
class Added {
  readonly #before: SheetModel;
  readonly #sheet: SheetModel;
  /** The row or column a line of the saved sheet was before the save; null for a new one. */
  readonly #was: (n: number, axis: "rows" | "cols") => number | null;
  readonly #filled = new Map<number, Set<number>>();

  constructor(was: SheetModel, sheet: SheetModel, edits: readonly SheetEdit[]) {
    const moves = edits.filter((e) => e.kind === "insert" || e.kind === "delete");
    const known = new Map<string, number | null>();
    this.#before = was;
    this.#sheet = sheet;
    this.#was = (n, axis) => {
      const key = `${axis}${n}`;
      const had = known.get(key);
      if (had !== undefined) return had;
      const from = origin(n, axis, moves);
      known.set(key, from);
      return from;
    };
    for (const { row, col } of writtenCells(edits)) {
      const [r, c] = [this.#was(row, "rows"), this.#was(col, "cols")];
      if (r === null || c === null || isFilled(was.cells.get(r, c))) continue;
      this.#filled.set(row, (this.#filled.get(row) ?? new Set()).add(col));
    }
  }

  inserted(row: number): boolean {
    return row >= 1 && this.#was(row, "rows") === null;
  }

  /** The row was there and held a number in the range's columns. */
  stood(row: number, { area }: Reads): boolean {
    const old = this.#was(row, "rows");
    return old !== null && this.#before.cells.row(old).some((c) => c.at.col >= area.left && c.at.col <= area.right && c.input.kind === "number");
  }

  /** The row is new and holds, in the range's columns, a cell its formula would take in. */
  figures(row: number, r: Reads): boolean {
    const typed = this.#filled.get(row);
    if (row < 1 || (typed === undefined && !this.inserted(row))) return false;
    const text = uses(r.formula, TEXTS) || !totals(r.formula);
    return this.#sheet.cells.row(row).some((c) => {
      if (c.at.col < r.area.left || c.at.col > r.area.right || !isFilled(c)) return false;
      if (!this.inserted(row) && typed?.has(c.at.col) !== true) return false;
      const number = c.input.kind === "number" || (c.formula !== null && c.cached?.kind === "number");
      // A formula of several rows, as a section's own total on its label's row, is no figure of the list.
      const own = c.formula?.refs.some((x) => x.kind === "range" && x.range.top < x.range.bottom && overlapCols(x.range, r.area));
      return (number || (text && c.formula === null)) && own !== true;
    });
  }
}

/**
 * The formula reads a window of the rows it stands among, as a running sum or a mean of three months does, or stands in
 * the new rows first to last: it totals no list. Each row's share of one total, with $ on both rows, is no window.
 */
function windowed(r: Reads, on: SheetModel, first: number, last: number): boolean {
  const { row, col } = r.cell.at;
  if (r.sheet.key !== on.key) return false;
  if (row >= first && row <= last) return true;
  if ((r.dollars[0] && r.dollars[2]) || !inRows(r.area, row)) return false;
  const same = (n: number): boolean => on.cells.get(n, col)?.formula?.relative === r.formula.relative;
  return row === r.area.bottom || same(row - 1) || same(row + 1);
}

/** Whether all that the row under a range holds stands beside the cells of its last row that lie next to one another: it is a row of another list there. */
function isBesideOnly(on: SheetModel, row: number, a: Area): boolean {
  const held = on.cells.row(row).filter(isFilled);
  const [left, right] = blockOf(on, a, a.bottom);
  return held.length > 0 && held.every((c) => c.at.col < left || c.at.col > right);
}

/** The new rows right under or right above the range that it leaves out, or null. */
function besides(r: Reads, side: "under" | "above", added: Added, on: SheetModel, lists: readonly Region[]): LeftOut | null {
  const step = side === "under" ? 1 : -1;
  const next = side === "under" ? r.area.bottom + 1 : r.area.top - 1;
  const list = lists.find((g) => overlap(g.range, r.area));
  const holds = (row: number): boolean =>
    row !== list?.headerRow && added.figures(row, r) && totalAbove(on, row) === null && !labelsTotal(on, row, list?.range ?? r.area);
  let end = next;
  while (holds(end)) end += step;
  if (end === next) {
    // Rows put in under a range with no figure yet are for one; with figures further down they head a section of it.
    if (side === "above" || !added.inserted(next) || totalAbove(on, next) !== null || isBesideOnly(on, next, r.area)) return null;
    while (added.inserted(end) && !added.figures(end, r)) end += step;
    if (added.inserted(end)) return null;
  }
  const [first, last] = side === "under" ? [next, end - 1] : [end + 1, next];
  if (windowed(r, on, first, last)) return null;
  // Cells typed in a sheet's own rows are of the range's list only where they read as one more row of it.
  const joined = list !== undefined && inRows(list.range, r.area.top) && inRows(list.range, next);
  const edge = side === "under" ? r.area.bottom : r.area.top;
  return added.inserted(next) || joined || alike(on, r.area, edge, next) ? { reads: r, side, first, last } : null;
}

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** The range with the new rows it leaves out. */
const grownOf = (x: LeftOut): Area => ({
  ...x.reads.area,
  ...(x.side === "under" ? { bottom: x.last } : { top: x.first }),
});
/** `a` as `x`'s formula writes its range, each $ kept, with the sheet's name where the formula is on another. */
function areaText(x: LeftOut, on: SheetModel, a: Area): string {
  const [top, left, bottom, right] = x.reads.dollars.map((d) => (d ? "$" : ""));
  const area = `${left}${columnLetters(a.left)}${top}${a.top}:${right}${columnLetters(a.right)}${bottom}${a.bottom}`;
  return x.reads.sheet.key === on.key ? area : `${quoteSheet(on.name)}!${area}`;
}
/** The ranges of `x`'s formula that leave the rows out, as it reads them. */
const readBy = (all: readonly LeftOut[], on: SheetModel): string => listed(all.map((x) => areaText(x, on, x.reads.area)));

/** "D2 totals D3:D5, which ends right above it; to count it, make that D3:D6", for the formulas that read one range. */
function rangeSaid(formulas: readonly (readonly LeftOut[])[], on: SheetModel): string {
  const all = formulas[0] ?? [];
  const [one] = all;
  if (one === undefined) return "";
  const them = one.first === one.last ? "it" : "them";
  const ats = formulas.flatMap(([x]) => {
    if (x === undefined) return [];
    const { row, col } = x.reads.cell.at;
    return [formatA1({ top: row, bottom: row, left: col, right: col }, x.reads.sheet.key === on.key ? null : x.reads.sheet.name)];
  });
  const who = ats.length > NAMED ? [...ats.slice(0, NAMED), `${ats.length - NAMED} more`] : ats;
  const grown = all.map((x) => areaText(x, on, grownOf(x)));
  const several = all.length > 1;
  const where = one.side === "under" ? `${several ? "end" : "ends"} right above` : `${several ? "start" : "starts"} right below`;
  const total = totals(one.reads.formula);
  const verb = `${total ? "total" : "read"}${ats.length === 1 ? "s" : ""}`;
  return `${listed(who)} ${verb} ${readBy(all, on)}, which ${where} ${them}; to ${total ? `count ${them}` : `take ${them} in`}, make ${several ? "those" : "that"} ${listed(grown)}`;
}

/** A run of new rows that formulas leave out, in the parts of its line. */
export interface RowsLeftOut {
  readonly sheet: SheetModel;
  /** "row 6" or "rows 6 to 9". */
  readonly rows: string;
  readonly one: boolean;
  /** Whether no total at all counts them. */
  readonly none: boolean;
  /** Each range with the formulas that read it and what to make of it. */
  readonly said: string;
  /** The formulas that leave them out, with their sheets. */
  readonly formulas: readonly { readonly sheet: SheetModel; readonly cell: CellModel }[];
}

/** Each run of new rows of `on` that formulas leave out, by row. */
function sheetRuns(before: WorkbookModel, after: WorkbookModel, on: SheetModel, added: Added, wrote: (r: Reads) => boolean): RowsLeftOut[] {
  const all = readsOf(after, on);
  const lists = regionsOf(on, after);
  const read = new Map(before.sheets.map((s) => [s.key, s] as const));
  /** The formula stood there before and left out the same row, with other figures in it. */
  const leftBefore = ({ reads, side, first, last }: LeftOut): boolean => {
    const { sheet, cell, formula } = reads;
    return read.get(sheet.key)?.cells.get(cell.at.row, cell.at.col)?.formula?.stored === formula.stored && added.stood(side === "under" ? first : last, reads);
  };
  const out = all.filter((r) => !wrote(r)).flatMap((r) =>
    (["under", "above"] as const).flatMap((side) => besides(r, side, added, on, lists) ?? []).filter((x) => !leftBefore(x)),
  );
  // One answer for each run and the columns read: a list may have a share of its total on every row.
  const known = new Map<string, Reads[]>();
  const counting = (x: LeftOut): Reads[] => {
    const { left, right } = x.reads.area;
    const key = `${x.first}:${x.last}:${left}:${right}`;
    const had = known.get(key);
    if (had !== undefined) return had;
    const found = all.filter(
      (r) =>
        totals(r.formula) &&
        inRows(r.area, x.first) &&
        overlapCols(r.area, x.reads.area) &&
        !windowed(r, on, x.first, x.last),
    );
    known.set(key, found);
    return found;
  };
  // A figure another total counts is in its place, the next quarter's beside this one's or the year's, but where that
  // is this range grown, a total mended alone, or a SUBTOTAL of all the sections, which leaves their own totals out.
  const elsewhere = (x: LeftOut): boolean => {
    const { top, bottom } = grownOf(x);
    return counting(x).some(
      (r) => !uses(r.formula, OF_SECTIONS) && !(r.area.top === top && r.area.bottom === bottom),
    );
  };
  // A formula's other ranges of the same rows grow with this one: SUMIF's, which reads the kinds beside the amounts.
  const byCell = Map.groupBy(all, (r) => r.cell);
  const withOthers = (x: LeftOut): LeftOut[] => {
    const edge = (a: Area): number => (x.side === "under" ? a.bottom : a.top);
    const its = byCell.get(x.reads.cell)?.filter((r) => edge(r.area) === edge(x.reads.area)) ?? [];
    return its.map((reads) => ({ ...x, reads }));
  };
  const cellOf = ({ reads: r, side }: LeftOut): string => `${String(r.sheet.key)}!${r.cell.at.row},${r.cell.at.col},${side}`;
  const runs = Map.groupBy(out.filter((x) => !elsewhere(x)), (x) => `${x.first}:${x.last}`);
  const byRow = [...runs.values()].sort(([a], [b]) => (a?.first ?? 0) - (b?.first ?? 0));
  return byRow.flatMap((run) => {
    const [one] = run;
    if (one === undefined) return [];
    const rows = one.first === one.last ? `row ${one.first}` : `rows ${one.first} to ${one.last}`;
    const none = run.some((x) => totals(x.reads.formula)) && run.every((x) => counting(x).length === 0);
    const formulas = [...Map.groupBy(run, cellOf).values()].flatMap(([x]) => (x === undefined ? [] : [withOthers(x)]));
    const ranges = Map.groupBy(
      formulas,
      (xs) => `${String(totals(xs[0]?.reads.formula ?? one.reads.formula))} ${xs[0]?.side ?? ""} ${readBy(xs, on)}`,
    );
    const said = [...ranges.values()].slice(0, NAMED).map((xs) => rangeSaid(xs, on));
    const rest = [...ranges.values()].slice(NAMED).reduce((n, xs) => n + xs.length, 0);
    const more = rest === 0 ? "" : `; and ${rest} more ${rest === 1 ? "formula" : "formulas"}`;
    return [
      {
        ...{ sheet: on, rows, one: one.first === one.last, none, said: `${said.join("; ")}${more}` },
        formulas: formulas.flatMap(([x]) => (x === undefined ? [] : [{ sheet: x.reads.sheet, cell: x.reads.cell }])),
      },
    ];
  });
}

/** The receipt's line for a run of new rows a total or a lookup leaves out, with the range that takes them in. */
export const leftOutLine = (x: RowsLeftOut): string =>
  `${x.sheet.name} ${x.rows} ${x.one ? "is" : "are"} ${x.none ? "in no total" : "left out"}: ${x.said}`;

/**
 * The runs of new rows a total or a lookup leaves out; `edits` are those the save wrote, `named` the name the saved
 * workbook gives a sheet of theirs.
 */
export function rowsLeftOut(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: readonly SheetEdit[],
  named: (sheet: string) => string,
): RowsLeftOut[] {
  const of = editsBySheet(edits, named);
  const own = new Map(
    after.sheets.map((s) => [s.key, new Set(writtenCells(of(s)).map((c) => `${c.row}:${c.col}`))] as const),
  );
  const wrote = (r: Reads): boolean => own.get(r.sheet.key)?.has(`${r.cell.at.row}:${r.cell.at.col}`) === true;
  return after.sheets.flatMap((s) => {
    const was = before.sheets.find((x) => x.key === s.key);
    const mine = of(s);
    const adds = mine.some((e) => e.kind === "set" || e.kind === "fill" || (e.kind === "insert" && e.axis === "rows"));
    return was === undefined || s.kind !== "worksheet" || !adds ? [] : sheetRuns(before, after, s, new Added(was, s, mine), wrote);
  });
}
