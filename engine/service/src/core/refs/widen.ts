// What an insert finds in the base: the detected region or Excel table whose data rows it lands in, and whether it
// lands right after the last of them, or right under its header at the first, where rule 6 grows every span of exactly
// those rows, and at their end each of its header and them, a table with no totals row among them (parts/tables.ts).
// Rows inserted right above a row that totals the rows above it, a section's subtotal inside a region as much as the
// region's own total row, join those rows, and so do rows right under a section's heading: rule 6 grows every span of
// exactly them.
// Rule 6 runs only on a table, on a region of high confidence and on one the insert's sender names; for any other the
// receipt notes range_not_widened with the call that widens each formula.
// A row put in is one of the whole sheet, and goes into the lists its cells are of: of several side by side, those whose
// columns the insert writes in; where it writes in none, those it parts, and only at the end of each those it stands
// under. The others get no formula and no look of theirs, and nothing that spans them grows.
import type { SheetReceiptNote } from "@agentic-office/contracts";
import type { DraftRev, InsertLines } from "@agentic-office/types";
import { isCounted, isFilled, listsIn, narrowed, regionsOf } from "../regions/index.ts";
import type { CellModel, Region, SheetModel, WorkbookModel } from "../sml/index.ts";
import type { Grow } from "./span.ts";
import type { Widened } from "./types.ts";

export interface Landing {
  /** The region the new lines join, whose formula columns and styles fill them. */
  readonly region: Region;
  /** Rule 6's span, when the insert lands right after the data of a region that is surely one. */
  readonly grow: Grow | null;
  /** The span rule 6 would grow were the region surely one: Excel's rule, and the notes. */
  readonly notWidened: Grow | null;
  /** The lists beside that the new rows go past, and do not go into. */
  readonly beside: readonly Beside[];
  /** Of each new row that is of some of the lists alone, the others, which it goes past. */
  readonly rows: readonly (readonly Beside[])[];
}

/** A list beside the one the new rows go into; `under`: they stand under its headings or its last row, and not between two of its own. */
export interface Beside {
  readonly left: number;
  readonly right: number;
  readonly under: boolean;
}

/** A list of the sheet: a region, or one of several side by side in its rows, with its last row of data and its last of all. */
interface Listed {
  readonly region: Region;
  readonly left: number;
  readonly right: number;
  readonly last: number;
  readonly bottom: number;
  /** Whether rows put in before `row` are of its own. */
  readonly takes: boolean;
}

function listsOf(model: WorkbookModel, sheet: SheetModel, region: Region, ins: InsertLines): Listed[] {
  const { range, data, headerRow } = region;
  const lists = listsIn(sheet, model, region);
  if (lists.length === 0) return [{ region, left: range.left, right: range.right, last: data.last, bottom: range.bottom, takes: joined(region, ins) }];
  const top = headerRow === null ? data.first : data.first - 1;
  return lists.map((l) => ({ region, left: l.left, right: l.right, last: l.end, bottom: l.last, takes: ins.before > top && ins.before <= l.end + 1 }));
}

/** What new rows go into, and what they go past; `rows`: of each that writes in one of several of these lists, the others. */
type Lands = Pick<Landing, "region" | "beside" | "rows">;

function rowsLand(model: WorkbookModel, sheet: SheetModel, ins: InsertLines): Lands | null {
  const row = ins.before;
  const all = regionsOf(sheet, model)
    .filter((r) => r.source !== "form" && r.range.top < row)
    .flatMap((r) => { const lists = listsOf(model, sheet, r, ins); return row <= Math.max(r.range.bottom, ...lists.map((l) => l.bottom)) + 1 ? lists : []; });
  const joins = all.filter((l) => l.takes);
  const written = (cols: readonly number[]): Listed[] => joins.filter((l) => cols.some((c) => l.left <= c && c <= l.right));
  const byRow = (ins.values ?? []).map((v) => written(Object.keys(v).map(Number)));
  const own = joins.filter((l) => byRow.some((ls) => ls.includes(l)) || written(ins.writes ?? []).includes(l));
  const parted = joins.filter((l) => row <= l.last);
  const into = own.length > 0 ? own : parted.length > 0 ? parted : joins;
  const region = into[0]?.region;
  if (region === undefined) return null;
  const besides = (lists: readonly Listed[]): Beside[] => all.filter((l) => !lists.includes(l)).map((l) => ({ left: l.left, right: l.right, under: row > l.last || row === l.region.data.first }));
  const its = into.filter((l) => l.region === region);
  const isWhole = its.length === all.filter((l) => l.region === region).length;
  return { region: isWhole ? region : narrowed(region, its.map((l) => ({ left: l.left, right: l.right, end: l.last, last: l.bottom }))), beside: besides(into), rows: byRow.map((ls) => (ls.length === 0 || ls.length === into.length ? [] : besides(ls))) };
}

/** Whether a column is one of a list's beside. */
export const isIn = (beside: readonly Beside[], col: number): boolean => beside.some((l) => l.left <= col && col <= l.right);

/** An Excel table takes every row inserted from its first data row to just after its last, and a column only inside
 * it, as its holder grows it (parts/tables.ts). */
export function joined(r: Region, ins: InsertLines): boolean {
  if (r.source === "form") return false;
  const table = r.source === "excel_table";
  if (ins.axis === "cols")
    return ins.before > r.range.left && ins.before <= r.range.right + (table ? 0 : 1);
  // A table joins from just below its own first row, a region from just below its header: a headerless one's first
  // row is a data row, and an insert there moves the region rather than joining it.
  const top = table ? r.range.top : r.headerRow === null ? r.data.first : r.data.first - 1;
  return ins.before > top && ins.before <= r.data.last + 1;
}

/** The rows a formula cell totals: it reads a range of its own column, on its own sheet, that ends right above it and starts higher. */
function totalled(sheet: SheetModel, c: CellModel | undefined): Grow | null {
  if (c?.formula == null || c.role !== "own") return null;
  for (const r of c.formula.refs) {
    if (r.kind !== "range" || (r.sheet !== null && r.sheet !== sheet.key)) continue;
    const a = r.range;
    if (a.left === c.at.col && a.right === c.at.col && a.bottom === c.at.row - 1 && a.top < a.bottom)
      return { first: a.top, last: a.bottom };
  }
  return null;
}

/** The rows first..row-1 when row `row` totals them; a total in the columns of `beside` is another list's. */
export function totalAbove(sheet: SheetModel, row: number, beside: readonly Beside[] = []): Grow | null {
  for (const c of sheet.cells.row(row)) {
    const rows = isIn(beside, c.at.col) ? null : totalled(sheet, c);
    if (rows !== null) return rows;
  }
  return null;
}

/** The rows row..last when they are a section's right under its heading, a row with nothing over their figures, and the row below totals them. */
function totalUnder(sheet: SheetModel, row: number, beside: readonly Beside[]): Grow | null {
  if (!sheet.cells.row(row - 1).some(isFilled)) return null;
  for (const { at } of sheet.cells.row(row)) {
    if (isIn(beside, at.col) || isFilled(sheet.cells.get(row - 1, at.col))) continue;
    for (let n = row + 1; isFilled(sheet.cells.get(n, at.col)); n++) {
      const rows = totalled(sheet, sheet.cells.get(n, at.col));
      if (rows?.first === row) return rows;
    }
  }
  return null;
}

/** Whether rows inserted at a region's first data row go right under its header, its first data rows now. */
export const topOf = (r: Region, ins: InsertLines): boolean =>
  ins.axis === "rows" && r.headerRow !== null && ins.before === r.data.first;

/** The region an insert joins, or null: outside every region, or arm wb-noclass, a plain insert. */
export function landingOf(
  model: WorkbookModel,
  sheet: SheetModel,
  ins: InsertLines,
  classes: boolean,
): Landing | null {
  if (!classes) return null;
  const cols = ins.axis === "cols" ? regionsOf(sheet, model).find((r) => joined(r, ins)) : undefined;
  const lands: Lands | null = ins.axis === "rows" ? rowsLand(model, sheet, ins) : cols === undefined ? null : { region: cols, beside: [], rows: [] };
  if (lands === null) return null;
  const { region, beside, rows } = lands;
  const end = ins.axis === "rows" && ins.before === region.data.last + 1;
  const { headerRow } = region;
  const { first, last } = region.data;
  // A span from the header row to the last data row, a name over the list or a lookup's, ends with the list as well.
  const header = end && headerRow === first - 1 ? { header: headerRow } : {};
  const only = beside.length === 0 ? {} : { cols: [region.range.left, region.range.right] as const };
  const data = end || topOf(region, ins) ? { first, last, ...header, ...only } : null;
  const above = ins.axis === "rows" ? (totalAbove(sheet, ins.before, beside) ?? totalUnder(sheet, ins.before, beside)) : null;
  const total = above === null ? null : { ...above, ...only };
  // A total of the very rows the region holds, with the region's header over them.
  const span = total === null || (total.first === data?.first && total.last === data.last) ? data : total;
  // A table says itself which rows are its own, and a pivot table which it counts.
  const sure = region.confidence === "high" || region.source === "excel_table" || ins.ofList === true || isCounted(model, region);
  return { region, grow: sure ? span : null, notWidened: sure ? null : span, beside, rows };
}

/** One range_not_widened note per formula cell rule 6 would have grown, with the set that widens it. */
export function notWidenedNotes(
  model: WorkbookModel,
  widened: readonly Widened[],
  draft: DraftRev,
): SheetReceiptNote[] {
  return widened.flatMap((w) => {
    const bang = w.at.lastIndexOf("!");
    if (w.cell === undefined || bang < 0) return [];
    const sheet = model.sheets.find((s) => s.key === w.cell?.sheet)?.name ?? w.at.slice(0, bang);
    return [
      {
        note: "range_not_widened",
        range: w.at,
        call: {
          tool: "sheet.set",
          input: {
            base: draft,
            sheet,
            cells: [{ at: w.at.slice(bang + 1), expect: w.from, value: w.to }],
          },
        },
      },
    ];
  });
}
