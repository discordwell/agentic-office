// What an insert finds in the base: the detected region or Excel table whose data rows it lands in, and whether it
// lands right after the last of them, or right under its header at the first, where rule 6 grows every span of exactly
// those rows, and at their end each of its header and them, a table with no totals row among them (parts/tables.ts). Rows inserted right above a row that totals the rows above it, a section's subtotal
// inside a region as much as the region's own total row, join those rows: rule 6 grows every span of exactly them.
// Rule 6 runs only on a table, on a region of high confidence and on one the insert's sender names; for any other the
// receipt notes range_not_widened with the call that widens each formula.
// A row put in is one of the whole sheet, and goes into the lists its cells are of: of several side by side, those whose
// columns the insert writes in; where it writes in none, those it parts, and only at the end of each those it stands
// under. The others get no formula and no look of theirs, and nothing that spans them grows.
import type { SheetReceiptNote } from "@agentic-office/contracts";
import type { DraftRev, InsertLines } from "@agentic-office/types";
import { isCounted, regionsOf, sideLists } from "../regions/index.ts";
import type { Region, SheetModel, WorkbookModel } from "../sml/index.ts";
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
}

/** A list beside the one the new rows go into; `under`: they stand under its last row, and not between two of its own. */
export interface Beside {
  readonly left: number;
  readonly right: number;
  readonly under: boolean;
}

/** A list of the sheet: a region, or one of several side by side in it, with its last row of data and its last of all. */
interface Listed {
  readonly region: Region;
  readonly left: number;
  readonly right: number;
  readonly last: number;
  readonly bottom: number;
}

function listsOf(model: WorkbookModel, sheet: SheetModel, region: Region): Listed[] {
  const { range, data, source } = region;
  const lists = source === "detected" ? sideLists(sheet, model, { ...range, data }) : [];
  if (lists.length === 0) return [{ region, left: range.left, right: range.right, last: data.last, bottom: range.bottom }];
  return lists.map((l) => ({ region, left: l.left, right: l.right, last: Math.min(data.last, l.totalled ? l.last - 1 : l.last), bottom: l.last }));
}

/** The region with those of its lists alone that new rows go into. */
function narrowed(r: Region, lists: readonly Listed[]): Region {
  const [left, right] = [Math.min(...lists.map((l) => l.left)), Math.max(...lists.map((l) => l.right))];
  return {
    id: r.id,
    sheet: r.sheet,
    range: { ...r.range, left, right, bottom: Math.max(...lists.map((l) => l.bottom)) },
    source: r.source,
    get confidence() {
      return r.confidence;
    },
    title: r.title,
    headerRow: r.headerRow,
    data: { first: r.data.first, last: Math.max(...lists.map((l) => l.last)) },
    totalRow: r.totalRow,
    get keyColumn() {
      return r.keyColumn;
    },
    get labelColumns() {
      return r.labelColumns;
    },
    get columns() {
      return r.columns.filter((p) => lists.some((l) => l.left <= p.col && p.col <= l.right));
    },
  };
}

/** What new rows go into, and what they go past. */
function rowsLand(model: WorkbookModel, sheet: SheetModel, ins: InsertLines): { readonly region: Region; readonly beside: readonly Beside[] } | null {
  const row = ins.before;
  const near = regionsOf(sheet, model).filter((r) => r.source !== "form" && r.range.top < row && row <= r.range.bottom + 1);
  const all = near.length === 0 ? [] : near.flatMap((r) => listsOf(model, sheet, r));
  const joins = all.filter((l) => joined(l.region, ins) && row <= l.last + 1);
  const cols = new Set([...(ins.values ?? []).flatMap((v) => Object.keys(v).map(Number)), ...(ins.writes ?? [])]);
  const written = joins.filter((l) => [...cols].some((c) => l.left <= c && c <= l.right));
  const parted = joins.filter((l) => row <= l.last);
  const into = written.length > 0 ? written : parted.length > 0 ? parted : joins;
  const region = into[0]?.region;
  if (region === undefined) return null;
  const own = into.filter((l) => l.region === region);
  const beside = all.filter((l) => !into.includes(l)).map(({ left, right, last }) => ({ left, right, under: row > last }));
  return { region: own.length === all.filter((l) => l.region === region).length ? region : narrowed(region, own), beside };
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

/**
 * The rows first..row-1 when row `row` totals them: a formula cell of it reads a range of its own column, on its own
 * sheet, that ends right above it and starts higher; one in the columns of `beside` is another list's.
 */
export function totalAbove(sheet: SheetModel, row: number, beside: readonly Beside[] = []): Grow | null {
  for (const c of sheet.cells.row(row)) {
    const f = c.formula;
    if (f == null || c.role !== "own" || isIn(beside, c.at.col)) continue;
    for (const r of f.refs) {
      if (r.kind !== "range" || (r.sheet !== null && r.sheet !== sheet.key)) continue;
      const a = r.range;
      if (a.left === c.at.col && a.right === c.at.col && a.bottom === row - 1 && a.top < a.bottom)
        return { first: a.top, last: a.bottom };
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
  const lands = ins.axis === "rows" ? rowsLand(model, sheet, ins) : cols === undefined ? null : { region: cols, beside: [] };
  if (lands === null) return null;
  const { region, beside } = lands;
  const end = ins.axis === "rows" && ins.before === region.data.last + 1;
  const { headerRow } = region;
  const { first, last } = region.data;
  // A span from the header row to the last data row, a name over the list or a lookup's, ends with the list as well.
  const header = end && headerRow === first - 1 ? { header: headerRow } : {};
  const only = beside.length === 0 ? {} : { cols: [region.range.left, region.range.right] as const };
  const data = end || topOf(region, ins) ? { first, last, ...header, ...only } : null;
  const above = ins.axis === "rows" ? totalAbove(sheet, ins.before, beside) : null;
  const total = above === null ? null : { ...above, ...only };
  // A total of the very rows the region holds, with the region's header over them.
  const span = total === null || (total.first === data?.first && total.last === data.last) ? data : total;
  // A table says itself which rows are its own, and a pivot table which it counts.
  const sure = region.confidence === "high" || region.source === "excel_table" || ins.ofList === true || isCounted(model, region);
  return { region, grow: sure ? span : null, notWidened: sure ? null : span, beside };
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
