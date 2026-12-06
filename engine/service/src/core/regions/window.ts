// Row windows: the rows a read shows of a sheet's regions, as a table of the regions' columns, each cell as Excel
// shows it and each departing cell flagged. A window shows data rows and total rows, but the one a total line of
// this result prints; at most 2,000 cells. Every column of a region prints, as RowWindow has no field to name columns
// left out.
import type { LineSpan, RowLine, RowWindow } from "@agentic-office/contracts";
import { columnLetters, formatA1 } from "@agentic-office/types";
import type { CellModel, ColumnProfile, Region, SheetModel, WorkbookModel } from "../sml/model.ts";
import { departureFlag } from "./columns.ts";
import { isFilled } from "./grid.ts";
import { inGroup } from "./groups.ts";
import { NOT_COMPUTED, shownText } from "./shown.ts";

/** The most cells one read prints. */
export const CELL_CAP = 2_000;
/** A column with blanks in at most this share of its rows flags each blank. */
const MOSTLY_FILLED = 0.8;

export interface WindowContext {
  readonly model: WorkbookModel;
  readonly sheet: SheetModel;
  /** The regions with rows, top to bottom; forms are not among them. */
  readonly regions: readonly Region[];
  readonly untrusted: ReadonlySet<string>;
  /** The columns a read asks for, or null for every column. */
  readonly cols: Cols | null;
}

/** The columns a read asks for: one span or several, "A:G,S", in order. */
export type Cols = readonly { readonly left: number; readonly right: number }[];

/** Whether a read that asks for `cols` shows column `col`; one that asks for none shows every column. */
export const inCols = (cols: Cols | null | undefined, col: number): boolean =>
  cols == null || cols.some((s) => col >= s.left && col <= s.right);

/** Whether a window from `first` prints the region's profiles, and so its total line (the renderer's rule). */
export function printsProfiles(r: Region, first: number): boolean {
  return first <= r.data.first || first > r.data.last;
}

/** The rows a window from `first` may show, in order: data rows, and the total rows but the one a total line of this
 * result prints. */
export function windowRows(ctx: WindowContext, first: number): number[] {
  const out: number[] = [];
  for (const r of ctx.regions) {
    const lined = printsProfiles(r, first) ? r.totalRow : null;
    for (const row of ctx.sheet.cells.rowNumbers()) {
      if (row < Math.max(first, r.data.first) || row > r.range.bottom || row === lined) continue;
      if (
        ctx.sheet.cells
          .row(row)
          .some((c) => isFilled(c) && c.at.col >= r.range.left && c.at.col <= r.range.right)
      )
        out.push(row);
    }
  }
  return [...new Set(out)].sort((a, b) => a - b);
}

function regionOfRow(ctx: WindowContext, row: number): Region | undefined {
  return ctx.regions.find((r) => row >= r.data.first && row <= r.range.bottom);
}

function profileAt(r: Region | undefined, col: number): ColumnProfile | undefined {
  return r?.columns.find((p) => p.col === col);
}

function mostlyFilled(p: ColumnProfile, r: Region): boolean {
  const rows = r.data.last - r.data.first + 1;
  return p.role !== "formula" && p.blanks.rows.length > 0 && p.filled >= MOSTLY_FILLED * rows;
}

function cellOf(ctx: WindowContext, c: CellModel, r: Region | undefined): RowLine["cells"][number] {
  const p = profileAt(r, c.at.col);
  const d = p?.departures.find((x) => x.at.row === c.at.row && x.at.col === c.at.col);
  let shown = shownText(c, ctx.model).shown;
  const grouped = p !== undefined && inGroup(p.group, ctx.sheet.cells, c.at.row);
  if (c.input.kind === "formula" && !grouped && d === undefined)
    shown = `${c.input.text} → ${shown}`;
  const at = formatA1({ top: c.at.row, left: c.at.col, bottom: c.at.row, right: c.at.col }, null);
  if (c.input.kind === "formula" && ctx.untrusted.has(at)) shown = `${shown} (${NOT_COMPUTED})`;
  // A spill's member holds only its anchor's result: it is no typed value.
  if (c.role === "spill_member" || c.role === "array_member") shown = `${shown} (spilled)`;
  return {
    col: columnLetters(c.at.col),
    shown,
    flag: d === undefined || p === undefined ? null : departureFlag(d, p),
  };
}

function rowLine(ctx: WindowContext, row: number, columns: readonly number[]): RowLine {
  const r = regionOfRow(ctx, row);
  const cells: RowLine["cells"][number][] = [];
  for (const col of columns) {
    const c = ctx.sheet.cells.get(row, col);
    const p = profileAt(r, col);
    if (isFilled(c)) cells.push(cellOf(ctx, c, r));
    else if (r !== undefined && p !== undefined && row <= r.data.last) {
      const d = p.departures.find((x) => x.at.row === row && x.at.col === col);
      if (d !== undefined)
        cells.push({ col: columnLetters(col), shown: "", flag: departureFlag(d, p) });
      else if (mostlyFilled(p, r) && blankRow(ctx, r, row))
        cells.push({ col: columnLetters(col), shown: "", flag: "empty" });
    }
  }
  return { row, cells, hidden: ctx.sheet.rows.get(row)?.hidden === true };
}

/** A data row with other cells filled: a blank in it is a blank, not a section row's gap. */
function blankRow(ctx: WindowContext, r: Region, row: number): boolean {
  const filled = ctx.sheet.cells
    .row(row)
    .filter((c) => isFilled(c) && c.at.col >= r.range.left && c.at.col <= r.range.right);
  return filled.length > 1;
}

/** The window's columns: those of the regions its rows lie in that the read asks for, each with its header. */
function windowColumns(
  ctx: WindowContext,
  rows: readonly number[],
): { columns: number[]; labels: string[] } {
  const regions = ctx.regions.filter((r) =>
    rows.some((row) => row >= r.data.first && row <= r.range.bottom),
  );
  const left = Math.min(...regions.map((r) => r.range.left));
  const right = Math.max(...regions.map((r) => r.range.right));
  const columns: number[] = [];
  const labels: string[] = [];
  for (let col = left; col <= right; col++) {
    if (!inCols(ctx.cols, col)) continue;
    const header = regions
      .map((r) => profileAt(r, col)?.header)
      .find((h) => h !== undefined && h !== null);
    columns.push(col);
    labels.push(
      header === undefined || header === null
        ? columnLetters(col)
        : `${columnLetters(col)} ${header}`,
    );
  }
  return { columns, labels };
}

/** The rows the sheet's content spans: its used range's first to last row. */
export const spanOf = (sheet: SheetModel): LineSpan | null =>
  sheet.used === null ? null : { first: sheet.used.top, last: sheet.used.bottom };

/** A window of the given rows, or null when there are none. */
export function rowWindow(ctx: WindowContext, rows: readonly number[]): RowWindow | null {
  const first = rows[0];
  const last = rows.at(-1);
  if (first === undefined || last === undefined) return null;
  const cols = windowColumns(ctx, rows);
  return {
    first,
    last,
    of: spanOf(ctx.sheet) ?? { first, last },
    columns: cols.labels,
    rows: rows.map((r) => rowLine(ctx, r, cols.columns)),
  };
}

/** The cells a window prints. */
export function windowCells(w: RowWindow | null): number {
  return w === null ? 0 : w.rows.reduce((n, r) => n + r.cells.length, 0);
}
