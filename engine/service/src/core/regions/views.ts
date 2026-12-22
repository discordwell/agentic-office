// One sheet of a read: its regions with their profiles, its form pairs, the cells above, beside and below its
// regions, a row window, and every cell the rows hold for X-B. A sheet with no region of high confidence, or with
// more than half its filled cells outside regions, is shown as X-B shows it.
import type {
  FormPair,
  SheetFooter,
  SheetReadInput,
  SheetView,
  ShownCell,
} from "@agentic-office/contracts";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { pageSaid } from "../printing/page-words.ts";
import type { CellModel, Region, SheetModel, WorkbookModel } from "../sml/model.ts";
import { regionView } from "./columns.ts";
import { isFilled } from "./grid.ts";
import { regionsOf } from "./regions.ts";
import { shownCell, type ShowContext } from "./shown.ts";
import { validationsOf } from "./validations.ts";
import { narrowColumns } from "./widths.ts";
import {
  inCols,
  rowWindow,
  spanOf,
  windowCells,
  windowRows,
  type Cols,
  type WindowContext,
} from "./window.ts";

/** Rows a read names in its next call: rows "10-69" after the map's first five. */
export const WINDOW_ROWS = 60;

export interface ViewPlan {
  /** The first row the read shows: 1 for the map and a read with no rows. */
  readonly start: number;
  readonly end: number;
  /** Rows of the window, at most. */
  readonly take: number;
  /** The map and a first read print the region's profiles, titles and forms. */
  readonly first: boolean;
  /** Only the sheet's line: a map with no room for the sheet. */
  readonly bare?: boolean;
  /** The columns a read asks for: `cols`, or the columns of `cells`. */
  readonly cols?: Cols;
}
export interface Built {
  readonly view: SheetView;
  readonly footer: SheetFooter["sheets"][number];
  readonly next: SheetReadInput | null;
  /** Cells X-A prints, and cells X-B prints. */
  readonly cells: { readonly xa: number; readonly xb: number };
  /** Rows the window could have shown. */
  readonly rows: number;
}

const inRange = (c: CellModel, r: Region): boolean =>
  c.at.row >= r.range.top &&
  c.at.row <= r.range.bottom &&
  c.at.col >= r.range.left &&
  c.at.col <= r.range.right;

interface Shape {
  readonly irregular: boolean;
  readonly filled: number;
}
const shapes = new WeakMap<WorkbookModel, WeakMap<SheetModel, Shape>>();

/** How many cells hold something, and whether its regions do not hold it: no region of high confidence, or most
 * filled cells outside them. A draft's model never changes, so both are kept per workbook and sheet, as regions are. */
function shapeOf(sheet: SheetModel, model: WorkbookModel): Shape {
  const book = shapes.get(model) ?? new WeakMap<SheetModel, Shape>();
  shapes.set(model, book);
  const hit = book.get(sheet);
  if (hit !== undefined) return hit;
  const regions = regionsOf(sheet, model);
  let filled = 0;
  let outside = 0;
  for (const row of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(row)) {
      if (!isFilled(c)) continue;
      filled++;
      if (!regions.some((r) => inRange(c, r))) outside++;
    }
  const shape = {
    irregular: !regions.some((r) => r.confidence === "high") || outside * 2 > filled,
    filled,
  };
  book.set(sheet, shape);
  return shape;
}

export function irregular(sheet: SheetModel, model: WorkbookModel): boolean {
  return shapeOf(sheet, model).irregular;
}

const frozenText = (sheet: SheetModel): string | null => panesText(sheet.frozen);

/** Frozen panes as a sheet line says them, "below row 4 and right of column A"; null when nothing is frozen. */
export function panesText(
  f: { readonly rows: number; readonly cols: number } | null,
): string | null {
  if (f === null || (f.rows === 0 && f.cols === 0)) return null;
  const below = f.rows > 0 ? `below row ${f.rows}` : "";
  const right =
    f.cols > 0
      ? `right of column ${formatA1({ top: 1, left: f.cols, bottom: 1, right: f.cols }, null).replace(/\d+$/u, "")}`
      : "";
  return [below, right].filter((s) => s !== "").join(" and ");
}

/** How the sheet prints when it is not as a new sheet prints; null when it is. */
function printText(p: SheetModel["print"]): string | null {
  const r = p.titleRows;
  const c = p.titleCols;
  const parts = [
    ...(r === null
      ? []
      : [
          r.first === r.last
            ? `row ${r.first} atop each page`
            : `rows ${r.first}:${r.last} atop each page`,
        ]),
    ...(c === null
      ? []
      : [
          c.first === c.last
            ? `column ${columnLetters(c.first)} at the left of each page`
            : `columns ${columnLetters(c.first)}:${columnLetters(c.last)} at the left of each page`,
        ]),
    ...(p.fitWidth ? ["one page wide"] : []),
    ...(p.landscape ? ["landscape"] : []),
    ...pageSaid(p.page).values(),
  ];
  return parts.length === 0 ? null : parts.join(", ");
}

/** Each column too narrow for a value it holds, as the sheet line flags it. */
function narrowOf(sheet: SheetModel, model: WorkbookModel): SheetView["narrow"] {
  return narrowColumns(model, sheet).map((n) => ({
    col: columnLetters(n.col),
    cells: n.cells,
    cut: n.cut,
    width: Math.round(n.width * 100) / 100,
    needs: n.needs,
  }));
}

/** The sheet's notes in reading order, their text on one line. */
function notesOf(sheet: SheetModel): SheetView["notes"] {
  return [...sheet.notes]
    .sort((a, b) => a.at.row - b.at.row || a.at.col - b.at.col)
    .map((n) => ({
      at: formatA1({ top: n.at.row, left: n.at.col, bottom: n.at.row, right: n.at.col }, null),
      author: n.author,
      text: n.text.replace(/\s+/gu, " ").trim(),
    }));
}

/** The sheet's charts as a read lists them. */
function chartsOf(sheet: SheetModel): SheetView["charts"] {
  return sheet.charts.map((c) => ({
    n: c.n,
    title: c.title,
    type: c.kind ?? c.plots.join(" and "),
    at: c.at === null ? null : formatA1(c.at, null),
    series: c.series,
    kept: c.why,
    axes: c.axes,
  }));
}

function filledCells(
  sheet: SheetModel,
  from: number,
  to: number,
  cols?: ViewPlan["cols"],
): CellModel[] {
  const out: CellModel[] = [];
  for (const row of sheet.cells.rowNumbers())
    if (row >= from && row <= to)
      for (const c of sheet.cells.row(row)) if (isFilled(c) && inCols(cols, c.at.col)) out.push(c);
  return out;
}

interface Sides {
  above: ShownCell[];
  outside: ShownCell[];
  below: ShownCell[];
}

function sides(cells: readonly CellModel[], regions: readonly Region[], show: ShowContext): Sides {
  const tables = regions.filter((r) => r.source !== "form");
  const span = tables.length > 0 ? tables : regions;
  const left = Math.min(...span.map((r) => r.range.left));
  const right = Math.max(...span.map((r) => r.range.right));
  const top = Math.min(...span.map((r) => r.range.top));
  const bottom = Math.max(...span.map((r) => r.range.bottom));
  const out: Sides = { above: [], outside: [], below: [] };
  for (const c of cells) {
    if (regions.some((r) => inRange(c, r))) continue;
    const within = c.at.col >= left && c.at.col <= right;
    const list =
      within && c.at.row < top ? out.above : within && c.at.row > bottom ? out.below : out.outside;
    list.push(shownCell(c, show));
  }
  return out;
}

function formPairs(
  sheet: SheetModel,
  forms: readonly Region[],
  show: ShowContext,
  from: number,
  to: number,
): FormPair[] {
  return forms.flatMap((f) => {
    const out: FormPair[] = [];
    for (let row = Math.max(f.data.first, from); row <= Math.min(f.data.last, to); row++) {
      const cells = sheet.cells.row(row).filter((c) => isFilled(c) && inRange(c, f));
      const [label, value] = cells;
      if (label !== undefined && value !== undefined)
        out.push({ label: shownCell(label, show), value: shownCell(value, show) });
    }
    return out;
  });
}

export interface ViewContext {
  readonly model: WorkbookModel;
  readonly sheet: SheetModel;
  readonly untrusted: ReadonlySet<string>;
}

/** A sheet the map has no room for: its sheet line, and the call that reads it. */
function bareView(ctx: ViewContext): Built {
  const { sheet } = ctx;
  const base = {
    sheet: sheet.name,
    used: sheet.used === null ? "" : formatA1(sheet.used, null),
    frozen: frozenText(sheet),
    print: printText(sheet.print),
    narrow: narrowOf(sheet, ctx.model),
    charts: chartsOf(sheet),
    notes: notesOf(sheet),
    ...validationsOf(ctx.model, sheet),
    filled: shapeOf(sheet, ctx.model).filled,
    cells: [],
  };
  const view: SheetView = {
    view: "regions",
    ...base,
    above: [],
    forms: [],
    regions: [],
    outside: [],
    window: null,
    below: [],
  };
  return {
    view,
    footer: { sheet: sheet.name, complete: false, first: null, last: null, of: null },
    next: { sheet: sheet.name },
    cells: { xa: 0, xb: 0 },
    rows: 0,
  };
}

function cellsView(ctx: ViewContext, plan: ViewPlan, show: ShowContext): Built {
  const { sheet } = ctx;
  const after = sheet.cells
    .rowNumbers()
    .filter((r) => r >= plan.start && sheet.cells.row(r).some(isFilled));
  const rows = after.filter((r) => r <= plan.end);
  const taken = rows.slice(0, plan.take);
  const last = taken.at(-1) ?? plan.start;
  const cells = filledCells(
    sheet,
    plan.start,
    taken.length === 0 ? plan.start - 1 : last,
    plan.cols,
  ).map((c) => shownCell(c, show));
  const complete = taken.length === after.length;
  const view: SheetView = {
    view: "cells",
    sheet: sheet.name,
    used: sheet.used === null ? "" : formatA1(sheet.used, null),
    frozen: frozenText(sheet),
    print: printText(sheet.print),
    narrow: narrowOf(sheet, ctx.model),
    charts: chartsOf(sheet),
    notes: notesOf(sheet),
    ...validationsOf(ctx.model, sheet),
    filled: shapeOf(sheet, ctx.model).filled,
    cells,
    more: !complete,
  };
  return {
    view,
    footer: {
      sheet: sheet.name,
      complete,
      first: taken[0] ?? null,
      last: taken.at(-1) ?? null,
      of: spanOf(sheet),
    },
    next: complete ? null : { sheet: sheet.name, rows: `${last + 1}-${last + WINDOW_ROWS}` },
    cells: { xa: cells.length, xb: cells.length },
    rows: rows.length,
  };
}

function regionsView(
  ctx: ViewContext,
  plan: ViewPlan,
  regions: readonly Region[],
  show: ShowContext,
): Built {
  const { sheet, model } = ctx;
  const tables = regions.filter((r) => r.source !== "form");
  const wctx: WindowContext = {
    model,
    sheet,
    regions: tables,
    untrusted: ctx.untrusted,
    cols: plan.cols ?? null,
  };
  const after = windowRows(wctx, plan.start);
  const eligible = after.filter((r) => r <= plan.end);
  const taken = eligible.slice(0, plan.take);
  const window = rowWindow(wctx, taken);
  const complete = taken.length === after.length;
  // A read whose rows hold no region row still shows the cells it names there, as G2:H4 above a region.
  const lastRow = complete
    ? Number.MAX_SAFE_INTEGER
    : (window?.last ?? (eligible.length === 0 ? plan.end : plan.start - 1));
  const shown = plan.first
    ? tables
    : tables.filter((r) => r.range.bottom >= plan.start && r.data.first <= lastRow);
  const allRows = (r: Region): boolean =>
    window !== null && window.first <= r.data.first && window.last >= r.data.last;
  const cells = filledCells(sheet, plan.start, lastRow, plan.cols);
  const s = sides(cells, regions, show);
  const forms = formPairs(
    sheet,
    regions.filter((r) => r.source === "form"),
    show,
    plan.start,
    lastRow,
  );
  const views = shown.map((region) =>
    regionView({ model, sheet, region, allRowsShown: allRows(region) }),
  );
  const view: SheetView = {
    view: "regions",
    sheet: sheet.name,
    used: sheet.used === null ? "" : formatA1(sheet.used, null),
    frozen: frozenText(sheet),
    print: printText(sheet.print),
    narrow: narrowOf(sheet, model),
    charts: chartsOf(sheet),
    notes: notesOf(sheet),
    ...validationsOf(model, sheet),
    filled: shapeOf(sheet, model).filled,
    above: plan.first ? s.above : [],
    forms,
    regions: views,
    outside: plan.first ? s.outside : [...s.above, ...s.outside],
    window,
    below: s.below,
    cells: cells.map((c) => shownCell(c, show)),
  };
  const totals = views.reduce((n, v) => n + (v.totals?.cells.length ?? 0), 0);
  const xa =
    windowCells(window) +
    totals +
    s.above.length +
    s.outside.length +
    s.below.length +
    forms.length * 2;
  const last = window?.last ?? plan.start;
  return {
    view,
    footer: {
      sheet: sheet.name,
      complete,
      first: window?.first ?? null,
      last: window?.last ?? null,
      of: spanOf(sheet),
    },
    next: complete ? null : { sheet: sheet.name, rows: `${last + 1}-${last + WINDOW_ROWS}` },
    cells: { xa, xb: cells.length },
    rows: eligible.length,
  };
}

/** The sheet as one read shows it under `plan`. */
export function sheetView(ctx: ViewContext, plan: ViewPlan): Built {
  const show: ShowContext = { model: ctx.model, sheet: ctx.sheet, untrusted: ctx.untrusted };
  const regions = [...regionsOf(ctx.sheet, ctx.model)].sort((a, b) => a.range.top - b.range.top);
  if (plan.bare === true) return bareView(ctx);
  if (ctx.sheet.kind !== "worksheet" && ctx.sheet.kind !== "macrosheet")
    return cellsView(ctx, plan, show);
  return irregular(ctx.sheet, ctx.model)
    ? cellsView(ctx, plan, show)
    : regionsView(ctx, plan, regions, show);
}
