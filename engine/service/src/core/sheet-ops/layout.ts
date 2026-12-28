// The layout a batch leaves: the column widths and frozen panes its format ops set, and each column where a cell the
// batch changed would show "###", or text it changed is cut off by a filled neighbour, widened to show it up to
// MAX_WIDTH; text only where the host widens it. A width the call names wins over the widening, which only ever widens.
// The rows it makes taller are in row-heights.ts.
import type {
  CellAt,
  ColumnWidth,
  FreezePanes,
  LinesSet,
  PrintSetup,
  RangeAt,
  SheetKey,
  XfIndex,
} from "@agentic-office/types";
import { newPaper } from "../printing/index.ts";
import { isFilled, valueOf } from "../regions/grid.ts";
import {
  cellNeed,
  columnWidth,
  MAX_WIDTH,
  cutOf,
  showsHashes,
  widthFor,
} from "../regions/widths.ts";
import { fitsPages, type CellModel, type PrintFacts, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import type { LineHidden } from "../sheet-write/layout.ts";
import { linesPlans } from "./lines-set.ts";
import { heightened, rewrapped, type RowChange } from "./row-heights.ts";

/** shown: so a number or date shows, not ###; text: so text is not cut off. */
export type WidthWhy = "set" | "fit" | "shown" | "text";
export interface ColumnChange {
  readonly col: number;
  readonly from: number;
  readonly to: number;
  readonly why: WidthWhy;
}
export interface Panes {
  readonly rows: number;
  readonly cols: number;
}
export interface SheetLayoutPlan {
  readonly sheet: SheetKey;
  readonly widths: readonly ColumnChange[];
  readonly heights?: readonly RowChange[];
  readonly hidden?: readonly LineHidden[];
  /** Set when an op froze or unfroze the sheet's panes and they differ from before; null is not frozen. */
  readonly frozen?: { readonly from: Panes | null; readonly to: Panes | null };
  /**
   * Set when an op changed how the sheet prints. paperChosen: a sheet filled from nothing for which no one named a paper;
   * rowsChosen: the header such a sheet repeats, where its set-up names no rows.
   */
  readonly print?: {
    readonly from: PrintFacts;
    readonly to: PrintFacts;
    readonly paperChosen?: true;
    readonly rowsChosen?: true;
  };
}
export interface LayoutAsk {
  /** Each width target, at its place after the batch's line ops. */
  readonly widths: readonly { readonly range: RangeAt; readonly width: ColumnWidth }[];
  /** The heights and the hiding asked of whole lines, where the batch leaves them. */
  readonly lines?: readonly LinesSet[];
  readonly freezes: readonly FreezePanes[];
  readonly prints: readonly PrintSetup[];
  /** The cells the batch wrote, filled or recalculated, where the batch leaves them. */
  readonly shown: readonly CellAt[];
  /** false: text cut off by a neighbour leaves its column as it is (DocPolicy.widenCutText). Absent: widened. */
  readonly widenText?: boolean;
  /** Columns of a width of their own that Excel does not fit to its figures stay as they are (DocPolicy.onlyAskedLayout). */
  readonly keepWidths?: boolean;
  /** The sheets the turn fills from nothing, whose paper is still to choose. Absent: none. */
  readonly fresh?: (sheet: SheetKey) => boolean;
}

const sheetOf = (m: WorkbookModel, k: SheetKey): SheetModel | undefined =>
  m.sheets.find((s) => s.key === k);

/** Text alone in its row, a title or a note line, runs across the empty cells beside it: fit leaves it out. */
function lone(sheet: SheetModel, c: CellModel): boolean {
  return valueOf(c)?.kind === "text" && sheet.cells.row(c.at.row).filter(isFilled).length === 1;
}

/**
 * The width that shows every value and header of the range's column `col`, up to MAX_WIDTH; null when it holds none.
 * Where a value needs more, a column already wider than MAX_WIDTH keeps its width, or the width that shows them all
 * when that is less: a fit never cuts off more of a value than the column did.
 */
function fitted(model: WorkbookModel, sheet: SheetModel, r: RangeAt, col: number): number | null {
  let need = 0;
  for (const row of sheet.cells.rowNumbers()) {
    if (row < r.top || row > r.bottom) continue;
    const c = sheet.cells.get(row, col);
    if (c === undefined || lone(sheet, c)) continue;
    need = Math.max(need, cellNeed(model, sheet, c)?.need ?? 0);
  }
  if (need === 0) return null;
  const all = widthFor(need, Infinity);
  return all <= MAX_WIDTH ? all : Math.max(MAX_WIDTH, Math.min(columnWidth(sheet, col), all));
}

const panesOf = (f: SheetModel["frozen"]): Panes | null =>
  f === null || (f.rows === 0 && f.cols === 0) ? null : f;
const samePanes = (a: Panes | null, b: Panes | null): boolean =>
  (a === null && b === null) ||
  (a !== null && b !== null && a.rows === b.rows && a.cols === b.cols);

/** The widths each sheet's columns take, by why, before the widening. */
function asked(model: WorkbookModel, ask: LayoutAsk): Map<SheetKey, Map<number, ColumnChange>> {
  const out = new Map<SheetKey, Map<number, ColumnChange>>();
  for (const t of ask.widths) {
    const sheet = sheetOf(model, t.range.sheet);
    if (sheet === undefined) continue;
    const cols = out.get(sheet.key) ?? new Map<number, ColumnChange>();
    out.set(sheet.key, cols);
    for (let col = t.range.left; col <= t.range.right; col++) {
      const to = t.width === "fit" ? fitted(model, sheet, t.range, col) : t.width;
      const from = columnWidth(sheet, col);
      if (to !== null) cols.set(col, { col, from, to, why: t.width === "fit" ? "fit" : "set" });
    }
  }
  return out;
}

export const samePrint = (a: PrintFacts, b: PrintFacts): boolean =>
  a.fitWidth === b.fitWidth &&
  a.landscape === b.landscape &&
  JSON.stringify(a.page) === JSON.stringify(b.page) &&
  JSON.stringify(a.titleRows) === JSON.stringify(b.titleRows) &&
  JSON.stringify(a.titleCols) === JSON.stringify(b.titleCols);

/**
 * A set-up as its sheet reads once it is written: a sheet fitted to pages has no scale of its own, and a header or a
 * footer of the first page or of even pages has an empty one beside it where none is set.
 */
function settled(p: PrintFacts): PrintFacts {
  const g = p.page;
  const pair = (a: string | null, b: string | null): string | null => (a === null && b !== null ? "" : a);
  const page = {
    ...g,
    scale: fitsPages(p) ? null : g.scale,
    firstHeader: pair(g.firstHeader, g.firstFooter),
    firstFooter: pair(g.firstFooter, g.firstHeader),
    evenHeader: pair(g.evenHeader, g.evenFooter),
    evenFooter: pair(g.evenFooter, g.evenHeader),
  };
  return { ...p, page };
}

/** The book with each sheet on the paper the batch names for it, which the sheets it names none for go by. */
function onPapers(model: WorkbookModel, prints: readonly PrintSetup[]): WorkbookModel {
  const named = new Map(prints.map((p) => [p.sheet, p.page?.paper ?? null]));
  const sheets = model.sheets.map((s): SheetModel => {
    const size = named.get(s.key) ?? null;
    return size === null ? s : { ...s, paper: { ...s.paper, size, fixed: true } };
  });
  return { ...model, sheets };
}

/** Each sheet whose print set-up an op changes, from what it has to what it will have. */
function printPlans(
  model: WorkbookModel,
  { prints, fresh }: LayoutAsk,
): Map<SheetKey, SheetLayoutPlan["print"]> {
  const out = new Map<SheetKey, SheetLayoutPlan["print"]>();
  const book = onPapers(model, prints);
  for (const p of prints) {
    const sheet = sheetOf(model, p.sheet);
    if (sheet === undefined) continue;
    const from = sheet.print;
    const was = out.get(p.sheet)?.to ?? from;
    const to = settled({
      titleRows: p.titleRows === undefined ? was.titleRows : p.titleRows,
      titleCols: p.titleCols === undefined ? was.titleCols : p.titleCols,
      fitWidth: p.fitWidth ?? was.fitWidth,
      landscape: p.landscape ?? was.landscape,
      page: { ...was.page, ...p.page },
    });
    const paper = to.page.paper ?? newPaper(book, sheet, fresh);
    const chosen = fresh?.(p.sheet) === true && sheetOf(book, p.sheet)?.paper.fixed === false;
    if (samePrint(from, to)) out.delete(p.sheet);
    else
      out.set(p.sheet, {
        from,
        to: { ...to, page: { ...to.page, paper } },
        ...(chosen ? { paperChosen: true } : {}),
      });
  }
  return out;
}

/** Each column where a cell the batch changed shows "###" or text cut off, widened; a named width left as named. */
function widened(
  model: WorkbookModel,
  ask: LayoutAsk,
  widths: Map<SheetKey, Map<number, ColumnChange>>,
): void {
  const text = ask.widenText !== false;
  for (const at of ask.shown) {
    const sheet = sheetOf(model, at.sheet);
    const c = sheet?.cells.get(at.row, at.col);
    if (sheet === undefined || c === undefined) continue;
    const was = widths.get(sheet.key)?.get(at.col);
    if (was?.why === "set" || was?.why === "fit") continue;
    if (ask.keepWidths === true && sheet.cols.get(at.col)?.size != null && !sheet.fitted.has(at.col)) continue;
    const cut = text ? cutOf(model, sheet, c) : null;
    const why = showsHashes(model, sheet, c) ? "shown" : cut !== null ? "text" : null;
    if (why === null) continue;
    const cols = widths.get(sheet.key) ?? new Map<number, ColumnChange>();
    widths.set(sheet.key, cols);
    const from = columnWidth(sheet, at.col);
    // Text that runs over empty cells needs its column only as wide as what they leave.
    const need = (why === "text" ? cut?.need : null) ?? cellNeed(model, sheet, c)?.need ?? 0;
    const to = widthFor(need);
    if (to > from && (was === undefined || to > was.to))
      cols.set(at.col, { col: at.col, from, to, why });
  }
}

export function planLayout(model: WorkbookModel, ask: LayoutAsk): SheetLayoutPlan[] {
  const widths = asked(model, ask);
  widened(model, ask, widths);
  const heights = heightened(model, [...ask.shown, ...rewrapped(model, widths)], widths);
  const lines = linesPlans(model, ask.lines ?? [], widths);
  const frozen = new Map<SheetKey, SheetLayoutPlan["frozen"]>();
  for (const f of ask.freezes) {
    const from = panesOf(sheetOf(model, f.sheet)?.frozen ?? null);
    const to = f.rows === 0 && f.cols === 0 ? null : { rows: f.rows, cols: f.cols };
    if (!samePanes(from, to)) frozen.set(f.sheet, { from, to });
    else frozen.delete(f.sheet);
  }
  const prints = printPlans(model, ask);
  const keys = new Set([...widths.keys(), ...heights.keys(), ...lines.keys(), ...frozen.keys(), ...prints.keys()]);
  return [...keys].flatMap((sheet): SheetLayoutPlan[] => {
    const cols = [...(widths.get(sheet)?.values() ?? [])]
      .filter((c) => c.to !== c.from)
      .sort((a, b) => a.col - b.col);
    // A height asked for is the row's, whatever its text needs.
    const tall = new Map([...(heights.get(sheet) ?? []), ...(lines.get(sheet)?.heights ?? [])]);
    const rows = [...tall.values()].sort((a, b) => a.row - b.row);
    const hidden = lines.get(sheet)?.hidden ?? [];
    const f = frozen.get(sheet);
    const p = prints.get(sheet);
    if (cols.length === 0 && rows.length === 0 && hidden.length === 0 && f === undefined && p === undefined) return [];
    return [
      {
        sheet,
        widths: cols,
        ...(rows.length === 0 ? {} : { heights: rows }),
        ...(hidden.length === 0 ? {} : { hidden }),
        ...(f === undefined ? {} : { frozen: f }),
        ...(p === undefined ? {} : { print: p }),
      },
    ];
  });
}
