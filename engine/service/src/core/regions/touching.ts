// Values that print against the next column's text: a cell drawn against its right edge, a number or date under
// General alignment or one set right, with no indent, beside a cell drawn against its left edge, text under General
// or set left, with no indent. Only the cells' padding parts them, so a reader takes "02 Jan 2026" and "Q1" as one:
// "02 Jan 2026 Q1".
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { shownText } from "./shown.ts";

/** A column whose right-drawn values touch the next column's left-drawn text. */
export interface Touching {
  /** The right-drawn column, from 1; the left-drawn one is the next. */
  readonly col: number;
  /** The rows where they touch, ascending, each with the two texts as shown. */
  readonly rows: readonly { readonly row: number; readonly left: string; readonly right: string }[];
}

/** The edge a cell's text is drawn against, or null for centred, indented or other text. */
export function edgeOf(c: CellModel, model: WorkbookModel): "left" | "right" | null {
  const a = model.styles.classOf(c.xf)?.align;
  if ((a?.indent ?? 0) > 0) return null;
  const h = a?.horizontal ?? "general";
  if (h === "left" || h === "right") return h;
  if (h !== "general") return null;
  const v = c.cached ?? c.input;
  return v.kind === "number" ? "right" : v.kind === "text" ? "left" : null;
}

const shown = (c: CellModel, model: WorkbookModel): string => shownText(c, model).shown.trim();

export function touchingColumns(model: WorkbookModel, sheet: SheetModel): Touching[] {
  const by = new Map<number, Touching["rows"][number][]>();
  for (const row of sheet.cells.rowNumbers()) {
    if (sheet.rows.get(row)?.hidden === true) continue;
    const cells = sheet.cells.row(row);
    for (const [i, c] of cells.entries()) {
      const next = cells[i + 1];
      if (next?.at.col !== c.at.col + 1 || sheet.cols.get(next.at.col)?.hidden === true) continue;
      if (sheet.cols.get(c.at.col)?.hidden === true) continue;
      if (edgeOf(c, model) !== "right" || edgeOf(next, model) !== "left") continue;
      const [left, right] = [shown(c, model), shown(next, model)];
      if (left === "" || right === "") continue;
      const list = by.get(c.at.col) ?? [];
      list.push({ row, left, right });
      by.set(c.at.col, list);
    }
  }
  return [...by].map(([col, rows]) => ({ col, rows })).sort((a, b) => a.col - b.col);
}
