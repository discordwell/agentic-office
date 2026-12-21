// The cells of a sheet that print: those of its print area, or all of them, in a row and a column that shows.
import { columnLetters, type Area, type CellAt } from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../core/sml/index.ts";

/** "C3". */
export const cellName = (at: Pick<CellAt, "row" | "col">): string => `${columnLetters(at.col)}${at.row}`;

/** What a sheet prints of its cells: the ranges of its print area, all of them (null), or not known. */
function printedAreas(model: WorkbookModel, sheet: SheetModel): readonly Area[] | null | "unknown" {
  const name = model.names.find((n) => n.builtin === "print_area" && n.scope === sheet.key);
  if (name === undefined) return null;
  const areas = name.refs.flatMap((r) => (r.kind === "range" || r.kind === "cell" ? [r.range] : []));
  return areas.length === 0 || areas.length !== name.refs.length ? "unknown" : areas;
}

/** The cells of a sheet that print, in a row and a column that shows. */
export function printedCells(model: WorkbookModel, sheet: SheetModel): CellModel[] {
  const areas = printedAreas(model, sheet);
  if (areas === "unknown") return [];
  const within = ({ row, col }: CellModel["at"]): boolean =>
    areas === null || areas.some((a) => row >= a.top && row <= a.bottom && col >= a.left && col <= a.right);
  return sheet.cells.rowNumbers().flatMap((r) =>
    sheet.rows.get(r)?.hidden === true
      ? []
      : sheet.cells.row(r).filter((c) => sheet.cols.get(c.at.col)?.hidden !== true && within(c.at)),
  );
}
