// What a copy "with the figures empty" empties: each typed number, but one that labels its row or column (a year over
// a column, a number that starts its row), a setting (a rate its formulas read in one fixed cell, $B$1, or by a name),
// and a date or a time. Texts, formulas and looks stay.
import type { CellAt } from "@agentic-office/types";
import { formatKind, type CellModel, type Region, type SheetModel, type WorkbookModel } from "../../sml/index.ts";
import { regionsOf } from "../../regions/regions.ts";
import { refsOf } from "./copy-text.ts";

export interface Figures {
  readonly figures: readonly CellAt[];
  /** Typed numbers that stay, as a formula reads each in its fixed cell or by its name. */
  readonly settings: readonly CellAt[];
  /** Typed dates and times, which stay. */
  readonly dates: readonly CellAt[];
}

const within = (r: Region, at: CellAt): boolean =>
  at.row >= r.range.top && at.row <= r.range.bottom && at.col >= r.range.left && at.col <= r.range.right;

/** Whether a number names its row or its column: in the header or above the data, or first in a row that goes on. */
function labels(regions: readonly Region[], at: CellAt): boolean {
  const r = regions.find((x) => within(x, at));
  if (r === undefined) return false;
  const head = r.headerRow !== null && at.row <= r.headerRow;
  return head || (at.col === r.range.left && r.range.right > r.range.left);
}

/** The cells a formula of the sheet reads as one fixed cell, `$B$1`, and those a name stands for: "1:2" for B1. */
function fixedCells(sheet: SheetModel, model: WorkbookModel): Set<string> {
  const out = new Set<string>();
  for (const n of model.names)
    for (const r of n.refs)
      if (r.kind === "cell" && r.sheet === sheet.key) out.add(`${r.range.top}:${r.range.left}`);
  const own = (first: string | null | undefined): boolean =>
    first === undefined || first?.toLowerCase() === sheet.name.toLowerCase();
  for (const row of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(row))
      for (const { target: x, prefix } of refsOf(c.formula?.stored ?? ""))
        if (x.kind === "cell" && x.a.row.abs && x.a.col.abs && own(prefix?.first))
          out.add(`${x.a.row.n}:${x.a.col.n}`);
  return out;
}

export function figuresOf(sheet: SheetModel, model: WorkbookModel): Figures {
  const regions = regionsOf(sheet, model);
  const fixed = fixedCells(sheet, model);
  const figures: CellAt[] = [];
  const settings: CellAt[] = [];
  const dates: CellAt[] = [];
  const dated = (c: CellModel): boolean =>
    ["date", "time"].includes(formatKind(model.styles.xf(c.xf)?.code ?? "General"));
  for (const row of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(row)) {
      if (c.formula !== null || c.input.kind !== "number") continue;
      if (dated(c)) dates.push(c.at);
      else if (fixed.has(`${c.at.row}:${c.at.col}`)) settings.push(c.at);
      else if (!labels(regions, c.at)) figures.push(c.at);
    }
  return { figures, settings, dates };
}
