// A table cell's width as Word lays it out: fixed in twentieths of a point (dxa) or in fiftieths of a percent of
// the table's width (pct). Word sizes a row by its cells' widths, not by the grid, so a row's cells are read
// together. An auto or nil width, none, or a width written as "50%" is not fixed.
import { attr, child, children, intAttr, type Named } from "./names.ts";

/** A table's grid column widths in twentieths of a point, from its w:tblGrid. */
export function gridWidths(n: Named, tbl: number): number[] {
  const grid = child(n, tbl, "w:tblGrid");
  if (grid < 0) return [];
  return children(n, grid)
    .filter((c) => n.name[c] === "w:gridCol")
    .map((c) => intAttr(n, c, "w", "w") ?? 0);
}

export type WidthUnit = "dxa" | "pct";
export interface FixedWidth {
  readonly unit: WidthUnit;
  readonly value: number;
}

/** Cell `tc`'s fixed width, or null. */
export function cellWidth(n: Named, tc: number): FixedWidth | null {
  const tcPr = child(n, tc, "w:tcPr");
  const tcW = tcPr < 0 ? -1 : child(n, tcPr, "w:tcW");
  if (tcW < 0) return null;
  const unit = attr(n, tcW, "w", "type") ?? "dxa";
  const value = intAttr(n, tcW, "w", "w");
  return (unit === "dxa" || unit === "pct") && value !== null ? { unit, value } : null;
}

/** The one fixed unit of cells `tcs` and the sum of their widths; null when a cell has none or two units differ. */
export function rowWidth(n: Named, tcs: readonly number[]): FixedWidth | null {
  const widths = tcs.map((tc) => cellWidth(n, tc));
  const unit = widths[0]?.unit;
  if (unit === undefined || widths.some((x) => x?.unit !== unit)) return null;
  return { unit, value: widths.reduce((a, x) => a + (x?.value ?? 0), 0) };
}

/** One side's margin from a w:tcMar or w:tblCellMar `mar`, by its element names; null where it sets none. */
export function sideMargin(n: Named, mar: number, names: readonly string[]): number | null {
  for (const name of names) {
    const el = mar < 0 ? -1 : child(n, mar, name);
    if (el < 0) continue;
    const type = attr(n, el, "w", "type") ?? "dxa";
    const w = Number(attr(n, el, "w", "w"));
    if (type === "nil") return 0;
    if (type === "dxa" && Number.isFinite(w)) return w;
  }
  return null;
}
