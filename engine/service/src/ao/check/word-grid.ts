// A table of a Word file whose columns are all equally wide while its cells ask for other widths, as a script leaves it
// that sets each cell's width and not the columns'. Word draws the cells' widths, LibreOffice the columns'.
import type { OpenDocument } from "@agentic-office/contracts";
import { viewOf, type Named, type WTable } from "../../core/index.ts";
import { cellWidth, gridWidths } from "../../core/wml/index.ts";

export interface EvenGrid {
  /** Its place among the text's tables, from 0. */
  readonly at: number;
  /** What the cells of a row ask for, in points. */
  readonly cells: readonly number[];
}

/** A column this share of the table wider or narrower is seen. */
const SEEN = 0.05;
const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);

function askedFor(n: Named, table: WTable): EvenGrid["cells"] | null {
  const grid = gridWidths(n, table.at);
  const even = grid.length > 1 && Math.min(...grid) > 0 && Math.max(...grid) - Math.min(...grid) <= 0.01 * Math.max(...grid);
  if (!even) return null;
  // A row with a cell for each column: one with fewer has cells that span several.
  const rows = table.rows.flatMap((r) => {
    const own = r.cells.map((c) => cellWidth(n, c.at)).flatMap((w) => (w?.unit === "dxa" && w.value > 0 ? [w.value / 20] : []));
    return own.length === grid.length && r.cells.length === grid.length ? [own] : [];
  });
  const other = (own: readonly number[]): boolean => own.some((w) => Math.abs(w / sum(own) - 1 / own.length) >= SEEN);
  return rows.every(other) ? (rows[0] ?? null) : null;
}

export function evenGrids(doc: OpenDocument): EvenGrid[] {
  const body = viewOf(doc).wdoc.stories.find((s) => s.scope === "body");
  const tables = body?.blocks.filter((b) => b.k === "tbl") ?? [];
  return tables.flatMap((t, at) => {
    const cells = body === undefined ? null : askedFor(body.named, t);
    return cells === null ? [] : [{ at, cells }];
  });
}
