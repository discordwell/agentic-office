// A row as a grid (doc.read with `grid`): each cell by its own anchor and grid columns, a cell that continues a
// vertical merge naming the cell above it, a header row said so, then each pending row and cell change under the
// row. A cell's paragraphs follow its columns, as on the plain row line; nested tables follow their row.
import type { PendingChange } from "../pending.ts";
import type { GridCell, RowBlock } from "../projection.ts";
import { pendingLine } from "./lines.ts";

/** A row shown has no deletion of its own, so these are the only kinds of its own change in RowBlock.pending. */
const OWN = new Set<PendingChange["kind"]>(["row_insertion", "row_format"]);

/** The row's own changes; the rest of RowBlock.pending is the rows left out just before it. */
function ownPending(row: RowBlock): PendingChange[] {
  return row.pending.filter((p) => OWN.has(p.kind));
}

/**
 * The lines of rows the accepted view leaves out, at their place among the rows: each its row deletion, with
 * the text it takes, then the changes it holds. They have no anchor: no tool names a row the view does not show.
 */
export function leftOutLines(changes: readonly PendingChange[], indent: string): string[] {
  return changes
    .filter((p) => !OWN.has(p.kind))
    .map((p) =>
      p.kind === "row_deletion"
        ? `${indent}deleted row · ${pendingLine(p).slice("↳ ".length)}`
        : `${indent}  ${pendingLine(p)}`,
    );
}

function columns(c: GridCell): string {
  return c.span === 1 ? `col ${c.column}` : `cols ${c.column}-${c.column + c.span - 1}`;
}

/** One cell of a grid row: `{cell} cols 2-3 · continues {above}: {p} text`. */
export function gridCellItem(c: GridCell, content: string): string {
  const merge = c.continues === null ? "" : ` · continues {${c.continues}}`;
  return `{${c.anchor}} ${columns(c)}${merge}:${content === "" ? "" : ` ${content}`}`;
}

/** The row's own pending changes and its cells', which the grid lists under the row. */
export function gridPending(row: RowBlock): PendingChange[] {
  return [...ownPending(row), ...row.grid.flatMap((c) => (c.pending === null ? [] : [c.pending]))];
}

/** A grid row's line and its ↳ lines; `contents` holds each cell's paragraph items, in grid order. */
export function gridRowLines(
  row: RowBlock,
  number: number,
  indent: string,
  contents: readonly string[],
): string[] {
  const header = row.header ? " · header" : "";
  const cells = row.grid.map((c, k) => `${gridCellItem(c, contents[k] ?? "")} |`);
  const line = `${indent}{${row.anchor}} row ${number}${header} | ${cells.join(" ")}`;
  return [line, ...gridPending(row).map((p) => `${indent}  ${pendingLine(p)}`)];
}
