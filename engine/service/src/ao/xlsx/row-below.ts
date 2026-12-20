// A row line written right under a block's last row, where the folder showed no row, is a row of that block, and so is
// each row line written right under such a one: its cells are read from the block's left column, and the row takes the
// looks of the block's last row, as a `+ |` line's row takes the looks of the row above it, in each column of the block
// whose cell right under it has no look of its own. A block that ends in a total row takes none: a row under its total
// is no row of its data, and the receipt's `like` advice stands.
import { blockOf, type Block } from "./blocks.ts";
import type { Ctx } from "./diff-ctx.ts";
import type { Parsed } from "./parse.ts";
import { cellKey, rowKey } from "./sheet.ts";

/**
 * The block whose last row is right above `row`, or above the run of row lines the file writes where the folder showed
 * none that ends right above it, when the folder showed no row line at `row`.
 */
export function blockAbove(c: Ctx, row: number): Block | undefined {
  const shown = (n: number): boolean => c.base.entries.has(rowKey(n));
  if (shown(row)) return undefined;
  let last = row - 1;
  while (c.rows.has(last) && !shown(last)) last--;
  return c.base.blocks.find((b) => b.bottom === last);
}

/** The column a row line of the file at `row` starts at: its row's line's in the layout, else its block's left one. */
export function lineLeft(c: Ctx, row: number): number {
  const e = c.base.entries.get(rowKey(row));
  return e?.kind === "row" ? e.left : (blockOf(c.base.blocks, row) ?? blockAbove(c, row))?.left ?? 1;
}

/** Whether a row line of the file reaches the cell: a cell line of it the file no longer holds is that line's now. */
export function inRowLine(c: Ctx, row: number, col: number): boolean {
  const cells = c.rows.get(row);
  const left = lineLeft(c, row);
  return cells !== undefined && col >= left && col < left + cells.length;
}

/** The looks of the block's last row for a row line written under block `b`: one `like` for each column that takes one. */
export function looksFromAbove(c: Ctx, p: Extract<Parsed, { kind: "row" }>, b: Block): void {
  if (p.cells.every((t) => t === "")) return;
  for (const col of b.below)
    c.edits.push({
      kind: "look",
      sheet: c.sheet,
      target: { range: cellKey(p.row, col), like: cellKey(b.bottom, col) },
      from: { file: c.path, lines: [p.line], before: "", after: `looks from row ${b.bottom}` },
    });
}
