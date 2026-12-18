// A row line written right under a block's last row, where the folder showed no row, is a row of that block: its cells
// are read from the block's left column, and the row takes the looks of the row above it, as a `+ |` line's row does,
// in each column of the block whose cell there has no look of its own. A block that ends in a total row takes none: a
// row under its total is no row of its data, and the receipt's `like` advice stands.
import type { Block } from "./blocks.ts";
import type { Ctx } from "./diff-ctx.ts";
import type { Parsed } from "./parse.ts";
import { cellKey, rowKey } from "./sheet.ts";

/** The block whose last row is right above `row`, when the folder showed no row line at `row`. */
export const blockAbove = (c: Ctx, row: number): Block | undefined =>
  c.base.entries.has(rowKey(row)) ? undefined : c.base.blocks.find((b) => b.bottom + 1 === row);

/** The looks of the row above for a row line written under block `b`: one `like` for each column that takes one. */
export function looksFromAbove(c: Ctx, p: Extract<Parsed, { kind: "row" }>, b: Block): void {
  if (p.cells.every((t) => t === "")) return;
  for (const col of b.below)
    c.edits.push({
      kind: "look",
      sheet: c.sheet,
      target: { range: cellKey(p.row, col), like: cellKey(p.row - 1, col) },
      from: { file: c.path, lines: [p.line], before: "", after: `looks from row ${p.row - 1}` },
    });
}
