// A table's cells' fills and merges (diff/cell-looks.ts) as the receipt says them: one line for each row line, its
// cells by their place in the row. A merged cell's fill follows its merge and goes unsaid, as does a merge's first
// cell, which the cells merged into it name.
import type { GridCell } from "@agentic-office/contracts";
import type { ChangeLine, FolderBase, FolderChange, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, CellSet } from "@agentic-office/types";

/** Each cell's grid place and whether it continued a merge, by the cell's anchor. */
function cellsOf(base: FolderBase): Map<AnchorId, GridCell> {
  const out = new Map<AnchorId, GridCell>();
  for (const { block } of base.blocks.values())
    if (block.kind === "row") for (const g of block.grid) out.set(g.anchor, g);
  return out;
}

/** What one cell's ask did, or null when its row's other cells say it. */
function said(ask: CellSet, cell: GridCell | undefined): string | null {
  const place = `cell ${cell?.column ?? "?"}`;
  const was = cell !== undefined && cell.continues !== null;
  if (ask.merge === "continue") return `${place} merged into the cell above`;
  if (ask.merge === undefined && was) return null;
  const split = was && ask.merge !== undefined ? `${place} split from the cell above` : null;
  const fill =
    ask.fill === undefined
      ? null
      : ask.fill === "none"
        ? `${place}'s fill taken off`
        : `${place} shaded ${ask.fill}`;
  const words = [split, fill].filter((w): w is string => w !== null);
  return words.length === 0 ? null : words.join(", ");
}

/** The receipt's lines of a change of cells' fills and merges; null for any other change. */
export function cellLines(
  base: FolderBase,
  c: Extract<FolderChange, { c: "format" }>,
): ChangeLine[] | null {
  const op = c.ops[0];
  if (c.cellsAt === undefined || op?.op !== "set_table" || op.cells === undefined) return null;
  const cells = cellsOf(base);
  const byLine = new Map<string, { at: LineAt; words: string[] }>();
  op.cells.forEach((ask, i) => {
    const at = c.cellsAt?.[i] ?? c.at;
    const words = said(ask, cells.get(ask.anchor));
    if (words === null) return;
    const key = `${at.file}:${at.line}`;
    const line = byLine.get(key) ?? { at, words: [] };
    line.words.push(words);
    byLine.set(key, line);
  });
  return [...byLine.values()].map((l) => ({
    k: "op",
    at: l.at,
    anchor: c.anchor,
    words: l.words.join("; "),
    landed: null,
  }));
}
