// A row line with more cells than its block has columns. One cell too many puts every cell after it a column off, and
// the last in a column the block does not have, so the line is refused whole, with its count and the block's. Where the
// block's heading line has as many cells, the save adds the column and the line is right; so is a formula past the last
// column, put beside the block, where the column itself holds none that a cell too many would have moved there.
import { columnLetters, formatA1 } from "@agentic-office/types";
import { blockOf, type Block } from "./blocks.ts";
import { problem, type Ctx } from "./diff-ctx.ts";
import type { Parsed } from "./parse.ts";
import { blockAbove } from "./row-below.ts";
import { cellKey } from "./sheet.ts";

type RowLine = Extract<Parsed, { kind: "row" | "new_row" }>;

/** The cells of a line up to its last that holds anything. */
const countOf = (cells: readonly string[]): number =>
  cells.findLastIndex((t) => t.trim() !== "") + 1;

/**
 * The block a row line at `row` belongs to: the one its row is in, or right above it; one further up is another table. A
 * heading over rows no block holds, as a second table's under the first, makes them a block of their own, as wide as
 * they are.
 */
function blockAt(c: Ctx, row: number): Block | undefined {
  const left = c.under.get(row);
  const own = c.headed.find((a) => a.left === left && a.top <= row && row <= a.bottom);
  if (own !== undefined && !c.base.blocks.some((b) => b.left === left && b.top <= own.bottom && own.top <= b.bottom))
    return undefined;
  return blockOf(c.base.blocks, row) ?? blockAbove(c, row);
}

/** Whether all the line holds past the block's last column are formulas, and that column has none in the row next to it. */
function formulasBeside(c: Ctx, p: RowLine, row: number, b: Block): boolean {
  const width = b.right - b.left + 1;
  const past = p.cells.slice(width).filter((t) => t.trim() !== "");
  const above = p.kind === "row" ? row - 1 : row;
  const next = above > (b.header ?? 0) && above >= b.top ? above : row + 1;
  const last = c.rows.get(next)?.[width - 1] ?? c.named.get(cellKey(next, b.right))?.text ?? "";
  const filled = c.ranges.some(
    ({ area: a }) => a.top <= next && a.bottom >= next && a.left <= b.right && a.right >= b.right,
  );
  return past.every((t) => t.trim().startsWith("=")) && !filled && !last.trim().startsWith("=");
}

/**
 * Whether the row line at `row`, or the `+ |` line under it, has more cells than its block has columns, each such line
 * refused with what to write.
 */
export function tooWide(c: Ctx, p: RowLine, row: number): boolean {
  const b = blockAt(c, row);
  const count = countOf(p.cells);
  if (b === undefined || count <= b.right - b.left + 1) return false;
  if (formulasBeside(c, p, row, b)) return false;
  const head = b.header ?? b.top;
  if ((p.kind === "row" && p.row === head) || countOf(c.rows.get(head) ?? []) >= count) return false;
  const [first, last, next] = [b.left, b.right, b.right + 1].map(columnLetters);
  const heading = b.header === null ? "" : `, give it a heading on row ${b.header}'s line`;
  const alone =
    p.kind === "row"
      ? `, or write its cell on a line of its own, \`${cellKey(p.row, b.right + 1)}: ${p.cells[b.right - b.left + 1] ?? ""}\``
      : "";
  const line = `${p.kind === "row" ? p.row : "+"} | ${p.cells.join(" | ")}`;
  problem(
    c,
    p,
    line,
    `it has ${count} cells, and the block ${formatA1(b, null)} it is a row of has ${b.right - b.left + 1} columns, ${first} to ${last}: take out the cell too many, so that each stands in its own column; where a new column ${next} is meant${heading}${alone}`,
  );
  return true;
}
