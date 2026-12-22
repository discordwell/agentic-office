// A row line with more cells than its block has columns. One cell too many puts every cell after it a column off, and
// the last in a column the block does not have, so the line is refused whole, with its count and the block's. Where the
// block's heading row has as many cells, the save adds the column and the line is right; so is a formula past the last
// column, put beside the block, where the column itself holds none that a cell too many would have moved there.
import { columnLetters, formatA1 } from "@agentic-office/types";
import { blockOf } from "./blocks.ts";
import { problem, type Ctx } from "./diff-ctx.ts";
import type { Headed, Parsed } from "./parse.ts";
import { blockAbove } from "./row-below.ts";
import { cellKey } from "./sheet.ts";

type RowLine = Extract<Parsed, { kind: "row" | "new_row" }>;

/** The cells of a line up to its last that holds anything. */
const countOf = (cells: readonly string[]): number =>
  cells.findLastIndex((t) => t.trim() !== "") + 1;

/**
 * The block a row line at `row` belongs to: the one its row is in, or right above it; one further up is another table. A
 * heading over rows no block holds, a new sheet's or a second table's under the first, makes them a block of their own,
 * of the columns it names, with the rows its lines go on to under them.
 */
function blockAt(c: Ctx, row: number): Headed | undefined {
  const own = c.under.get(row);
  const held = blockOf(c.base.blocks, row) ?? blockAbove(c, row);
  if (own === undefined || row < own.top || (row > own.bottom && held !== undefined)) return held;
  const laid = c.base.blocks.some((b) => b.left === own.left && b.top <= own.bottom && own.top <= b.bottom);
  return laid ? held : own;
}

/** Whether all the line holds past the block's last column are formulas, and that column has none in the row next to it. */
function formulasBeside(c: Ctx, p: RowLine, row: number, b: Headed): boolean {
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

/** Whether the row `head` reaches `count` cells: by its row line, or by the last one's line of its own. */
function headsAll(c: Ctx, b: Headed, head: number, count: number): boolean {
  if (countOf(c.rows.get(head) ?? []) >= count) return true;
  const own = c.named.get(cellKey(head, b.left + count - 1))?.text ?? "";
  return own.trim() !== "";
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
  if ((p.kind === "row" && p.row === head) || headsAll(c, b, head, count)) return false;
  const line = `${p.kind === "row" ? p.row : "+"} | ${p.cells.join(" | ")}`;
  problem(c, p, line, wideSaid(b, p.cells, p.kind === "row" ? p.row : null));
  return true;
}

/** What the receipt says of a line of `b` with cells past its last column, `row` null for a `+ |` line. */
export function wideSaid(b: Headed, cells: readonly string[], row: number | null): string {
  const [first, last, next] = [b.left, b.right, b.right + 1].map(columnLetters);
  const heading = b.header === null ? "" : `, give it a heading on row ${b.header}'s line`;
  const alone =
    row === null
      ? ""
      : `, or write its cell on a line of its own, \`${cellKey(row, b.right + 1)}: ${cells[b.right - b.left + 1] ?? ""}\``;
  const past = cells.flatMap((t, k) => {
    const col = b.left + k;
    if (col <= b.right || t.trim() === "") return [];
    return [`"${t}" in ${row === null ? `column ${columnLetters(col)}` : cellKey(row, col)}`];
  });
  return `it has ${countOf(cells)} cells, and the block ${formatA1(b, null)} it is a row of has ${b.right - b.left + 1} columns, ${first} to ${last}, so it would put ${past.join(" and ")} beside them: take out the cell too many, so that each stands in its own column; where a new column ${next} is meant${heading}${alone}`;
}
