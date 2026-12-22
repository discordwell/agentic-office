// The look of each cell a sort moves. It goes with its row but for what belongs to the place: the border, which Excel
// leaves where it is too, so a block keeps its frame, and the fill of a column shaded every other row, so the stripes
// stay stripes; a row of that column in a fill of its own takes it along.
import type { XfIndex } from "@agentic-office/types";
import type { StyleTable } from "../../sml/index.ts";
import type { StyleWriter } from "../../sheet-write/index.ts";
import type { Box } from "./box.ts";

/** Rows shaded by turns are at least this many, and this share of them keeps to it. */
const STRIPED = { rows: 4, share: 0.75 };

/** A cell of each of a striped column's two fills, by the turn of its row; null for a column with no stripes. */
export interface Stripes {
  readonly turn: (row: number) => XfIndex;
  /** Whether the row holds the fill of its turn, not one of its own. */
  readonly keeps: (row: number) => boolean;
}

function most(xs: readonly { readonly fill: string; readonly xf: XfIndex }[]): { fill: string; xf: XfIndex } | null {
  const by = [...Map.groupBy(xs, (x) => x.fill)].toSorted((a, b) => b[1].length - a[1].length);
  return by[0]?.[1][0] ?? null;
}

export function stripesOf(box: Box, col: number, styles: StyleTable): Stripes | null {
  const cells = box.rows.map((row) => {
    const xf = box.sheet.cells.get(row, col)?.xf ?? (0 as XfIndex);
    return { row, xf, fill: styles.classOf(xf)?.fill ?? "" };
  });
  const odd = (row: number): boolean => (row - box.top) % 2 === 1;
  const [a, b] = [most(cells.filter((c) => !odd(c.row))), most(cells.filter((c) => odd(c.row)))];
  if (cells.length < STRIPED.rows || a === null || b === null || a.fill === b.fill) return null;
  const own = (row: number) => (odd(row) ? b : a);
  const kept = cells.filter((c) => c.fill === own(c.row).fill);
  if (kept.length < cells.length * STRIPED.share) return null;
  const rows = new Set(kept.map((c) => c.row));
  return { turn: (row) => own(row).xf, keeps: (row) => rows.has(row) };
}

/** The look of the cell that goes from row `from` to row `to` of a column. */
export function movedLook(
  box: Box,
  col: number,
  { from, to }: { readonly from: number; readonly to: number },
  book: { readonly styles: StyleTable; readonly writer: StyleWriter; readonly stripes: Stripes | null },
): XfIndex {
  const at = (row: number): XfIndex => box.sheet.cells.get(row, col)?.xf ?? (0 as XfIndex);
  const { styles, writer, stripes } = book;
  const lines = (xf: XfIndex): string => JSON.stringify(styles.xf(xf)?.sides ?? null);
  let look = at(from);
  if (look !== at(to) && lines(look) !== lines(at(to))) look = writer.withFrameOf(look, at(to), ["border"]);
  if (stripes === null || !stripes.keeps(from)) return look;
  const turn = stripes.turn(to);
  const fill = (xf: XfIndex): string => styles.classOf(xf)?.fill ?? "";
  return fill(at(from)) === fill(turn) ? look : writer.withFrameOf(look, turn, ["fill"]);
}
