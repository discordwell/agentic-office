// A table as a structure edit sees it: every row in document order, shown or deleted by a pending change, each cell
// with its first grid column and span, and the anchors the draft gives the table, its rows and its cells. Row and
// column edits read their place, their merges and their texts from here.
import type { AnchorId } from "@agentic-office/types";
import type { BoundStory } from "../anchors/bind.ts";
import type { ViewBlock } from "../projection/model.ts";
import { cellText } from "../projection/table-view.ts";
import { child, type Named, type WCell, type WDoc, type WRow, type WTable } from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import { found, refuse, type Context, type Found, type Target } from "./targets.ts";

export interface GridSlot {
  readonly w: WCell;
  /** The first of its row's columns it covers, from 1. */
  readonly column: number;
  readonly span: number;
  /** null for a cell of a row a pending change deletes, which the draft does not show. */
  readonly anchor: AnchorId | null;
  /** The cell's text as a reader sees it, its paragraphs joined by spaces. */
  readonly text: string;
}
export interface GridRow {
  readonly w: WRow;
  readonly anchor: AnchorId | null;
  readonly cells: readonly GridSlot[];
  /** How many of the table's columns the row leaves out before its first (w:gridBefore). */
  readonly skipped: number;
  /** How many it leaves out after its last (w:gridAfter). */
  readonly after: number;
}
export interface TableGrid {
  readonly w: WTable;
  readonly anchor: AnchorId;
  /** The view index of the table's block in its story. */
  readonly index: number;
  readonly story: BoundStory;
  readonly rows: readonly GridRow[];
}
/** A target inside a table: the table, and the row or the cell the anchor names. */
export interface TableTarget {
  readonly target: Target;
  readonly grid: TableGrid;
  readonly row: GridRow | null;
  readonly cell: GridSlot | null;
}

const byElement = (
  story: BoundStory,
  pick: (b: ViewBlock) => object | null,
): Map<object, number> => {
  const out = new Map<object, number>();
  story.story.blocks.forEach((b, i) => {
    const key = pick(b);
    if (key !== null) out.set(key, i);
  });
  return out;
};

/** The columns of its table that the row at `row` leaves out before its first cell or after its last. */
function leftOutBy(n: Named | undefined, row: number, side: "w:gridBefore" | "w:gridAfter"): number {
  const skip = n === undefined ? -1 : child(n, child(n, row, "w:trPr"), side);
  return n === undefined || skip < 0 ? 0 : (intAttr(n, skip, "w", "val") ?? 0);
}

/** The grid of table `w`, whose block is at view index `index` of `story`. */
export function gridOf(wdoc: WDoc, story: BoundStory, w: WTable, index: number): TableGrid {
  const rowAt = byElement(story, (b) =>
    b.source.k === "row" && b.source.cell === undefined ? b.source.row : null,
  );
  const cellAt = byElement(story, (b) => (b.source.k === "row" ? (b.source.cell ?? null) : null));
  const anchorOf = (i: number | undefined): AnchorId | null =>
    i === undefined ? null : (story.anchors[i] ?? null);
  const n = wdoc.stories.find((s) => s.part === story.story.part)?.named;
  const rows = w.rows.map((r): GridRow => {
    let column = 1;
    const cells = r.cells.map((c): GridSlot => {
      const slot = {
        w: c,
        column,
        span: c.span,
        anchor: anchorOf(cellAt.get(c)),
        text: cellText(c, wdoc),
      };
      column += c.span;
      return slot;
    });
    return { w: r, anchor: anchorOf(rowAt.get(r)), cells, skipped: leftOutBy(n, r.at, "w:gridBefore"), after: leftOutBy(n, r.at, "w:gridAfter") };
  });
  return { w, anchor: anchorOf(index) ?? ("" as AnchorId), index, story, rows };
}

/** The table, row or cell an anchor names, with its table's grid; any other block is not a table target. */
export function tableTarget(c: Context, t: Target): Found<TableTarget> {
  const s = t.block.source;
  const body = t.block.body;
  if (s.k === "tbl")
    return found({
      target: t,
      grid: gridOf(c.wdoc, t.story, s.table, t.index),
      row: null,
      cell: null,
    });
  if (s.k !== "row" || (body.k !== "row" && body.k !== "cell"))
    return refuse({ code: "core_fault", guard: "post_write_check", id: "not a table target" });
  const grid = gridOf(c.wdoc, t.story, s.table, body.table);
  const row = grid.rows.find((r) => r.w === s.row) ?? null;
  const cell = s.cell === undefined ? null : (row?.cells.find((x) => x.w === s.cell) ?? null);
  return found({ target: t, grid, row, cell });
}

/**
 * The target with each cell's column counted among its table's, for an edit of a column: a row may leave out the first,
 * and a struck cell is of none, as the grid and the joined cells of other rows went on without it.
 */
export function amongColumns(t: TableTarget): TableTarget {
  const rows = t.grid.rows.map((r) => {
    let column = r.skipped + 1;
    return { ...r, cells: r.cells.flatMap((s) => (s.w.mark?.kind === "del" ? [] : [{ ...s, column: (column += s.span) - s.span }])) };
  });
  const row = rows[t.row === null ? -1 : t.grid.rows.indexOf(t.row)] ?? null;
  return { ...t, grid: { ...t.grid, rows }, row, cell: row?.cells.find((s) => s.w === t.cell?.w) ?? null };
}

/** The rows a reader sees. */
export const shownRows = (g: TableGrid): GridRow[] => g.rows.filter((r) => r.anchor !== null);

/** A row's text as its `expect` matches it: its cells' texts in order, empty cells left out. */
export function rowExpectText(row: GridRow): string {
  return row.cells
    .map((s) => s.text)
    .filter((x) => x.trim() !== "")
    .join(" | ");
}

/** The view indexes of the blocks under block `index` of a story: its rows, cells, paragraphs and nested tables. */
export function under(story: BoundStory, index: number): number[] {
  const blocks = story.story.blocks;
  const own = blocks[index];
  if (own === undefined) return [];
  const out: number[] = [];
  for (let i = index + 1; i < blocks.length; i++) {
    const b = blocks[i];
    if (b === undefined || b.path.length <= own.path.length) break;
    if (!own.path.every((x, k) => b.path[k] === x)) break;
    out.push(i);
  }
  return out;
}
