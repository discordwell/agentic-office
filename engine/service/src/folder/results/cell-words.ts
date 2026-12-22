// A table's cells' fills and merges (diff/cell-looks.ts, diff/row-spans.ts) as the receipt says them: a cell's fill and a
// merge across columns on its row line, and
// each block of cells merged down a column that the save made, changed or undid on one line, by the rows it covers. A
// merged cell's fill follows its merge and goes unsaid.
import type { GridCell, RowBlock } from "@agentic-office/contracts";
import type { ChangeLine, FolderBase, FolderChange, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, CellSet } from "@agentic-office/types";
import { shortWords } from "./face-words.ts";

/** A cell on its table's grid: its table, its row's place there from 0, and the cell. */
interface Place {
  readonly table: AnchorId;
  readonly row: number;
  readonly cell: GridCell;
}

/** Rows merged down one column, by their places in the table from 0; a block has at least two. */
interface Block {
  readonly first: number;
  readonly last: number;
}

/** Each table's rows in order, and each cell's place, by the cell's anchor. */
function gridOf(base: FolderBase): {
  rows: Map<AnchorId, RowBlock[]>;
  places: Map<AnchorId, Place>;
} {
  const rows = new Map<AnchorId, RowBlock[]>();
  const places = new Map<AnchorId, Place>();
  for (const { block } of base.blocks.values()) {
    if (block.kind !== "row") continue;
    const list = rows.get(block.table) ?? [];
    for (const cell of block.grid) places.set(cell.anchor, { table: block.table, row: list.length, cell });
    list.push(block);
    rows.set(block.table, list);
  }
  return { rows, places };
}

/** The blocks of one column, `joins` saying whether a cell continues the merge of the cell above. */
function blocksOf(rows: readonly RowBlock[], column: number, joins: (g: GridCell) => boolean): Block[] {
  const out: Block[] = [];
  let first = -1;
  rows.forEach((r, i) => {
    const g = r.grid.find((x) => x.column === column);
    if (g !== undefined && first >= 0 && joins(g)) return;
    if (first >= 0 && i - 1 > first) out.push({ first, last: i - 1 });
    first = g === undefined ? -1 : i;
  });
  if (first >= 0 && rows.length - 1 > first) out.push({ first, last: rows.length - 1 });
  return out;
}

/** A row's first cell's words, quoted, or null where it has none or continues a merge. */
function rowName(base: FolderBase, row: RowBlock | undefined): string | null {
  if (row === undefined || row.grid[0]?.continues !== null) return null;
  const words = (row.cells[0] ?? [])
    .map((a) => {
      const b = base.blocks.get(a)?.block;
      return b?.kind === "paragraph" || b?.kind === "heading" || b?.kind === "list_item" ? b.text : "";
    })
    .join(" ")
    .trim();
  return words === "" ? null : `"${shortWords(words)}"`;
}

/** How many rows a block covers and which, by their first cells' words, or by their numbers where either has none. */
function rowsSaid(base: FolderBase, rows: readonly RowBlock[], b: Block): string {
  const from = rowName(base, rows[b.first]);
  const to = rowName(base, rows[b.last]);
  const which = from === null || to === null ? `${b.first + 1} to ${b.last + 1}` : `${from} to ${to}`;
  return `${b.last - b.first + 1} rows, ${which}`;
}

const same = (a: Block, b: Block): boolean => a.first === b.first && a.last === b.last;
const overlaps = (a: Block, b: Block): boolean => a.first <= b.last && b.first <= a.last;

/** Each block of one column the asks made, changed or undid, in the receipt's words, with the rows it covers. */
function columnWords(
  base: FolderBase,
  rows: readonly RowBlock[],
  column: number,
  asks: ReadonlyMap<AnchorId, CellSet>,
): { block: Block; words: string }[] {
  const before = blocksOf(rows, column, (g) => g.continues !== null);
  const after = blocksOf(rows, column, (g) => {
    const merge = asks.get(g.anchor)?.merge;
    return merge === undefined ? g.continues !== null : merge === "continue";
  });
  const made = after.filter((a) => !before.some((b) => same(a, b)));
  const undone = before.filter((b) => !after.some((a) => same(a, b)));
  const place = `cell ${column}`;
  // The first of a block's rows whose cell neither starts its merge nor stood in one: the block starts in a new row.
  const underNew = (a: Block): boolean => {
    const g = rows[a.first]?.grid.find((x) => x.column === column);
    return g !== undefined && asks.get(g.anchor)?.merge !== "restart" && !before.some((b) => overlaps(b, { first: a.first, last: a.first }));
  };
  return [
    ...made.map((a) => {
      if (underNew(a)) {
        const more = a.last - a.first - 1;
        const too = more === 0 ? "" : `, with the ${more === 1 ? "row" : `${more} rows`} under it`;
        return { block: { first: a.first + 1, last: a.last }, words: `${place} joins the block of the new row above it${too}` };
      }
      const was = undone.filter((b) => overlaps(a, b)).map((b) => rowsSaid(base, rows, b));
      const now = rowsSaid(base, rows, a);
      const words =
        was.length === 0
          ? `${place} is now one block that covers ${now}`
          : `${place}'s block now covers ${now}, where it covered ${was.join(" and ")}`;
      return { block: a, words };
    }),
    ...undone
      .filter((b) => !made.some((a) => overlaps(a, b)))
      .map((b) => ({
        block: b,
        words: `${place} no longer covers ${rowsSaid(base, rows, b)} in one block: each row has its own`,
      })),
  ];
}

/** The block lines of a change's merges, by the index of the first asked cell in each block. */
function blockLines(
  base: FolderBase,
  { rows, places }: ReturnType<typeof gridOf>,
  cells: readonly CellSet[],
): Map<number, string[]> {
  const asks = new Map(cells.map((a) => [a.anchor, a]));
  const columns = new Map<string, { table: AnchorId; column: number }>();
  for (const a of cells) {
    const p = places.get(a.anchor);
    if (a.merge !== undefined && p !== undefined)
      columns.set(`${p.table}:${p.cell.column}`, { table: p.table, column: p.cell.column });
  }
  const out = new Map<number, string[]>();
  for (const { table, column } of columns.values()) {
    for (const { block, words } of columnWords(base, rows.get(table) ?? [], column, asks)) {
      const i = cells.findIndex((a) => {
        const p = places.get(a.anchor);
        return p?.table === table && p.cell.column === column && p.row >= block.first && p.row <= block.last;
      });
      out.set(i, [...(out.get(i) ?? []), words]);
    }
  }
  return out;
}

/** What one cell's ask did beyond its merge, which its block's line says, or null when nothing. */
function said(ask: CellSet, cell: GridCell | undefined): string | null {
  const place = `cell ${cell?.column ?? "?"}`;
  if (cell === undefined && ask.merge === "continue") return `${place} merged into the cell above`;
  const continues = ask.merge === undefined ? cell !== undefined && cell.continues !== null : ask.merge === "continue";
  if (continues) return null;
  if (ask.fill === undefined) return null;
  return ask.fill === "none" ? `${place}'s fill taken off` : `${place} shaded ${ask.fill}`;
}

/** A row's cell's words at one of its places from 0, quoted, or null where it has none. */
function placeSaid(base: FolderBase, row: RowBlock | undefined, k: number): string | null {
  const words = (row?.cells[k] ?? []).flatMap((a) => {
    const b = base.blocks.get(a)?.block;
    return b !== undefined && "text" in b && b.text.trim() !== "" ? [b.text.trim()] : [];
  });
  return words.length === 0 ? null : `"${shortWords(words.join(" "))}"`;
}

/** What a cell's new span did: the cells it took in, with their words, or the cells it was parted into. */
function acrossSaid(base: FolderBase, { rows, places }: ReturnType<typeof gridOf>, ask: CellSet): string | null {
  const p = places.get(ask.anchor);
  if (p === undefined || ask.span === undefined) return null;
  const { column, span } = p.cell;
  const row = rows.get(p.table)?.[p.row];
  const cells = (to: number): string => `cells ${column} to ${column + to - 1}`;
  if (ask.span < span) return `the merged cell ${column} parted into ${cells(span)}`;
  const gone = Array.from({ length: ask.span - span }, (_, i) => placeSaid(base, row, column - 1 + span + i));
  const words = gone.filter((x) => x !== null);
  return `${cells(ask.span)} merged into one${words.length === 0 ? "" : `, ${words.join(", ")} gone with the cells it takes in`}`;
}

/** The receipt's lines of a change of cells' fills and merges; null for any other change. */
export function cellLines(
  base: FolderBase,
  c: Extract<FolderChange, { c: "format" }>,
): ChangeLine[] | null {
  const op = c.ops[0];
  if (c.cellsAt === undefined || op?.op !== "set_table" || op.cells === undefined) return null;
  const grid = gridOf(base);
  const blocks = blockLines(base, grid, op.cells);
  const byLine = new Map<string, { at: LineAt; words: string[] }>();
  op.cells.forEach((ask, i) => {
    const at = c.cellsAt?.[i] ?? c.at;
    const own = acrossSaid(base, grid, ask) ?? said(ask, grid.places.get(ask.anchor)?.cell);
    const words = [...(blocks.get(i) ?? []), ...(own === null ? [] : [own])];
    if (words.length === 0) return;
    const key = `${at.file}:${at.line}`;
    const line = byLine.get(key) ?? { at, words: [] };
    line.words.push(...words);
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
