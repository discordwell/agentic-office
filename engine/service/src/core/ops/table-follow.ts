// What each cell of a new table takes from the table it follows: the table it replaces (moved, or reshaped by an
// edit) or a table of the document it is made like. A column the table keeps, known by its words, keeps its cells'
// alignment and own look (borders, vertical alignment, margins, wrap, direction). A column of its own takes the
// alignment of the table's first column of the same kind, figures or words, and the own look of the cell in its place;
// where the table has none of its kind, a column of figures is right-aligned (table-finish.ts), unless `defaults` is
// off. A row takes the look of the table's row with its words; a row of its own, that of the row before it. A column
// added to a table aligns as the table's first column of its kind does (columnAligns).
import type { CellFinish } from "../revisions/write/index.ts";
import type { Named, Piece, WCell, WTable } from "../wml/index.ts";
import { figureColumns } from "./table-finish.ts";
import { cellOwnLook } from "./table-props.ts";

type TextPiece = Extract<Piece, { readonly k: "text" }>;

/** A cell's words, its paragraphs joined, spaces collapsed. */
export const wordsOf = (cell: WCell): string =>
  cell.blocks
    .flatMap((b) => (b.k === "p" ? [b.pieces.filter((x): x is TextPiece => x.k === "text")] : []))
    .map((ps) => ps.map((x) => x.text).join(""))
    .join(" ")
    .replace(/\s+/gu, " ")
    .trim();

const plain = (text: string): string => text.replace(/\s+/gu, " ").trim();

interface Followed extends CellFinish {
  readonly text: string;
}

/** A cell's alignment: its first paragraph's own w:jc value, null for none. */
export function alignOf(cell: WCell): string | null {
  const p = cell.blocks.find((b) => b.k === "p");
  return p?.k === "p" ? (p.para.align ?? null) : null;
}

/** The table's cells, row by row: each one's words, its alignment and its own look. */
function followed(n: Named, table: WTable): Followed[][] {
  return table.rows.map((r) =>
    r.cells.map((cell) => ({ text: wordsOf(cell), jc: alignOf(cell), ...cellOwnLook(n, cell.at) })),
  );
}

/**
 * The alignment, row by row, of each column of `columns` (its texts by row) added to a table whose rows hold
 * `table`'s cells (the first a header row when `header`): that of the table's first column of the same kind, figures
 * or words; undefined for a column the table has none of its kind for.
 */
export function columnAligns(
  table: readonly (readonly { readonly text: string; readonly jc: string | null }[])[],
  header: boolean,
  columns: readonly (readonly string[])[],
): ((string | null)[] | undefined)[] {
  const kinds = figureColumns(
    table.map((r) => r.map((c) => c.text)),
    header,
  ).map((a) => a === "right");
  return columns.map((texts) => {
    const mine = figureColumns(
      texts.map((t) => [t]),
      header,
    )[0];
    const j = kinds.findIndex((f) => f === (mine === "right"));
    return j < 0 ? undefined : table.map((r) => r[j]?.jc ?? null);
  });
}

/** The words of column `k` of `grid`, blanks left out. */
const column = (grid: readonly (readonly string[])[], k: number): Set<string> =>
  new Set(grid.map((r) => plain(r[k] ?? "")).filter((t) => t !== ""));

/**
 * Each new column's column of the table: the one, not taken by a column before it, that shares the most words with
 * it, the nearer place on a tie; null where none shares any.
 */
function columnsKept(
  rows: readonly (readonly string[])[],
  theirs: readonly (readonly string[])[],
): (number | null)[] {
  const width = Math.max(0, ...theirs.map((r) => r.length));
  const taken = new Set<number>();
  return (rows[0] ?? []).map((_, k) => {
    const mine = column(rows, k);
    let best: number | null = null;
    let top = 0;
    for (let j = 0; j < width; j++) {
      if (taken.has(j)) continue;
      const shared = [...column(theirs, j)].filter((t) => mine.has(t)).length;
      const nearer = best !== null && Math.abs(j - k) < Math.abs(best - k);
      if (shared > top || (shared === top && shared > 0 && nearer)) [best, top] = [j, shared];
    }
    if (best !== null) taken.add(best);
    return best;
  });
}

/**
 * Each new row's row of the table: the first row for the first; else the body row sharing the most words in the
 * columns it keeps; else the row the row before it took, a body row where there is one.
 */
function rowsKept(
  rows: readonly (readonly string[])[],
  theirs: readonly (readonly string[])[],
  kept: readonly (number | null)[],
): number[] {
  let before = 0;
  return rows.map((r, i) => {
    if (i === 0) return 0;
    let best = -1;
    let top = 0;
    for (let m = 1; m < theirs.length; m++) {
      const shared = r.filter((t, k) => {
        const j = kept[k];
        return (
          j !== null &&
          j !== undefined &&
          plain(t) !== "" &&
          plain(theirs[m]?.[j] ?? "") === plain(t)
        );
      }).length;
      if (shared > top) [best, top] = [m, shared];
    }
    before = best >= 0 ? best : Math.min(Math.max(before, 1), theirs.length - 1);
    return before;
  });
}

const NONE: CellFinish = { jc: null, borders: "", rest: "" };

/**
 * Each new cell's own look, for `rows` (the first a header row when `header`) following `table` in part `n` (null:
 * none), and the columns, from 1, that are right-aligned as figures because the table gave them no alignment.
 */
export function finishCells(
  rows: readonly (readonly string[])[],
  header: boolean,
  model: { readonly n: Named; readonly table: WTable } | null,
  defaults: boolean,
): { readonly cells: CellFinish[][]; readonly right: number[] } {
  const figures = figureColumns(rows, header).map((a) => a === "right");
  const cells = model === null ? [] : followed(model.n, model.table);
  const theirs = cells.map((r) => r.map((c) => c.text));
  const kinds = figureColumns(theirs, model?.table.rows[0]?.header === true).map(
    (a) => a === "right",
  );
  const kept = columnsKept(rows, theirs);
  // A column of its own aligns as the first of its kind; its borders and the rest are those of the cell in its place.
  const like = kept.map((j, k) => (j !== null ? -1 : kinds.findIndex((f) => f === figures[k])));
  const own = (k: number): boolean =>
    like[k] === -1 && kept[k] === null && defaults && figures[k] === true;
  const at = rowsKept(rows, theirs, kept);
  return {
    cells: rows.map((r, i) =>
      r.map((_, k) => {
        const row = cells[at[i] ?? 0] ?? [];
        const j = kept[k];
        if (j !== null && j !== undefined) return row[j] ?? NONE;
        const place = row[Math.min(k, row.length - 1)] ?? NONE;
        const kind = row[like[k] ?? -1];
        return { ...place, jc: kind !== undefined ? kind.jc : own(k) ? "right" : null };
      }),
    ),
    right: figures.flatMap((_, k) => (own(k) ? [k + 1] : [])),
  };
}
