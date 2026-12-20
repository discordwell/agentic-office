// A table's columns reordered by moving each row's anchored cells: no op moves a column, so each such row is named,
// not written, with the form that reorders them (each anchor kept in its place, the words of the wanted column written
// there), and the table takes none of the save's changes, so no "nothing to write" is said of a folder that differs.
import type { RowNode } from "@agentic-office/service/ao/deck";
import type { Problem } from "./change.ts";

/** The rows whose anchored cells, all of one base row, stand in another order than they do there, each named. */
export function reordered(
  c: { readonly file: string; readonly table: string },
  base: readonly RowNode[],
  now: readonly RowNode[],
): Problem[] {
  const place = new Map(
    base.flatMap((r, i) => r.cells.map((x, k) => [x.anchor ?? "", { i, k }] as const)),
  );
  return now.flatMap((r) => {
    const at = r.cells.flatMap((x) => {
      const p = x.anchor === null ? undefined : place.get(x.anchor);
      return p === undefined ? [] : [p];
    });
    if (new Set(at.map((p) => p.i)).size !== 1) return [];
    if (at.every((p, j) => j === 0 || (at[j - 1]?.k ?? 0) < p.k)) return [];
    return [
      {
        at: { file: c.file, line: r.line },
        why: `the cells of this row of {${c.table}} stand in another order than its columns, and a save moves no column: to reorder them, keep each cell's anchor in its place and write there the words of the column you want in it (the table's line then sets each place's \`widths\` and \`cell fills\`)`,
        holds: r.cells.flatMap((x) => (x.anchor === null ? [] : [x.anchor])),
      },
    ];
  });
}
