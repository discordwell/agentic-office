// X-A's row lines: a table whose first column is the row number and whose other columns are a letter and its header,
// each padded to its widest cell, values as Excel shows them. A cell that departs carries ⚑ and what it departs from,
// unless the arm prints no departures.
import type { RowLine, RowWindow } from "../sheet/projection.ts";

/** A cell of a row line: its shown text, and its flag after ⚑ when departures print. */
export function rowCell(c: RowLine["cells"][number], flags: boolean): string {
  if (!flags || c.flag === null) return c.shown;
  return c.shown === "" ? `⚑ ${c.flag}` : `${c.shown} ⚑ ${c.flag}`;
}

/** Rows of cells, each column padded to its widest, the last column unpadded. */
export function padded(rows: readonly (readonly string[])[], indent: string): string[] {
  const widths: number[] = [];
  for (const r of rows) r.forEach((c, k) => (widths[k] = Math.max(widths[k] ?? 0, c.length)));
  return rows.map(
    (r) =>
      indent +
      r
        .map((c, k) => (k === r.length - 1 ? c : c.padEnd(widths[k] ?? 0)))
        .join(" | ")
        .trimEnd(),
  );
}

/** The header row and one line per row of the window, columns in the window's order. */
export function windowRows(
  w: Pick<RowWindow, "columns" | "rows">,
  indent: string,
  flags: boolean,
): string[] {
  const letters = w.columns.map((c) => c.split(" ")[0] ?? c);
  const body = w.rows.map((r) => {
    const byCol = new Map(r.cells.map((c) => [c.col, rowCell(c, flags)]));
    const row = r.hidden ? `${r.row} hidden` : String(r.row);
    return [row, ...letters.map((l) => byCol.get(l) ?? "")];
  });
  return padded([["row", ...w.columns], ...body], indent);
}
