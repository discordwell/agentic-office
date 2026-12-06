// Which parts of a table style reach a cell (ECMA-376 Part 1), by the table's band flags, in the order they apply,
// each later one over the earlier: the whole table, then row and column bands, then the last and first columns, the
// last and first rows, and the four corners. The order is inferred from LibreOffice's table import; the
// standard names the parts and not their precedence.
import type { TableRead } from "../reader/index.ts";

export function bandParts(table: TableRead, row: number, col: number): string[] {
  const rows = table.rows.length;
  const cols = table.cols.length;
  const b = table.bands;
  const lastRow = b.lastRow && row === rows - 1;
  const firstRow = b.firstRow && row === 0;
  const lastCol = b.lastCol && col === cols - 1;
  const firstCol = b.firstCol && col === 0;
  const out = ["wholeTbl"];
  const bodyRow = row - (b.firstRow ? 1 : 0);
  if (b.bandRow && !firstRow && !lastRow && bodyRow >= 0)
    out.push(bodyRow % 2 === 0 ? "band1H" : "band2H");
  const bodyCol = col - (b.firstCol ? 1 : 0);
  if (b.bandCol && !firstCol && !lastCol && bodyCol >= 0)
    out.push(bodyCol % 2 === 0 ? "band1V" : "band2V");
  if (lastCol) out.push("lastCol");
  if (firstCol) out.push("firstCol");
  if (lastRow) out.push("lastRow");
  if (firstRow) out.push("firstRow");
  if (lastRow && lastCol) out.push("seCell");
  if (lastRow && firstCol) out.push("swCell");
  if (firstRow && lastCol) out.push("neCell");
  if (firstRow && firstCol) out.push("nwCell");
  return out;
}
