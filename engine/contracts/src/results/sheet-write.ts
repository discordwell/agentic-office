// A workbook write's result as the model reads it: the outcome on the first line and again on the last; each cell
// with its row's label and its column's header, before and after; each structural op in the person's words with every
// reference it rewrote; the recalculated values; new errors and cells not computed; what is proven unchanged; the
// ledger. Under a tight budget the proven-unchanged line goes first, then notes, then the recalculated values past
// the first five, and never the outcome, an address, a new error or the ledger.

const bare = (at: string): string => at.slice(at.lastIndexOf("!") + 1);

/** ' (harbor", column D "FY27 request")': a cell's row and column as a person names them. */
export function placeText(
  a: { readonly label: string | null; readonly header: string | null } | undefined,
  at: string,
): string {
  const cell = /^([A-Z]+)(\d+)$/u.exec(bare(at));
  if (cell === null) return "";
  const row =
    a?.label === null || a?.label === undefined ? `row ${cell[2]}` : `row ${cell[2]} "${a.label}"`;
  const col =
    a?.header === null || a?.header === undefined
      ? `column ${cell[1]}`
      : `column ${cell[1]} "${a.header}"`;
  return ` (${row}, ${col})`;
}
