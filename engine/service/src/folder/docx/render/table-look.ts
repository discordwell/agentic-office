// A table's look words on its line, read back from the document: the rows kept on one page, every row but the last kept
// with the next, the cells' space after, and its grid columns' widths. A line that hid them would be written again
// with them, and the save would refuse them as changing nothing (diff/looks.ts reads them).
import { widthsWord } from "@agentic-office/contracts/marks";
import { gridWidths, type Named, type WPara, type WRow, type WTable } from "../../../core/index.ts";

const parasOf = (r: WRow): WPara[] =>
  r.cells.flatMap((c) => c.blocks.flatMap((b) => (b.k === "p" ? [b] : [])));

/** Twentieths of a point as points, to a tenth. */
const points = (twips: number): string => String(Math.round(twips / 2) / 10);

/** `widths`: the line shows its columns' widths, where lines show faces (ao). */
export function tableLookWords(n: Named, t: WTable, widths: boolean): string[] {
  const kept =
    t.rows.length > 1 &&
    t.rows.slice(0, -1).every((r) => {
      const ps = parasOf(r);
      return ps.length > 0 && ps.every((p) => p.para.keepNext === true);
    });
  const all = t.rows.flatMap(parasOf);
  const after = all[0]?.para.after;
  const spaced = after !== undefined && after > 0 && all.every((p) => p.para.after === after);
  const grid = widths ? gridWidths(n, t.at) : [];
  return [
    ...(kept ? ["kept on one page"] : []),
    ...(spaced ? [`cells ${points(after)} pt after`] : []),
    ...(grid.length === 0 ? [] : [widthsWord(grid.map((x) => Math.round(x / 20)))]),
  ];
}
