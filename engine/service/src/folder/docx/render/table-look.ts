// A table's look words on its line, read back from the document: the rows kept on one page, every row but the last kept
// with the next, or its last rows kept, the row before the last kept with the last, the cells' space after, every cell
// kept with the next, the last row too, and its grid columns' widths. A line that hid them would be written again
// with them, and the save would refuse them as changing nothing (diff/looks.ts reads them).
import { widthsWord } from "@agentic-office/contracts/marks";
import { gridWidths, type Named, type WPara, type WRow, type WTable } from "../../../core/index.ts";

const parasOf = (r: WRow): WPara[] =>
  r.cells.flatMap((c) => c.blocks.flatMap((b) => (b.k === "p" ? [b] : [])));

/** Twentieths of a point as points, to a tenth. */
const points = (twips: number): string => String(Math.round(twips / 2) / 10);

/** `widths`: the line shows its columns' widths, where lines show faces (ao). */
export function tableLookWords(n: Named, t: WTable, widths: boolean): string[] {
  const keeps = (r: WRow): boolean => {
    const ps = parasOf(r);
    return ps.length > 0 && ps.every((p) => p.para.keepNext === true);
  };
  // Every row kept, the last too, keeps the table with the paragraph after it: its cells' keep with next.
  const withNext = t.rows.length > 0 && t.rows.every(keeps);
  const kept = !withNext && t.rows.length > 1 && t.rows.slice(0, -1).every(keeps);
  // The row before the last kept with the last, the rows above it not all kept.
  const pen = t.rows.at(-2);
  const last = !withNext && !kept && pen !== undefined && keeps(pen);
  const all = t.rows.flatMap(parasOf);
  const after = all[0]?.para.after;
  const spaced = after !== undefined && after > 0 && all.every((p) => p.para.after === after);
  const grid = widths ? gridWidths(n, t.at) : [];
  return [
    ...(kept ? ["kept on one page"] : []),
    ...(last ? ["last rows kept"] : []),
    ...(spaced ? [`cells ${points(after)} pt after`] : []),
    ...(withNext ? ["cells keep with next"] : []),
    ...(grid.length === 0 ? [] : [widthsWord(grid.map((x) => Math.round(x / 20)))]),
  ];
}
