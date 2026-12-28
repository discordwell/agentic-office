// Labels that a series takes from cells of the chart's workbook, Word's "Value From Cells" (c15:datalabelsRange in the
// series' c:extLst): the cells, one for each point, and the words of each as the part holds them for a program that
// draws the page alone.
import type { WorkbookModel } from "../sml/index.ts";
import { attr, bool, descendants, kid } from "../sml/xml.ts";
import { textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { BookCell } from "./book-write.ts";
import { cellPoint, refCells } from "./data.ts";
import { blockCells, lineOf, madeRoom, refsAfter, type Block } from "./layout.ts";
import type { PointsFrom } from "./points.ts";
import { C15, pointsOf } from "./read.ts";

export interface CellLabels {
  /** The c15:f that names the cells, and the c15:dlblRangeCache that holds their words. */
  readonly f: number;
  readonly cache: number;
  readonly ref: string;
  /** The words at each point, null for none. */
  readonly texts: readonly (string | null)[];
  /** Whether the chart draws them. */
  readonly drawn: boolean;
}

export function cellLabels(t: XmlTokens, ser: number): CellLabels | null {
  const [range] = descendants(t, ser, "datalabelsRange", C15);
  const [f, cache] = ["f", "dlblRangeCache"].map((k) => (range === undefined ? undefined : kid(t, range, k, C15)));
  if (f === undefined || cache === undefined) return null;
  const texts = pointsOf(t, cache, "text").points.map((x) => (x === null ? null : String(x)));
  const drawn = descendants(t, ser, "showDataLabelsRange", C15).some((el) => bool(attr(t, el, "val"), true));
  return { f, cache, ref: textContent(t, f).trim(), texts, drawn };
}

/**
 * The cells of a series' labels once its points, `count` of them before, stand as `from` says: where they are then, and
 * what the workbook takes. null where they stay as they are: a formula fills one, the chart writes figures of its own
 * there (`written`), or something else stands where they would go.
 */
export function labelCellsMoved(
  book: WorkbookModel,
  { ref }: CellLabels,
  { from, count }: { readonly from: PointsFrom; readonly count: number },
  written: readonly BookCell[],
): { readonly ref: string; readonly cells: readonly BookCell[] } | null {
  const range = refCells(book, ref);
  const line = range === null ? null : lineOf(range.area);
  if (range === null || line === null || range.cells.length !== count) return null;
  const cells = range.cells.map((c) => range.sheet.cells.get(c.row, c.col));
  const taken = written.some((w) => {
    const r = refCells(book, w.ref);
    const at = r?.cells[w.index];
    return r?.sheet === range.sheet && range.cells.some((c) => c.row === at?.row && c.col === at.col);
  });
  if (taken || cells.some((c) => c?.formula != null)) return null;
  const block: Block = { sheet: range.sheet.name, orient: line.orient, head: null, cats: null, start: line.start, lines: [line.line], count };
  const room = madeRoom(block, book, from.length, block.lines);
  if (typeof room === "string") return null;
  const values = from.map((i) => (i === null ? null : cellPoint(cells[i])));
  const [moved] = refsAfter(block, from.length, block.lines).series;
  return moved === undefined ? null : { ref: moved.values, cells: [...room, ...blockCells(block, book, null, [{ name: null, values, from: 0 }]).cells] };
}
