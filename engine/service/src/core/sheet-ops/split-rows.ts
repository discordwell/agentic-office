// Rows taller than their short cells where some of these stand at the top and others at the foot, so that a label and its
// figure are lines apart: what a program leaves that wraps a sheet's texts and sets them to the top, and lets its figures
// be. A row's height is taken at the least a program gives it, and what a cell needs of it at the most.
import type { XfIndex } from "@agentic-office/types";
import { isFilled } from "../regions/grid.ts";
import { shownText } from "../regions/shown.ts";
import { leastLines, lineHeight } from "../regions/widths.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { heightNeed, linePoints, wrapWidth } from "./row-heights.ts";

/** Of a line's height, the room over a cell's text from which on its place in the row is seen. */
const SEEN = 0.9;

/** A row with the first of its short cells that stands at the top, and the first that stands at the foot. */
export interface SplitRow {
  readonly row: number;
  readonly top: CellModel;
  readonly foot: CellModel;
}

const placeIn = (model: WorkbookModel) => (c: CellModel): string => model.styles.classOf(c.xf)?.align.vertical ?? "bottom";
/** The cells of a row that show something. */
const shownIn = (sheet: SheetModel, row: number): CellModel[] =>
  sheet.rows.get(row)?.hidden === true ? [] : sheet.cells.row(row).filter((c) => isFilled(c) && sheet.cols.get(c.at.col)?.hidden !== true);

/** The rows of which some cells are set to the top and others to the foot, however high they are: once a text in one of
 *  them wraps, it is split too. */
export function rowsOfTwo(model: WorkbookModel, sheet: SheetModel): number[] {
  const placed = placeIn(model);
  return sheet.cells.rowNumbers().filter((row) => { const at = new Set(shownIn(sheet, row).map(placed)); return at.has("top") && at.has("bottom"); });
}

/** The rows of a sheet whose short cells stand in two places, from the top. */
export function splitRows(model: WorkbookModel, sheet: SheetModel): SplitRow[] {
  if (sheet.kind !== "worksheet") return [];
  const placed = placeIn(model);
  const usual = Math.max(lineHeight(model.styles.classOf(0 as XfIndex)?.font.size ?? 11), sheet.defaultHeight ?? 0);
  const merged = (c: CellModel): boolean => sheet.merges.some((m) => m.top <= c.at.row && m.bottom >= c.at.row && m.left <= c.at.col && m.right >= c.at.col);
  const line = (c: CellModel): number => linePoints(model, sheet, model.styles.classOf(c.xf)?.font ?? { name: "", size: 11 });
  const least = (c: CellModel): number => {
    const cls = model.styles.classOf(c.xf);
    return cls?.align.wrap === true ? leastLines(model, c.xf, shownText(c, model).shown, wrapWidth(sheet, c, cls.align.indent, undefined)) * line(c) : line(c);
  };
  return sheet.cells.rowNumbers().flatMap((row): SplitRow[] => {
    const set = sheet.rows.get(row);
    const cells = shownIn(sheet, row);
    if (!cells.some((c) => placed(c) === "top") || !cells.some((c) => placed(c) === "bottom")) return [];
    const alone = cells.filter((c) => !merged(c) && model.styles.classOf(c.xf)?.align.rotation === 0);
    const height = set?.size ?? alone.reduce((h, c) => Math.max(h, least(c)), usual);
    const short = alone.filter((c) => height - (heightNeed(model, sheet, c, new Map())?.given ?? line(c)) >= line(c) * SEEN);
    const top = short.find((c) => placed(c) === "top");
    const foot = short.find((c) => placed(c) === "bottom");
    return top === undefined || foot === undefined ? [] : [{ row, top, foot }];
  });
}
