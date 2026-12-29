// Rows whose set height hides some of their text: lines of a wrapped text, or a part of one line in large type. A row
// with no height set by hand fits itself when a program opens the file, but for text in merged cells, which no program
// fits a row to. Counted at the fewest lines and the closest a program sets them, so a row that all but fits is none.
import type { RangeAt, XfIndex } from "@agentic-office/types";
import { shownText } from "../regions/shown.ts";
import { leastLines, lineHeight } from "../regions/widths.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { heightNeed, linePoints, MAX_HEIGHT, wrapWidth } from "./row-heights.ts";

/** Of a line's height, what a program that sets lines close gives each; of a type's size, what its letters take. */
const CLOSE = 0.94;
const LETTERS = 0.9;
/** A row this low is a gap or a rule someone drew, not one that holds text to read. */
const GAP = 4;

/** A text its row does not show whole. */
export interface LowText {
  readonly cell: CellModel;
  /** The fewest lines it takes, and how many its height has room for: none where one line is cut through. */
  readonly lines: number;
  readonly shown: number;
  /** The row to make higher, the last of a merge's, and its height in points that shows the text. */
  readonly row: number;
  readonly to: number;
  /** In merged cells whose rows have no set height: Excel fits no row to them, where LibreOffice does. */
  readonly unfitted: boolean;
}

/** The texts of a sheet that their rows are too low for, from the top. */
export function lowTexts(model: WorkbookModel, sheet: SheetModel): LowText[] {
  if (sheet.kind !== "worksheet") return [];
  const usual = Math.max(lineHeight(model.styles.classOf(0 as XfIndex)?.font.size ?? 11), sheet.defaultHeight ?? 0);
  const merges = new Map(sheet.merges.map((m) => [`${m.top}:${m.left}`, m] as const));
  const mergeAt = (c: CellModel): RangeAt | undefined => merges.get(`${c.at.row}:${c.at.col}`);
  const one = (c: CellModel): number => lineHeight(model.styles.classOf(c.xf)?.font.size ?? 11);
  const given = (c: CellModel): number => heightNeed(model, sheet, c, new Map())?.given ?? one(c);
  /** What a row that fits itself comes to: the lines of the cells it holds alone, and one line of merged ones. */
  const fitted = (row: number): number =>
    sheet.cells.row(row).reduce((h, c) => (shownText(c, model).shown === "" ? h : Math.max(h, mergeAt(c) === undefined ? given(c) : one(c))), usual);
  const height = (row: number): number => {
    const line = sheet.rows.get(row);
    if (line?.hidden === true) return 0;
    return sheet.heightsByHand.has(row) ? (line?.size ?? usual) : Math.max(line?.size ?? 0, fitted(row));
  };
  const lowIn = (c: CellModel): LowText[] => {
    const merge = mergeAt(c);
    const bottom = merge?.bottom ?? c.at.row;
    if (merge === undefined && !sheet.heightsByHand.has(c.at.row)) return [];
    const cls = model.styles.classOf(c.xf);
    const text = shownText(c, model).shown;
    if (cls === undefined || cls.align.rotation !== 0 || text.trim() === "" || sheet.cols.get(c.at.col)?.hidden === true) return [];
    const rows = Array.from({ length: bottom - c.at.row + 1 }, (_, k) => c.at.row + k);
    const room = rows.reduce((h, row) => h + height(row), 0);
    if (room < GAP) return [];
    const lines = cls.align.wrap ? leastLines(model, c.xf, text, wrapWidth(sheet, c, cls.align.indent, undefined)) : 1;
    const [line, letters] = [linePoints(model, sheet, cls.font) * CLOSE, cls.font.size * LETTERS];
    if (room >= (lines - 1) * line + letters) return [];
    const unfitted = !rows.some((row) => sheet.heightsByHand.has(row));
    const to = Math.ceil(given(c) - (room - height(bottom)));
    const shown = room < letters ? 0 : Math.floor((room - letters) / line) + 1;
    return to > MAX_HEIGHT ? [] : [{ cell: c, lines, shown, row: bottom, to, unfitted }];
  };
  return sheet.cells.rowNumbers().flatMap((r) => (sheet.rows.get(r)?.hidden === true ? [] : sheet.cells.row(r).flatMap(lowIn)));
}
