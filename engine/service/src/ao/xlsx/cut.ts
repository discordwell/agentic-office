// Text a workbook save wrote that a filled neighbour cuts off. The folder's save widens no text column, since a
// width nobody asked for changes the sheet's look; the receipt names the cells and the width that shows them whole,
// which format.md's widths line sets up to Excel's widest column, and the model decides: widen the column, or wrap
// them. Only text wider than that column is told to wrap alone. A number or a date that shows ### is named with its
// width too, and never told to wrap, which Excel does to text alone.
import { WIDEST_COLUMN } from "@agentic-office/contracts";
import { cellNeed, cutOf, showsHashes, standInOf, widthFor, type StandIn } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters } from "@agentic-office/types";
import type { SheetEdit } from "./edits.ts";
import { writtenCells } from "./written-cells.ts";

/** Cells named one by one; past this many they are counted. */
const NAMED = 3;

/** A column's cells the save wrote that the next cell cuts off, by row, and the width their widest needs. */
export interface CutColumn {
  readonly sheet: SheetModel;
  readonly col: number;
  readonly rows: readonly number[];
  readonly need: number;
  /** Rows whose text a filled cell past empty ones cuts off, not the next cell. */
  readonly further: readonly number[];
  /** What measured the first of them, where their face is one ao has no widths of. */
  readonly standIn: StandIn | null;
}

/** What the widths said of a face ao has no widths of go by, so that a column fitted to it elsewhere is left alone. */
export const standInSaid = (s: StandIn): string =>
  `${s.font} is not here to measure, so its texts go by ${s.as}, ${s.known ? "set about as wide" : "which can be a tenth out"}: a column that was fitted in Excel is right as it is`;

/** Rows' cells of a column named, "B2, B3, B4 and 6 more". */
function cellsNamed(letters: string, rows: readonly number[]): string {
  const named = rows.slice(0, NAMED).map((r) => `${letters}${r}`);
  return `${named.join(", ")}${rows.length > NAMED ? ` and ${rows.length - NAMED} more` : ""}`;
}

const widthNow = (sheet: SheetModel, col: number): number =>
  Math.round((sheet.cols.get(col)?.size ?? sheet.defaultWidth) * 100) / 100;

/** The rows of a column whose cells show ### at its width. */
export const hashRows = (model: WorkbookModel, sheet: SheetModel, col: number): number[] =>
  sheet.cells.rowNumbers().filter((r) => {
    const c = sheet.cells.get(r, col);
    return c !== undefined && showsHashes(model, sheet, c);
  });

/** A column's cells that show ### now, but for the rows that did before the save, and the width that shows them. */
export function hashLine(
  model: WorkbookModel,
  sheet: SheetModel,
  col: number,
  before: readonly number[],
): string {
  const letters = columnLetters(col);
  const all = hashRows(model, sheet, col);
  const fresh = all.filter((r) => !before.includes(r));
  const rows = fresh.length === 0 ? all : fresh;
  const needs = all.map((r) => {
    const c = sheet.cells.get(r, col);
    return c === undefined ? 0 : (cellNeed(model, sheet, c)?.need ?? 0);
  });
  const need = needs.reduce((x, y) => Math.max(x, y), 0);
  const width = widthFor(need, WIDEST_COLUMN);
  const it = rows.length === 1 ? "it" : "them";
  const how =
    width >= need
      ? `width ${width} shows ${it} (it is ${widthNow(sheet, col)}): set ${letters} ${width} on format.md's widths line`
      : `no column width a save sets shows ${it}: give ${it} a shorter number format`;
  return `${sheet.name} column ${letters}: ${cellsNamed(letters, rows)} ${rows.length === 1 ? "shows" : "show"} ###, not ${rows.length === 1 ? "its value" : "their values"}; ${how}`;
}

export function cutLine(c: CutColumn): string {
  const letters = columnLetters(c.col);
  const them = c.rows.length === 1 ? "it" : "them";
  const width = widthFor(c.need, WIDEST_COLUMN);
  const now = widthNow(c.sheet, c.col);
  const how =
    width >= c.need
      ? `width ${width} shows ${them} whole (it is ${now}): set ${letters} ${width} on format.md's widths line, or wrap ${them}`
      : `no column width a save sets shows ${them} whole: wrap ${them}`;
  const further = c.further.slice(0, NAMED).map((r) => `${letters}${r}`);
  const by =
    c.further.length === 0
      ? "the next cell"
      : c.further.length === c.rows.length
        ? "a filled cell past the empty ones it runs over"
        : `the next cell, or a filled cell past empty ones (${further.join(", ")})`;
  return `${c.sheet.name} column ${letters}: ${cellsNamed(letters, c.rows)}, which this save wrote, ${c.rows.length === 1 ? "shows its" : "show their"} text cut off by ${by}; ${how}`;
}

/** Each column with text the save wrote that the next cell cuts off now. */
export function cutWritten(after: WorkbookModel, edits: readonly SheetEdit[]): CutColumn[] {
  return after.sheets.flatMap((s) => {
    if (s.kind !== "worksheet") return [];
    const cut = new Map<number, Pick<CutColumn, "rows" | "need" | "further" | "standIn">>();
    for (const { row, col } of writtenCells(
      edits.filter((e) => "sheet" in e && e.sheet === s.name),
    )) {
      const c = s.cells.get(row, col);
      const at = c === undefined ? null : cutOf(after, s, c);
      if (c === undefined || at === null) continue;
      const was = cut.get(col) ?? { rows: [], need: 0, further: [], standIn: null };
      cut.set(col, {
        rows: [...was.rows, row],
        need: Math.max(was.need, at.need),
        further: at.next ? was.further : [...was.further, row],
        standIn: was.standIn ?? standInOf(after, c.xf),
      });
    }
    const sorted = (rows: readonly number[]): number[] => rows.toSorted((a, b) => a - b);
    return [...cut]
      .toSorted(([a], [b]) => a - b)
      .map(([col, x]) => ({
        sheet: s,
        col,
        rows: sorted(x.rows),
        need: x.need,
        further: sorted(x.further),
        standIn: x.standIn,
      }));
  });
}
