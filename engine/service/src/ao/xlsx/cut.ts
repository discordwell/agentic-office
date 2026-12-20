// Text a workbook save wrote that a filled neighbour cuts off. The folder's save widens no text column, since a
// width nobody asked for changes the sheet's look; the receipt names the cells and the width that shows them whole,
// which format.md's widths line sets up to Excel's widest column, and the model decides: widen the column, or wrap
// them. Only text wider than that column is told to wrap alone.
import { WIDEST_COLUMN } from "@agentic-office/contracts";
import { cutOf, widthFor } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, columnNumber, parseA1 } from "@agentic-office/types";
import { anchored, mapped, placed } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";

/** Cells named one by one; past this many they are counted. */
const NAMED = 3;

/** The cells of one sheet the save wrote or inserted with values, where the save leaves them, as [row, col]. */
function writtenAfter(edits: readonly SheetEdit[]): [number, number][] {
  const lines = edits.filter((e) => e.kind === "insert" || e.kind === "delete");
  const out = new Map<string, [number, number]>();
  const put = (row: number | null, col: number | null): void => {
    if (row !== null && col !== null) out.set(`${row}:${col}`, [row, col]);
  };
  for (const e of edits) {
    if (e.kind === "insert" && e.axis === "rows")
      e.values?.forEach((v, k) => {
        const top = anchored(e.after, "rows", lines);
        for (const letters of Object.keys(v))
          put(top + k + 1, mapped(columnNumber(letters), "cols", lines));
      });
    const at = e.kind === "set" ? e.at : e.kind === "fill" ? e.range : null;
    const p = at === null ? null : parseA1(at);
    if (p?.ok !== true) continue;
    for (let row = p.range.top; row <= p.range.bottom; row++)
      for (let col = p.range.left; col <= p.range.right; col++)
        put(placed(row, "rows", e, lines), placed(col, "cols", e, lines));
  }
  return [...out.values()];
}

/** A column's cells the save wrote that the next cell cuts off, by row, and the width their widest needs. */
export interface CutColumn {
  readonly sheet: SheetModel;
  readonly col: number;
  readonly rows: readonly number[];
  readonly need: number;
  /** Rows whose text a filled cell past empty ones cuts off, not the next cell. */
  readonly further: readonly number[];
}

export function cutLine(c: CutColumn): string {
  const letters = columnLetters(c.col);
  const named = c.rows.slice(0, NAMED).map((r) => `${letters}${r}`);
  const more = c.rows.length > NAMED ? ` and ${c.rows.length - NAMED} more` : "";
  const them = c.rows.length === 1 ? "it" : "them";
  const width = widthFor(c.need, WIDEST_COLUMN);
  const now = Math.round((c.sheet.cols.get(c.col)?.size ?? c.sheet.defaultWidth) * 100) / 100;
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
  return `${c.sheet.name} column ${letters}: ${named.join(", ")}${more}, which this save wrote, ${c.rows.length === 1 ? "shows its" : "show their"} text cut off by ${by}; ${how}`;
}

/** Each column with text the save wrote that the next cell cuts off now. */
export function cutWritten(after: WorkbookModel, edits: readonly SheetEdit[]): CutColumn[] {
  return after.sheets.flatMap((s) => {
    if (s.kind !== "worksheet") return [];
    const cut = new Map<number, { rows: number[]; need: number; further: number[] }>();
    for (const [row, col] of writtenAfter(
      edits.filter((e) => "sheet" in e && e.sheet === s.name),
    )) {
      const c = s.cells.get(row, col);
      const at = c === undefined ? null : cutOf(after, s, c);
      if (at === null) continue;
      const was = cut.get(col) ?? { rows: [], need: 0, further: [] };
      cut.set(col, {
        rows: [...was.rows, row],
        need: Math.max(was.need, at.need),
        further: at.next ? was.further : [...was.further, row],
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
      }));
  });
}
