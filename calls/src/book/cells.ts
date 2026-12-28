// A workbook's cells as data: what each holds, what a reader sees in it, its formula and its comments.
import { shownText, valueOf } from "@agentic-office/service/core/regions";
import { AMERICAN_HABITS, formatKind, remarksIn, type CellModel, type Habits, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { cellSaid } from "./address.ts";
import type { BookCell, BookComment, CellValue } from "./types.ts";

const DAY_MS = 86_400_000;
const two = (n: number): string => String(n).padStart(2, "0");

/** A day's serial as "2027-04-03", with its time "2027-04-03T14:30"; null for one before the first day Excel counts. */
function dateOf(serial: number, date1904: boolean): string | null {
  // To the second, as a time is kept: 14:30 is no whole part of a day.
  const seconds = Math.round((serial % 1) * 86_400);
  const day = Math.floor(serial) + (seconds === 86_400 ? 1 : 0);
  // Excel counts a 29 February 1900 that never was, day 60, and no day past the year 9999.
  if (day < (date1904 ? 0 : 1) || (!date1904 && day === 60) || day > (date1904 ? 2_957_003 : 2_958_465)) return null;
  // Serial 1 is 1900-01-01 and serial 60 Excel's 29 February 1900, so from serial 61 on a day counts from 1899-12-30.
  const first = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, day < 61 ? 31 : 30);
  const at = new Date(first + day * DAY_MS);
  const time = seconds % 86_400;
  const date = `${String(at.getUTCFullYear()).padStart(4, "0")}-${two(at.getUTCMonth() + 1)}-${two(at.getUTCDate())}`;
  if (time === 0) return date;
  const clock = `${two(Math.floor(time / 3600))}:${two(Math.floor(time / 60) % 60)}`;
  return `${date}T${clock}${time % 60 === 0 ? "" : `:${two(time % 60)}`}`;
}

/** What a cell holds: a number that shows as a day is that day. */
export function valueIn(c: CellModel | undefined, model: WorkbookModel): CellValue {
  const v = c === undefined ? null : valueOf(c);
  if (c === undefined || v === null) return null;
  switch (v.kind) {
    case "text":
      return v.s;
    case "bool":
      return v.b;
    case "error":
      return { error: v.e };
    case "number": {
      const day = formatKind(model.styles.xf(c.xf)?.code ?? "General") === "date" ? dateOf(v.n, model.date1904) : null;
      return day === null ? v.n : { date: day };
    }
  }
}

const NONE: readonly BookComment[] = [];

/** A sheet's comments, by the address of their cell. */
export function commentsOn(sheet: SheetModel): ReadonlyMap<string, readonly BookComment[]> {
  const on = Map.groupBy(sheet.notes, (n) => cellSaid(n.at.row, n.at.col));
  return new Map([...on].map(([cell, notes]) => [cell, notes.flatMap((n) => remarksIn(n).map((r) => ({ author: r.author, date: n.date, text: r.text })))]));
}

/** One cell's data. A cell the file does not hold is an empty one. */
export function cellOf(model: WorkbookModel, sheet: SheetModel, row: number, col: number, comments: ReturnType<typeof commentsOn>, habits: Habits = AMERICAN_HABITS): BookCell {
  const c = sheet.cells.get(row, col);
  const cell = cellSaid(row, col);
  return {
    sheet: sheet.name,
    cell,
    value: valueIn(c, model),
    shown: c === undefined ? "" : shownText(c, model, habits).shown,
    formula: c?.input.kind === "formula" ? c.input.text : null,
    comments: comments.get(cell) ?? NONE,
  };
}
