// One cell of a read workbook as the contract gives it: the text Excel shows under its number format, and its typed
// value. A number under a date format is a date, or a datetime when the format shows a clock (hours, minutes or
// seconds), so a midnight datetime stays one; a time format gives a datetime on the serial's day. An error value
// reads as its code in text. A formula gives its cached value; with none the cell is empty.
import type { WorkbookCell, WorkbookReadCell } from "@agentic-office/contracts";
import { columnLetters } from "@agentic-office/types";
import { valueOf } from "../core/regions/grid.ts";
import { rawText } from "../core/regions/shown.ts";
import {
  formatKind,
  renderNumber,
  type CellModel,
  type CellValue,
  type WorkbookModel,
} from "../core/sml/index.ts";
import { isMinute } from "../core/sml/numfmt-date.ts";
import { parseCode } from "../core/sml/numfmt-parse.ts";
import { dateOfSerial, instantOfSerial } from "./serial.ts";

export const EMPTY_CELL: WorkbookCell = { type: "empty" };

/** Whether the code's first section shows a clock: an hour, a second, or an m that reads as minutes. */
function hasClock(code: string): boolean {
  const toks = parseCode(code)[0]?.toks ?? [];
  return toks.some(
    (t, k) =>
      t.k === "elapsed" ||
      (t.k === "date" &&
        (t.unit === "h" || t.unit === "s" || (t.unit === "m" && isMinute(toks, k)))),
  );
}

function typedOf(v: CellValue, code: string, date1904: boolean): WorkbookCell {
  switch (v.kind) {
    case "text":
      return v.s === "" ? EMPTY_CELL : { type: "text", value: v.s };
    case "bool":
      return { type: "boolean", value: v.b };
    case "error":
      return { type: "text", value: v.e };
    case "number": {
      if (!Number.isFinite(v.n)) return EMPTY_CELL;
      const kind = formatKind(code);
      if (kind === "date" && !hasClock(code))
        return { type: "date", value: dateOfSerial(v.n, date1904) };
      if (kind === "date" || kind === "time")
        return { type: "datetime", value: instantOfSerial(v.n, date1904) };
      return { type: "number", value: v.n };
    }
  }
}

/** What Excel shows: the value under the code, a number trimmed of its format's padding; the raw number when the code
 * is not drawn. */
function shownOf(v: CellValue, code: string, date1904: boolean): string {
  const r = renderNumber(v, code, date1904);
  if ("shown" in r) return v.kind === "number" ? r.shown.trim() : r.shown;
  return v.kind === "number" ? rawText(v.n) : v.kind === "text" ? v.s : "";
}

export function readCell(
  c: CellModel | undefined,
  model: WorkbookModel,
  sheet: string,
  row: number,
  col: number,
): WorkbookReadCell {
  const at = { sheet, cell: `${columnLetters(col)}${row}` };
  const v = c === undefined ? null : valueOf(c);
  if (c === undefined || v === null) return { at, shown: "", value: EMPTY_CELL };
  const code = model.styles.xf(c.xf)?.code ?? "General";
  const value = typedOf(v, code, model.date1904);
  return { at, shown: value.type === "empty" ? "" : shownOf(v, code, model.date1904), value };
}
