// A sorted block as the receipt reads it, and how it names one of its rows.
import type { SortedRows } from "@agentic-office/contracts";
import type { SortRows } from "@agentic-office/types";
import { isFilled, shownText, valueOf } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";

/** The workbook right before the sort and as it left it, the sort, and where its rows went. */
export interface Sorted {
  readonly before: WorkbookModel;
  readonly after: WorkbookModel;
  readonly op: SortRows;
  readonly rows: SortedRows;
}

const SHOWN = 32;
export const short = (s: string): string => (s.length > SHOWN ? `${s.slice(0, SHOWN - 1)}…` : s);
/** "a, b and c", past `most` "a, b and 4 more". */
export function listed(xs: readonly string[], most = 6): string {
  if (xs.length > most) return `${xs.slice(0, most).join(", ")} and ${xs.length - most} more`;
  const last = xs.at(-1) ?? "";
  return xs.length < 2 ? last : `${xs.slice(0, -1).join(", ")} and ${last}`;
}
export const sheetOf = (m: WorkbookModel, x: Sorted): SheetModel | undefined =>
  m.sheets.find((s) => s.key === x.op.sheet);

/** What names a row to a reader: its first words, else its first value. */
export function labelOf(model: WorkbookModel, sheet: SheetModel, row: number, [left, right]: readonly [number, number]): string {
  const cells = sheet.cells.row(row).filter((c) => c.at.col >= left && c.at.col <= right && isFilled(c));
  const c = cells.find((x) => valueOf(x)?.kind === "text") ?? cells[0];
  return c === undefined ? "" : short(shownText(c, model).shown.trim());
}
