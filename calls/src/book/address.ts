// Addresses as a program writes them, "Hires!B7", "'Night shift'!A2:D9", "Hires!5:7", "Hires!C:C" and "Hires", and the
// names of lines made of them.
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, parseA1, quoteSheet, type Area } from "@agentic-office/types";

/** Cells of one sheet. `whole`: rows or columns from end to end. */
export interface Place {
  readonly sheet: SheetModel;
  /** Null for the sheet itself. */
  readonly area: Area | null;
  readonly whole: "rows" | "cols" | null;
}

/** `area` as "B7", "A2:D9", "5:7" or "C:C". */
export const cellsSaid = (area: Area): string => formatA1(area, null);
export const cellSaid = (row: number, col: number): string => cellsSaid({ top: row, left: col, bottom: row, right: col });
export const addressOf = (sheet: string, cells: string): string => `${quoteSheet(sheet)}!${cells}`;

const unquoted = (name: string): string => (/^'.*'$/su.test(name) ? name.slice(1, -1).replaceAll("''", "'") : name);

const sheetNamed = (model: WorkbookModel, name: string): SheetModel | undefined =>
  model.sheets.find((s) => s.name === name) ??
  model.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());

/** The cells or the sheet an address names, or why it names none. */
export function placeOf(model: WorkbookModel, address: string): Place | { readonly code: string; readonly said: string } {
  const sheets = `The workbook's sheets are ${model.sheets.map((s) => s.name).join(", ")}.`;
  const at = address.lastIndexOf("!");
  const own = sheetNamed(model, unquoted(address.trim()));
  if (at < 0 && own !== undefined) return { sheet: own, area: null, whole: null };
  const cells = parseA1(address.slice(at + 1).trim());
  const [only, second] = model.sheets;
  const sheet = at >= 0 ? sheetNamed(model, unquoted(address.slice(0, at).trim())) : second === undefined ? only : undefined;
  if (sheet !== undefined && cells.ok) return { sheet, area: cells.range, whole: cells.whole ?? null };
  if (at >= 0 && sheet === undefined)
    return { code: "sheet_unknown", said: `No sheet is named ${unquoted(address.slice(0, at).trim())}. ${sheets}` };
  if (at < 0 && cells.ok)
    return { code: "sheet_missing", said: `${address} names no sheet, and the workbook has ${model.sheets.length}: write it as ${addressOf(only?.name ?? "", address)}. ${sheets}` };
  return { code: "address_unread", said: `${address} is no address: a cell is written Hires!B7, a range Hires!A2:D9, a row Hires!5:5. ${sheets}` };
}

export const isPlace = (p: ReturnType<typeof placeOf>): p is Place => "sheet" in p;

export const meets = (a: Area, b: Area): boolean =>
  a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;
