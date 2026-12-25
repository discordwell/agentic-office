// The name the saved book gives a sheet that a save's edits name as the folder laid it out: a rename in book.md that
// the same save made gives the sheet another, and a receipt names its cells as the file now does.
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { SheetEdit } from "./edits.ts";

/** Each sheet's name in `after`, found by its key in `before`; the name itself for a sheet `before` lacks. */
export function nowNamed(before: WorkbookModel, after: WorkbookModel): (sheet: string) => string {
  return (sheet) => {
    const key = before.sheets.find((s) => s.name === sheet)?.key;
    return after.sheets.find((s) => key !== undefined && s.key === key)?.name ?? sheet;
  };
}

/** The edits of each sheet of the saved workbook, `named` the name it gives one that they name. */
export function editsBySheet(edits: readonly SheetEdit[], named: (sheet: string) => string): (s: SheetModel) => readonly SheetEdit[] {
  const on = edits.flatMap((e) => ("sheet" in e ? [e] : []));
  const names = new Map([...new Set(on.map((e) => e.sheet))].map((name) => [name, named(name)] as const));
  const by = Map.groupBy(on, (e) => names.get(e.sheet));
  return (s) => by.get(s.name) ?? [];
}
