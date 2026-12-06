// Defined names (ECMA-376 Part 1): a name's scope is the sheet its localSheetId counts in <sheets>, and the _xlnm.
// names are Excel's own.
import type { SheetKey } from "@agentic-office/types";
import { readFormula, type SheetNames } from "../formula/index.ts";
import type { DefinedName } from "./model.ts";
import type { NameEntry, SheetEntry } from "./workbook.ts";

const BUILTIN: ReadonlyMap<string, DefinedName["builtin"]> = new Map([
  ["_xlnm.print_area", "print_area"],
  ["_xlnm.print_titles", "print_titles"],
  ["_xlnm._filterdatabase", "filter_database"],
]);

export function sheetNames(sheets: readonly SheetEntry[]): SheetNames {
  const keys = new Map<string, SheetKey>();
  for (const s of sheets)
    if (!keys.has(s.name.toLowerCase())) keys.set(s.name.toLowerCase(), s.key);
  return { key: (name) => keys.get(name.toLowerCase()) ?? null };
}

export function definedNames(
  entries: readonly NameEntry[],
  sheets: readonly SheetEntry[],
  names: SheetNames,
): DefinedName[] {
  return entries.map((e) => ({
    name: e.name,
    scope: e.local === null ? null : (sheets[e.local]?.key ?? null),
    formula: e.formula,
    refs: readFormula(e.formula, names).refs,
    hidden: e.hidden,
    builtin: BUILTIN.get(e.name.toLowerCase()) ?? null,
    src: e.src,
  }));
}
