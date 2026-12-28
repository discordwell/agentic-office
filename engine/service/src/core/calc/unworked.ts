// What a program that saved a workbook could not work out. LibreOffice 24.2 knows neither XLOOKUP nor FILTER nor LET:
// it writes the name in small letters, `_xlfn.xlookup(`, and #NAME? for its value, over the one Excel had stored. And a
// formula that stands as it was, comes to an error now and reads nothing that changed is one it cannot do either. None
// of these results is the formula's, nor is any of a formula that reads one: the workbook is read here as if it held none.
import type { CellAt } from "@agentic-office/types";
import type { CellModel, CellStore, SheetModel, WorkbookModel } from "../sml/index.ts";
import { graphOf } from "./affected.ts";
import { allCells, keyOf } from "./cells.ts";

const UNKNOWN = /_xlfn\.(?:_xlws\.)?([a-z][a-z\d.]*)(?=\()/gu;
/** The functions of a stored formula that the program which wrote it did not know, "XLOOKUP". */
export const unknownIn = (stored: string): string[] => [...new Set([...stored.matchAll(UNKNOWN)].map((m) => (m[1] ?? "").toUpperCase()))];
/** The formula with the names of those as Excel writes them. */
export const knownForm = (stored: string): string => stored.replace(UNKNOWN, (name) => name.replace(/[^.]+$/u, (last) => last.toUpperCase()).replace(/^_xlfn\.(?!_xlws)/iu, "_xlfn."));

/** A formula's text whatever program wrote it: its spaces and capitals outside a text, and TRUE() for TRUE. */
const plain = (stored: string): string =>
  stored
    .split(/("(?:[^"]|"")*")/u)
    .map((part, i) => (i % 2 === 1 ? part : part.replace(/\s+/gu, "").toUpperCase().replace(/\b(TRUE|FALSE)\(\)/gu, "$1")))
    .join("");

function withCells(s: SheetModel, others: ReadonlyMap<string, CellModel>): SheetModel {
  const { cells } = s;
  const as = (c: CellModel): CellModel => others.get(keyOf(c.at)) ?? c;
  const store: CellStore = {
    count: cells.count,
    srcOf: (c) => cells.srcOf(c),
    rowNumbers: () => cells.rowNumbers(),
    row: (r) => cells.row(r).map(as),
    same: () => undefined,
    get: (r, c) => {
      const cell = cells.get(r, c);
      return cell === undefined ? undefined : as(cell);
    },
  };
  return { ...s, cells: store };
}

/**
 * The workbook without the results its last program could not work out; itself where it holds none. `was`: the version
 * the change was made on. Whether one of them is an error of its own all the same shows once it is worked out.
 */
export function withoutUnworked(now: WorkbookModel, was: WorkbookModel): WorkbookModel {
  const old = new Map(now.sheets.map((s) => [s.key, was.sheets.find((x) => x.name === s.name)?.cells] as const));
  const formerly = (c: CellModel): CellModel | null => {
    const then = old.get(c.at.sheet)?.get(c.at.row, c.at.col);
    return then?.formula != null && c.formula !== null && plain(then.formula.stored) === plain(c.formula.stored) ? then : null;
  };
  const found = [...allCells(now)].filter((c) => {
    if (c.formula === null || c.cached === null) return false;
    if (unknownIn(c.formula.stored).length > 0) return true;
    const then = c.cached.kind === "error" ? formerly(c)?.cached : null;
    return then != null && then.kind !== "error";
  });
  if (found.length === 0) return now;
  const graph = graphOf(now);
  const without = new Map<string, CellModel>();
  const queue: CellAt[] = found.map((c) => c.at);
  for (let at = queue.pop(); at !== undefined; at = queue.pop()) {
    const c = now.sheets.find((s) => s.key === at?.sheet)?.cells.get(at.row, at.col);
    if (c?.formula == null || without.has(keyOf(at))) continue;
    without.set(keyOf(at), { ...c, cached: null, formula: { ...c.formula, stored: formerly(c)?.formula?.stored ?? knownForm(c.formula.stored) } });
    queue.push(...graph.dependents({ sheet: at.sheet, top: at.row, left: at.col, bottom: at.row, right: at.col }));
  }
  return { ...now, sheets: now.sheets.map((s) => withCells(s, without)) };
}
