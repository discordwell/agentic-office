// What still reads a sheet that the workbook does not hold: Excel puts a sheet's new name into every formula and
// name that reads it, and a library that writes the file does not, so the old name stands in each of them and the cells
// show an error.
import { formatA1 } from "@agentic-office/types";
import { renameSheet, tokenizeFormula } from "../../core/formula/index.ts";
import { unreadBy } from "../../core/sheet-ops/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { areasOf } from "../xlsx/areas.ts";
import { cut, some, type Finding } from "./things.ts";

interface Reader {
  /** A cell of a sheet, or what else holds the formula, as a person points to it: `the name "Prices"`. */
  readonly at: string | { readonly on: string; readonly row: number; readonly col: number };
  readonly formula: string;
}

/** Every formula of a workbook's cells and names with its place; its lists and rules (cli/src/check/book-unread-rules.ts) and its charts (charts-drawn.ts) have their own finders. */
function readersOf(m: WorkbookModel): Reader[] {
  return [
    ...m.sheets.flatMap((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).flatMap((c) => (c.formula === null ? [] : [{ at: { on: s.name, ...c.at }, formula: c.formula.stored }])))),
    ...m.names.filter((n) => n.builtin === null).map((n) => ({ at: `the name "${n.name}"`, formula: n.formula })),
  ];
}

/** Where formulas stand, the cells of a sheet by their areas: `Summary!B3:B5`, `the name "Prices"`. */
function placesOf(readers: readonly Reader[]): string[] {
  const cells = readers.flatMap(({ at }) => (typeof at === "string" ? [] : [at]));
  const areas = [...Map.groupBy(cells, (c) => c.on)].flatMap(([on, cs]) => areasOf(cs).map((a) => formatA1(a, on)));
  return [...areas, ...new Set(readers.flatMap(({ at }) => (typeof at === "string" ? [at] : [])))];
}

/** The sheets of this workbook that a formula names and the workbook does not hold; none for one that Excel does not read, which cli/src/check/book-unread.ts names. */
function lostIn(m: WorkbookModel, formula: string, held: ReadonlySet<string>): string[] {
  const [host] = m.sheets;
  if (host === undefined || !formula.includes("!")) return [];
  const read = tokenizeFormula(formula.replace(/^=/u, ""));
  if (!read.ok) return [];
  const names = read.tokens.list.flatMap((t) => (t.kind !== "ref" || t.prefix === null || t.prefix.book !== null ? [] : [t.prefix.first, t.prefix.last]));
  const lost = names.filter((n): n is string => n !== null && n !== "" && !held.has(n.toLowerCase()));
  return lost.length > 0 && unreadBy(formula, host, m).some((why) => why.code === "formula_invalid") ? [] : lost;
}
const heldBy = (m: WorkbookModel): ReadonlySet<string> => new Set(m.sheets.map((s) => s.name.toLowerCase()));

/** Whether a cell's formula reads a sheet that its workbook does not hold. */
export const readsLost = (m: WorkbookModel): ((c: CellModel | undefined) => boolean) => {
  const held = heldBy(m);
  return (c) => c?.formula != null && lostIn(m, c.formula.stored, held).length > 0;
};

/** The formulas that name a sheet their workbook does not hold, once for each such sheet. */
function lostReaders(m: WorkbookModel): (Reader & { readonly name: string })[] {
  const held = heldBy(m);
  return readersOf(m).flatMap((r) => [...new Map(lostIn(m, r.formula, held).map((n) => [n.toLowerCase(), n])).values()].map((name) => ({ ...r, name })));
}

/** `still`: each old sheet with the one it is now. A formula that read no sheet of the old workbook either had the fault then. */
export function lostSheets(was: WorkbookModel | null, now: WorkbookModel, still: ReadonlyMap<SheetModel, SheetModel>): Finding[] {
  const all = lostReaders(now);
  const had = new Set(was === null || all.length === 0 ? [] : lostReaders(was).map((r) => r.formula));
  return [...Map.groupBy(all.filter((r) => !had.has(r.formula)), (r) => r.name.toLowerCase())].flatMap(([name, readers]): Finding[] => {
    const [first] = readers;
    if (first === undefined) return [];
    const old = was?.sheets.find((s) => s.name.toLowerCase() === name);
    const to = old === undefined ? undefined : still.get(old)?.name;
    const places = placesOf(readers);
    const [reads, each] = readers.length === 1 ? ["it reads", "it"] : ["they read", "each"];
    const written = to === undefined ? null : renameSheet(first.formula.replace(/^=/u, ""), first.name, to)?.text;
    const shown = (formula: string): string => `\`=${cut(formula.replace(/^=/u, ""), 80)}\``;
    return [
      {
        ...{ key: `reads a lost sheet ${name}`, at: some(places), rank: 1 },
        seen: `${reads} a sheet "${old?.name ?? first.name}", ${shown(first.formula)}, ${to === undefined ? "that the workbook does not hold" : `which is named "${to}" now`}: an error stands in place of the figures`,
        fix: written == null ? `Have ${each} read a sheet that holds those figures${old === undefined ? "" : ", or put the sheet back"}` : `Write the new name in ${each}, ${shown(written)}`,
      },
    ];
  });
}
