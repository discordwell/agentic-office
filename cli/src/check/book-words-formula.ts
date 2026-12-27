// Words that begin with "=", "=net profit + interest" written beside a figure to say how it was made: Excel takes them for a
// formula of names it does not know, and shows #NAME? where they were to be read. Two words with nothing but a space
// between them, neither of them a name of the workbook, stand in no formula.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** The longest one given whole. */
const LONG = 80;
/** What stands in quotes, a text or a sheet's name, and in the brackets of a table. */
const QUOTED = /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]/gu;
const WORDS = /(?<![\p{L}\p{N}_.!$])\p{L}{2,} +\p{L}{2,}(?![\p{L}\p{N}_.!(])/gu;

const known = new WeakMap<WorkbookModel, ReadonlySet<string>>();
function namesOf(model: WorkbookModel): ReadonlySet<string> {
  const names = known.get(model) ?? new Set([...model.names.map((n) => n.name), ...model.sheets.flatMap((s) => s.tables.map((t) => t.name))].map((n) => n.toLowerCase()));
  known.set(model, names);
  return names;
}

/** Whether what a cell holds as a formula is words. */
export function isWords(model: WorkbookModel, c: CellModel): boolean {
  const bare = c.formula === null || !/\p{L} +\p{L}/u.test(c.formula.stored) ? "" : c.formula.stored.replace(QUOTED, "1");
  return [...bare.matchAll(WORDS)].some(([two]) => two.split(/ +/u).every((w) => !namesOf(model).has(w.toLowerCase())));
}

const wordsOn = (model: WorkbookModel, sheet: SheetModel): CellModel[] => sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).filter((c) => isWords(model, c)));

export function wordsAsFormulas({ was, now }: BookLook): Finding[] {
  const from = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([old, s]) => [s, old] as const));
  const all = now.model.sheets.flatMap((sheet) => {
    const [old, found] = [from.get(sheet), wordsOn(now.model, sheet)];
    const had = new Set(was === null || old === undefined || found.length === 0 ? [] : wordsOn(was.model, old).map((c) => c.formula?.stored));
    const cells = found.filter((c) => !had.has(c.formula?.stored));
    return cells.length === 0 ? [] : [{ sheet, cells }];
  });
  const cells = all.flatMap((a) => a.cells);
  const [first] = cells;
  if (first === undefined) return [];
  const one = cells.length === 1;
  const stored = first.formula?.stored ?? "";
  return [
    {
      key: `unread formula words ${all.map((a) => a.sheet.name).join("|")}`,
      at: all.map(({ sheet, cells: on }) => cellsOn(sheet.name, on.map((c) => c.at))).join("; "),
      seen: `${one ? "it holds words that begin" : "they hold words that begin"} with "=", which Excel takes for a formula and shows as an error: \`=${stored.length > LONG ? `${stored.slice(0, LONG - 1)}…` : stored}\``,
      fix: `Write ${one ? "it" : "them"} as text (openpyxl: cell.data_type = "s" once the value is set), or without the "="`,
      rank: 1,
    },
  ];
}
