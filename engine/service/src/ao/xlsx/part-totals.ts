// A total that takes part of the rows above it. It is no cell unlike its column, which holds what it adds up: a row of
// totals is said once, with the rows its first total takes and leaves out. One over rows that hold one formula, which
// the rows it leaves out do not, as a saving a year under two blocks of costs, is the total of those rows: it is not
// said at all.
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { parseA1, type Area } from "@agentic-office/types";

const PART = /^(.+)!([A-Z]+)(\d+) covers (\S+), not (\S+)$/u;
const nameOf = (s: string): string =>
  s.startsWith("'") && s.endsWith("'") ? s.slice(1, -1).replaceAll("''", "'") : s;

const area = (a1: string): Area | null => {
  const p = parseA1(a1);
  return p.ok ? p.range : null;
};

/** Whether each row the total takes holds one formula, by the cells it names from its own, and no other row does. */
function ownRows(s: SheetModel, takes: Area, rows: Area): boolean {
  const form = (row: number): string | null => s.cells.get(row, takes.left)?.formula?.relative ?? null;
  const own = form(takes.top);
  if (own === null) return false;
  for (let row = rows.top; row <= rows.bottom; row++)
    if ((form(row) === own) !== (row >= takes.top && row <= takes.bottom)) return false;
  return true;
}

/** The departures but for those of totals over part of their rows, and what is said of these, a row of totals once. */
export function partTotals(
  model: WorkbookModel,
  departs: readonly string[],
): { readonly rest: string[]; readonly said: string[] } {
  const rows = new Map<string, { readonly first: string; readonly more: string[] }>();
  const rest = departs.filter((d) => {
    const [, sheet = "", col = "", row = "", takes = "", all = ""] = PART.exec(d) ?? [];
    const s = model.sheets.find((x) => x.name === nameOf(sheet));
    const [t, a] = [area(takes), area(all)];
    if (s === undefined || t === null || a === null) return true;
    if (ownRows(s, t, a)) return false;
    const key = [sheet, row, t.top, t.bottom, a.top, a.bottom].join("|");
    const known = rows.get(key);
    if (known === undefined) rows.set(key, { first: d, more: [] });
    else known.more.push(`${col}${row}`);
    return false;
  });
  const said = [...rows.values()].map(({ first, more }) => {
    const like = more.length === 0 ? "" : `, and ${more.join(", ")} likewise`;
    return `a total leaves out rows above it: ${first}${like}`;
  });
  return { rest, said };
}
