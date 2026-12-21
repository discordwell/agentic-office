// The departures a batch added and fixed at the cells it wrote: each region column's departures before and after,
// as the view words them, with the sheet's name in front.
import type { CellAt } from "@agentic-office/types";
import { quoteSheet } from "@agentic-office/types";
import { departureText } from "../regions/columns.ts";
import { regionsOf } from "../regions/index.ts";
import type { WorkbookModel } from "../sml/index.ts";

export function departuresAt(model: WorkbookModel, cells: readonly CellAt[]): Set<string> {
  const want = new Set(cells.map((c) => `${String(c.sheet)}!${c.row},${c.col}`));
  const sheets = new Set(cells.map((c) => c.sheet));
  const out = new Set<string>();
  for (const s of model.sheets) {
    if (!sheets.has(s.key)) continue;
    for (const r of regionsOf(s, model))
      for (const p of r.columns)
        for (const d of p.departures)
          if (want.has(`${String(s.key)}!${d.at.row},${d.at.col}`))
            out.add(`${quoteSheet(s.name)}!${departureText(d, model)}`);
  }
  return out;
}

export function departureChanges(
  before: WorkbookModel,
  after: WorkbookModel,
  cells: readonly CellAt[],
): { readonly added: readonly string[]; readonly fixed: readonly string[] } {
  const was = departuresAt(before, cells);
  const now = departuresAt(after, cells);
  return { added: [...now].filter((d) => !was.has(d)), fixed: [...was].filter((d) => !now.has(d)) };
}
