// The departures a batch added and fixed at the cells it wrote: each region column's departures before and after,
// as the view words them, with the sheet's name in front.
import type { CellAt } from "@agentic-office/types";
import { quoteSheet } from "@agentic-office/types";
import { departureText } from "../regions/columns.ts";
import { regionsOf } from "../regions/index.ts";
import type { WorkbookModel } from "../sml/index.ts";

export function departuresAt(model: WorkbookModel, cells: readonly CellAt[]): Set<string> {
  const bySheet = Map.groupBy(cells, (c) => c.sheet);
  const out = new Set<string>();
  for (const s of model.sheets) {
    const want = bySheet.get(s.key);
    if (want === undefined) continue;
    for (const r of regionsOf(s, model)) {
      // A column's departures stand in its region's rows.
      const inside = Map.groupBy(want.filter((c) => c.row >= r.range.top && c.row <= r.range.bottom), (c) => c.col);
      if (inside.size === 0) continue;
      for (const p of r.columns) {
        const rows = new Set(inside.get(p.col)?.map((c) => c.row));
        if (rows.size === 0) continue;
        for (const d of p.departures) if (rows.has(d.at.row)) out.add(`${quoteSheet(s.name)}!${departureText(d, model)}`);
      }
    }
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
