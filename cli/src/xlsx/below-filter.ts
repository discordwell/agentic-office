// Rows a save filled just below the range a sheet's filter buttons had, which their range now leaves out: a filter sorts
// and hides only the rows of its range, so the receipt names them and the line that takes them in. Rows a changed range
// leaves out are the line's own choice and get no note.
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, type Area } from "@agentic-office/types";
import type { WorkbookLayout } from "./layout.ts";

/** How many rows right below `area` hold something in its columns, with no empty row between. */
function rowsBelow(sheet: SheetModel, area: Area): number {
  let n = 0;
  const filled = (row: number): boolean => {
    for (let col = area.left; col <= area.right; col++)
      if ((sheet.cells.get(row, col)?.input.kind ?? "empty") !== "empty") return true;
    return false;
  };
  while (filled(area.bottom + n + 1)) n++;
  return n;
}

/** One line for each sheet whose save filled rows right below its filter's old range that its range leaves out. */
export function belowFilters(before: WorkbookModel, after: WorkbookLayout): string[] {
  const out: string[] = [];
  for (const [path, layout] of after.sheets) {
    const now = after.model.sheets.find((s) => s.name === layout.name);
    const was = before.sheets.find((s) => s.name === layout.name);
    const [had, f] = [was?.autoFilter ?? null, now?.autoFilter ?? null];
    if (now === undefined || was === undefined || had === null || f === null) continue;
    const [old, added] = [rowsBelow(was, had), rowsBelow(now, had)];
    const last = had.bottom + added;
    if (added <= old || last <= f.bottom) continue;
    const first = Math.max(had.bottom + old + 1, f.bottom + 1);
    const rows = first === last ? `row ${last}, filled` : `rows ${first} to ${last}, filled`;
    const grown = formatA1({ ...f, bottom: last }, null);
    out.push(
      `${rows} right below ${formatA1(had, null)}, ${first === last ? "is" : "are"} not in the filter buttons' range ${formatA1(f, null)}: write \`# filter buttons on ${grown}\` in ${path} to take them in`,
    );
  }
  return out;
}
