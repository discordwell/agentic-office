// Rows a save filled just below a sheet's filter buttons, which the buttons leave out: a filter sorts and hides only
// the rows of its range, so the receipt names them and the line that takes them in.
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import type { WorkbookLayout } from "./layout.ts";

/** How many rows right below the sheet's filter hold something in its columns, with no empty row between. */
function rowsBelow(sheet: SheetModel): number {
  const f = sheet.autoFilter;
  if (f === null) return 0;
  let n = 0;
  const filled = (row: number): boolean => {
    for (let col = f.left; col <= f.right; col++)
      if ((sheet.cells.get(row, col)?.input.kind ?? "empty") !== "empty") return true;
    return false;
  };
  while (filled(f.bottom + n + 1)) n++;
  return n;
}

/** One line for each sheet whose filter has more filled rows right below it than before the save. */
export function belowFilters(before: WorkbookModel, after: WorkbookLayout): string[] {
  const out: string[] = [];
  for (const [path, layout] of after.sheets) {
    const now = after.model.sheets.find((s) => s.name === layout.name);
    const was = before.sheets.find((s) => s.name === layout.name);
    const f = now?.autoFilter ?? null;
    if (now === undefined || f === null) continue;
    const n = rowsBelow(now);
    if (n <= (was === undefined ? 0 : rowsBelow(was))) continue;
    const rows = n === 1 ? `row ${f.bottom + 1}` : `rows ${f.bottom + 1} to ${f.bottom + n}`;
    const grown = formatA1({ ...f, bottom: f.bottom + n }, null);
    out.push(
      `${rows}, right below the filter buttons on ${formatA1(f, null)}, are not in their range: write \`# filter buttons on ${grown}\` in ${path} to take them in`,
    );
  }
  return out;
}
