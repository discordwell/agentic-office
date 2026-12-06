// Shared-formula expansion: a write that reaches any member of a shared group, master or follower, first gives
// every member its own <f>, the master's formula translated to it, with t, si and ref gone. Only that group's cells
// change. The writer makes no new shared group, and does not share the members again after the edit.
import type { CellModel, SheetModel } from "../sml/index.ts";

const cellKey = (row: number, col: number): string => `${row},${col}`;

/** Every member of each shared group that one of `cells` (by "row,col") belongs to, in sheet order. */
export function groupMembers(sheet: SheetModel, cells: ReadonlySet<string>): CellModel[] {
  const groups = new Set<number>();
  for (const key of cells) {
    const [row = 0, col = 0] = key.split(",").map(Number);
    const si = sheet.cells.get(row, col)?.formula?.shared?.si;
    if (si !== undefined) groups.add(si);
  }
  if (groups.size === 0) return [];
  const out: CellModel[] = [];
  for (const r of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(r)) {
      const f = c.formula;
      if (f?.shared != null && groups.has(f.shared.si)) out.push(c);
    }
  return out;
}

export { cellKey };
