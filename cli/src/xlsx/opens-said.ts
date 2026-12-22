// The sheet a workbook opens on, said by a save that adds a sheet to one that held something: whoever opens the file
// sees the sheet its last reader left it on, and not the one the save added.
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { WorkbookModel } from "@agentic-office/service/core/sml";

export function opensSaid(before: WorkbookModel, after: WorkbookModel, written: readonly SheetEdit[]): string[] {
  // A copy is made in a step before the rest, so `before` may hold it: the save's own edits name what it added.
  const names = new Set(written.flatMap((e) => (e.kind === "tab" && e.item.add !== undefined ? [e.item.add] : [])));
  const added = after.sheets.find((s) => names.has(s.name) && s.state === "visible");
  const opens = after.sheets.find((s) => s.key === after.opens);
  const asked = written.some((e) => e.kind === "tab" && e.item.open !== undefined);
  const held = before.sheets.some((s) => s.used !== null);
  if (added === undefined || opens === undefined || asked || !held || opens === added) return [];
  return [
    `the file opens on ${opens.name}, as before: \` · opens here\` at the end of the line of ${added.name} in book.md opens it there`,
  ];
}
