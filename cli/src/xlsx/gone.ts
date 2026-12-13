// The receipt's line for each sheet a save deleted: its name, words and notes that the saved workbook still holds in
// any part, or none (gone-text.ts). A word another sheet shows too is left out: it stays with that sheet.
import { shownText } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import { goneLine, telling } from "../gone-text.ts";

function wordsOf(model: WorkbookModel, s: SheetModel): string[] {
  const out: string[] = [];
  for (const r of s.cells.rowNumbers())
    for (const c of s.cells.row(r)) out.push(shownText(c, model).shown);
  return [...out, ...s.notes.map((n) => n.text)];
}

export function goneSheets(
  file: string,
  before: WorkbookModel,
  written: readonly SheetEdit[],
): string[] {
  const names = written.flatMap((e) =>
    e.kind === "tab" && e.item.delete !== undefined ? [e.item.delete] : [],
  );
  return names.flatMap((name) => {
    const s = before.sheets.find((x) => x.name === name);
    if (s === undefined) return [];
    const kept = new Set(
      before.sheets.filter((x) => x !== s).flatMap((x) => wordsOf(before, x).map((w) => w.trim())),
    );
    return [
      goneLine(`the deleted sheet ${name}`, file, telling([name, ...wordsOf(before, s)], kept)),
    ];
  });
}
