// The receipt's line for each sheet a save deleted: its name, words and notes that the saved workbook still holds in
// any part, or none (gone-text.ts). A word another sheet shows too is left out: it stays with that sheet, one the save
// made or wrote among them.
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

/** Texts named one by one; past this many the rest are counted. */
const NAMED = 3;

/** The texts of the deleted sheet that others show since this save wrote them there, which are no leftovers. */
function shownSince(texts: readonly string[]): string {
  if (texts.length === 0) return "";
  const named = texts.slice(0, NAMED).map((t) => `"${t}"`).join(", ");
  const more = texts.length > NAMED ? ` and ${texts.length - NAMED} more` : "";
  return ` Not counted, as other sheets show ${texts.length === 1 ? "it" : "them"} since this save: ${named}${more}.`;
}

export function goneSheets(
  file: string,
  before: WorkbookModel,
  after: WorkbookModel,
  written: readonly SheetEdit[],
): string[] {
  const names = written.flatMap((e) =>
    e.kind === "tab" && e.item.delete !== undefined ? [e.item.delete] : [],
  );
  const shown = new Set(after.sheets.flatMap((x) => wordsOf(after, x).map((w) => w.trim())));
  return names.flatMap((name) => {
    const s = before.sheets.find((x) => x.name === name);
    if (s === undefined) return [];
    const kept = new Set(
      before.sheets.filter((x) => x !== s).flatMap((x) => wordsOf(before, x).map((w) => w.trim())),
    );
    const own = telling([name, ...wordsOf(before, s)], kept);
    const left = own.filter((t) => !shown.has(t));
    return [
      goneLine(`the deleted sheet ${name}`, file, left) + shownSince(own.filter((t) => shown.has(t))),
    ];
  });
}
