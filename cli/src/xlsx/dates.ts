// The words a workbook save wrote, by place, and the texts the workbook held before it, for the receipt's line of
// dates no source gives (dates-said.ts): a typed cell's text or date and a note's text; a formula's value is the
// workbook's own working, not words the save gave.
import { shownText } from "@agentic-office/service/core/regions";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { cellText, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { ValueInput } from "@agentic-office/types";

const wordsOf = (v: ValueInput): string =>
  typeof v === "string"
    ? v
    : v !== null && typeof v === "object"
      ? "text" in v
        ? v.text
        : v.date
      : "";

/** Each place's words the save wrote: a cell it set, a row it inserted, a note it added or changed. */
export function writtenWords(edits: readonly SheetEdit[]): { at: string; text: string }[] {
  return edits.flatMap((e) => {
    if (e.kind === "set") return [{ at: `${e.sheet}!${e.at}`, text: wordsOf(e.value) }];
    if (e.kind === "note" && e.text !== null)
      return [{ at: `the note on ${e.sheet}!${e.at}`, text: e.text }];
    if (e.kind === "insert" && e.values !== null)
      return e.values.map((row) => ({
        at: `${e.sheet}, a row inserted after row ${e.after}`,
        text: Object.values(row).map(wordsOf).join(" "),
      }));
    return [];
  });
}

/** Every text the workbook holds: its sheets' names, each cell as the folder and as Excel show it, and its notes. */
export function bookTexts(model: WorkbookModel): string[] {
  return model.sheets.flatMap((s) => [
    s.name,
    ...s.cells
      .rowNumbers()
      .flatMap((r) => s.cells.row(r))
      .flatMap((c) => [cellText(c, model), shownText(c, model).shown]),
    ...s.notes.map((n) => n.text),
  ]);
}
