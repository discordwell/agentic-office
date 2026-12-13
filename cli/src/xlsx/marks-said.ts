// The receipt's line for a sheet the save added that took the print header and footer the book's sheets carry
// (core/sheet-write/marks.ts), such as a classification marking, so the agent knows its new sheet prints it.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { marksOf, marksText } from "@agentic-office/service/core/sheet-write";
import type { WorkbookModel } from "@agentic-office/service/core/sml";

export function marksSaid(file: string, before: WorkbookModel, after: WorkbookModel): string[] {
  const added = after.sheets.filter((s) => !before.sheets.some((b) => b.name === s.name));
  if (added.length === 0) return [];
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) return [];
  return added.flatMap((s) => {
    const marks = marksOf(o.doc, s);
    return marks === null
      ? []
      : [
          `${s.name} prints the page header and footer the book's sheets carry: "${marksText(marks)}"`,
        ];
  });
}
