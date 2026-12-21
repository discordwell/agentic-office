// What the files under sheets/ say of a sheet whose name a line of book.md changes: which file holds the lines the
// folder laid out for it. A file moved or copied keeps its head line, `# Tarn: A1:C9, 27 cells with content`, or at
// least half of its other lines where it was typed again under the new name; a file written anew keeps no head line.
import type { SheetFiles } from "@agentic-office/service/ao/xlsx";
import { sheetPath, type WorkbookLayout } from "./layout.ts";

/** The text a file has in the folder now; null when it is gone. */
export type Now = (path: string) => string | null;

const linesOf = (text: string): string[] =>
  text.split("\n").flatMap((l) => (l.trim() === "" ? [] : [l.trim()]));

/** Whether the text has the head line the folder gives the sheet's file. */
export const headed = (text: string, name: string): boolean =>
  linesOf(text).some((l) => l.startsWith(`# ${name}: `));

/** Whether the text is that of the sheet laid out as `was`: its head line, or half of its lines that are no facts. */
function holds(text: string, was: string, layout: WorkbookLayout): boolean {
  if (headed(text, was)) return true;
  const own = linesOf(layout.sheets.get(sheetPath(was))?.text ?? "").filter((l) => !l.startsWith("#"));
  const now = new Set(linesOf(text));
  return own.length > 0 && own.filter((l) => now.has(l)).length * 2 >= own.length;
}

export const sheetFiles = (layout: WorkbookLayout, now: Now): SheetFiles => ({
  says(was, to) {
    const [old, made] = [now(sheetPath(was)), now(sheetPath(to))];
    if (made !== null && !holds(made, was, layout)) return "apart";
    if (old === null) return made === null ? "nothing" : "moved";
    return headed(old, was) ? "nothing" : "moved";
  },
  over(was, to) {
    const there = now(sheetPath(to));
    return there !== null && now(sheetPath(was)) === null && headed(there, was);
  },
  beside(was, to) {
    const [old, made] = [now(sheetPath(was)), now(sheetPath(to))];
    return old !== null && headed(old, was) && made !== null && !holds(made, was, layout);
  },
});
