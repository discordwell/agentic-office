// What the saves of a piece of work left untrue in a PDF's form: the name one page's field gives and another's still
// gives as it was, a day a third field counts from.
import { pdfPlaces, untrueIn, type PdfWords } from "@agentic-office/service/ao";
import type { Paths } from "@agentic-office/host/state";
import { leftUntrue, today, type LeftUntrue } from "../left-untrue.ts";
import type { PdfBase } from "./folder.ts";

/** The form and the notes, without the pages, which no save changes. */
const wordsOf = ({ fields, notes, files }: PdfBase): PdfWords => ({
  fields: fields.map(({ anchor, name, value }) => ({ anchor, name, value })),
  notes: notes.map(({ anchor, text, mine }) => ({ anchor, text, mine })),
  files: Object.fromEntries(Object.entries(files).filter(([path]) => path === "fields.md" || path === "notes.md")),
});

/** `was`: the form as this save found it; `now`: as it left it; null where the save wrote nothing. */
export function pdfUntrue(p: Paths, was: PdfBase, now: PdfBase, env: NodeJS.ProcessEnv): LeftUntrue | null {
  if (was.version === now.version) return null;
  return leftUntrue(p, { version: was.version, found: () => JSON.stringify(wordsOf(was)) }, env, (found) =>
    untrueIn({ before: pdfPlaces(JSON.parse(found) as PdfWords), after: pdfPlaces(wordsOf(now)) }, () => [], today()),
  );
}
