// What the saves of a piece of work left untrue in a PDF: the name one page's field gives and another's still gives as
// it was, a day a third field counts from; the old figure in a sentence whose table prints the new one, a total its
// rows no longer add up to; and the sums the file prints that do not work out.
import { pagePlaces, pairedPlaces, pdfPlaces, printedPlaces, untrueIn, type PdfWords, type Place, type Untrue } from "@agentic-office/service/ao";
import type { Paths } from "@agentic-office/host/state";
import { leftUntrue, sumsSaid, today, type LeftUntrue } from "../left-untrue.ts";
import { isPage, type PdfBase } from "./folder.ts";

/** An open's line on the sums the file prints that do not work out. */
export const pdfSums = (base: PdfBase): string[] => sumsSaid([...pdfPlaces(base), ...printedPlaces(base.files)]);

/** The form, the notes and what the pages print. */
const wordsOf = ({ fields, notes, files }: PdfBase): PdfWords => ({
  fields: fields.map(({ anchor, name, value }) => ({ anchor, name, value })),
  notes: notes.map(({ anchor, text, mine }) => ({ anchor, text, mine })),
  files: Object.fromEntries(Object.entries(files).filter(([path]) => path === "fields.md" || path === "notes.md" || isPage(path))),
});

/**
 * What is said of words the pages print: an old value that still stands, a sum, a product. Not a stamp behind the
 * change, a heading's number or a blank to fill in, which printed lines, read without their styles, do not tell apart.
 */
const PRINTED = /^(?:standing|sum|made) /u;
const sayable = ({ key, at }: Untrue): boolean => PRINTED.test(key) || !at.includes("pages/");

/** The places of the PDF before the work and after it; the pages' only where one prints other words. */
function placesOf(was: PdfWords, now: PdfWords): { readonly before: readonly Place[]; readonly after: readonly Place[] } {
  const [before, after] = [pagePlaces(was.files), pagePlaces(now.files)];
  const same = before.length === after.length && before.every((p, k) => p.text === after[k]?.text);
  return same
    ? { before: pdfPlaces(was), after: pdfPlaces(now) }
    : { before: [...pdfPlaces(was), ...before], after: [...pdfPlaces(now), ...pairedPlaces(before, after)] };
}

/** `was`: the form as this save found it; `now`: as it left it; null where the save wrote nothing. */
export function pdfUntrue(p: Paths, was: PdfBase, now: PdfBase, env: NodeJS.ProcessEnv): LeftUntrue | null {
  if (was.version === now.version) return null;
  return leftUntrue(p, { version: was.version, found: () => JSON.stringify(wordsOf(was)) }, env, (found) =>
    untrueIn(placesOf(JSON.parse(found) as PdfWords, wordsOf(now)), () => [], today()).filter(sayable),
  );
}
