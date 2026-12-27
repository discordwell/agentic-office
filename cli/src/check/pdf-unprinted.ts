// Highlights, boxes and lines put on a PDF's pages that a printer leaves out: a note prints only where its flags say so
// (/F, Print), and a script that writes the note's own dictionary sets none. The screen shows them all.
import { pageName, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import { numOf } from "@agentic-office/service/core/pdf/objects";
import { at } from "@agentic-office/service/core/pdf/read";
import type { PdfLook } from "./parts.ts";

type Note = PdfRead["model"]["notes"][number];

/** The flag of a note that prints, and those that keep it off the screen too. */
const [PRINT, HIDDEN, NO_VIEW] = [4, 2, 32];
/** The kinds that mark the page itself; a note's sign beside it is left out of a print by many. */
const NAMES: Readonly<Partial<Record<Note["kind"], string>>> = { highlight: "highlight", underline: "underline", squiggly: "underline", strikeout: "strikeout", free_text: "text box", ink: "drawn line", shape: "shape", stamp: "stamp" };

const unprintedIn = ({ doc, model }: PdfRead): Note[] =>
  model.notes.filter((n) => {
    if (NAMES[n.kind] === undefined || n.hidden) return false;
    const flags = numOf(at(doc, { t: "ref", v: n.ref }, "F")) ?? 0;
    return (flags & (PRINT | HIDDEN | NO_VIEW)) === 0;
  });

export function unprinted({ was, now }: PdfLook): Finding[] {
  const left = unprintedIn(now);
  // A file whose own marks do not print was made for the screen.
  if (left.length === 0 || (was !== null && unprintedIn(was).length > 0)) return [];
  const { model } = now;
  const pages = model.pages.filter((p) => left.some((n) => n.page === p.key)).map((p) => pageName(model, p));
  const names = [...new Set(left.map((n) => NAMES[n.kind] ?? "mark"))];
  const one = left.length === 1;
  const what = names.length === 1 ? `${names[0] ?? "mark"}${one ? "" : "s"}` : "marks";
  return [{
    key: `unprinted marks ${left.length}`,
    at: pages.length === 1 ? (pages[0] ?? "the file") : "the file",
    seen: `${one ? `the new ${what} shows` : `${left.length} new ${what}${pages.length === 1 ? "" : ` (${some(pages)})`} show`} on the screen and ${one ? "is" : "are"} left out when the page${pages.length === 1 ? " is" : "s are"} printed, as ${one ? "its" : "their"} flags do not say to print ${one ? "it" : "them"}`,
    fix: `Set /F to 4 on ${one ? "it" : "each"} (pypdf: annotation[NameObject("/F")] = NumberObject(4)), unless ${one ? "it is" : "they are"} for the screen alone`,
    rank: 2,
  }];
}
