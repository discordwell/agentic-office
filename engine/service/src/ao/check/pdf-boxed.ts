// Words of a page that a filled note lies over: a text box or a shape set on the page as an annotation, with a ground
// of its own, hides what is printed there, and anyone can still copy it out.
import type { NoteModel } from "@agentic-office/contracts";
import { arrayOf, dictOf, nameOf, numOf, pdfRef } from "../../core/pdf/objects/index.ts";
import { resolve, type PageModel, type TextLine } from "../../core/pdf/read/index.ts";
import { pageName, type PdfRead } from "./pdf-things.ts";
import { cut, some, type Finding } from "./things.ts";

/** Whether a note paints its own ground: a text box by /C, a shape by /IC, either through no /CA and no blend. */
function paints({ doc }: PdfRead, n: NoteModel): boolean {
  if (n.hidden || (n.kind !== "free_text" && n.kind !== "shape")) return false;
  const d = dictOf(resolve(doc, pdfRef(n.ref)));
  const ground = arrayOf(resolve(doc, d?.get(n.kind === "free_text" ? "C" : "IC"))) ?? [];
  if (nameOf(resolve(doc, d?.get("Subtype"))) === "Line") return false;
  return ground.length > 0 && (numOf(resolve(doc, d?.get("CA"))) ?? 1) === 1 && !d?.has("BM");
}

/** The words of a line whose letters' middles lie in the note. */
function under(l: TextLine, { rect }: NoteModel): string {
  const middle = (l.rect.top + l.rect.bottom) / 2;
  if (l.dir !== 0 || l.aslant === true || l.invisible || middle < rect.top || middle > rect.bottom) return "";
  return l.spans
    .map((s) =>
      [...s.text].filter((_, i) => {
        const x = ((s.xs[2 * i] ?? 0) + (s.xs[2 * i + 1] ?? 0)) / 2;
        return x > rect.x0 && x < rect.x1;
      }).join(""),
    )
    .join("")
    .trim();
}

const keyOf = (n: NoteModel): string => `${n.kind} ${Math.round(n.rect.x0)} ${Math.round(n.rect.top)} ${Math.round(n.rect.x1)} ${Math.round(n.rect.bottom)}`;

/** The words on each page that a note not there before hides. */
export function boxedFindings(was: PdfRead | null, now: PdfRead): Finding[] {
  const had = new Set((was?.model.notes ?? []).map(keyOf));
  const boxes = now.model.notes.filter((n) => !had.has(keyOf(n)) && paints(now, n));
  return now.model.pages.flatMap((p: PageModel): Finding[] => {
    const on = boxes.filter((n) => n.page === p.key);
    const words = p.lines.flatMap((l) => on.map((n) => under(l, n))).filter((t) => t.length > 1);
    if (words.length === 0) return [];
    const at = pageName(now.model, p);
    const [lies, them] = words.length === 1 ? ["lies", "it"] : ["lie", "them"];
    return [{ key: `under a note ${at}`, at, seen: `${some(words.map((t) => `"${cut(t, 32)}"`))} ${lies} under a filled box set on the page as a note: anyone can move it, or copy ${them} out`, fix: "Take the words themselves out of the page, and write the new ones in their place", rank: 1 }];
  });
}
