// Words of a page that a filled note or field lies over: a text box or a shape set on the page as an annotation, or a
// field put into it, with a ground of its own, hides what is printed there, and anyone can still copy it out.
import type { FieldModel, NoteModel } from "@agentic-office/contracts";
import { arrayOf, dictOf, numOf, pdfRef } from "../../core/pdf/objects/index.ts";
import { resolve, type PageModel } from "../../core/pdf/read/index.ts";
import { drawsGround, hasLook } from "./pdf-looks.ts";
import { fieldName, pageName, under, type PdfRead } from "./pdf-things.ts";
import { cut, some, type Finding } from "./things.ts";

/**
 * Whether a note paints its own ground through no /CA and no blend: a text box as its look draws it, by /C where it has
 * none, a shape by /IC or its look. A line (/L) fills its ends alone.
 */
export function paintsGround({ doc }: PdfRead, n: NoteModel): boolean {
  if (n.hidden || (n.kind !== "free_text" && n.kind !== "shape")) return false;
  const d = dictOf(resolve(doc, pdfRef(n.ref)));
  const ground = arrayOf(resolve(doc, d?.get(n.kind === "free_text" ? "C" : "IC"))) ?? [];
  if ((numOf(resolve(doc, d?.get("CA"))) ?? 1) !== 1 || d?.has("BM") === true || d?.has("L") === true) return false;
  if (n.kind === "free_text" && hasLook(doc, n.ref)) return drawsGround(doc, n.ref);
  return ground.length > 0 || drawsGround(doc, n.ref);
}

const keyOf = (n: NoteModel): string => `${n.kind} ${Math.round(n.rect.x0)} ${Math.round(n.rect.top)} ${Math.round(n.rect.x1)} ${Math.round(n.rect.bottom)}`;

/**
 * The words on each page that a note not there before hides. Where most of the new boxes stand clear of all words, the
 * others are notes laid badly and no corrections of what is under them.
 */
export function boxedFindings(was: PdfRead | null, now: PdfRead): Finding[] {
  const had = new Set((was?.model.notes ?? []).map(keyOf));
  const boxes = now.model.notes.filter((n) => !had.has(keyOf(n)) && paintsGround(now, n));
  const hides = (p: PageModel, n: NoteModel): string[] => (n.page === p.key ? p.lines.map((l) => under(l, n.rect, true)).filter((t) => t.length > 1) : []);
  const clear = boxes.filter((n) => now.model.pages.every((p) => hides(p, n).length === 0)).length;
  const notes = clear > boxes.length - clear;
  return now.model.pages.flatMap((p: PageModel): Finding[] => {
    const words = boxes.flatMap((n) => hides(p, n));
    if (words.length === 0) return [];
    const at = pageName(now.model, p);
    const [lies, them] = words.length === 1 ? ["lies", "it"] : ["lie", "them"];
    const seen = `${some(words.map((t) => `"${cut(t, 32)}"`))} ${lies} under a filled box set on the page as a note`;
    if (notes) return [{ key: `under a note ${at}`, at, seen: `${seen}, which hides ${them}`, fix: `Move the box clear of ${them}, as the other new ones are`, rank: 1 }];
    return [{ key: `under a note ${at}`, at, seen: `${seen}: anyone can move it, or copy ${them} out`, fix: "Take the words themselves out of the page, and write the new ones in their place", rank: 1 }];
  });
}

/** The words on each page that a field put into it hides: a text field or a list with a ground of its own. */
export function fieldsOver(was: PdfRead | null, now: PdfRead): Finding[] {
  // A form's own fields may stand on words they are meant to take the place of, a "write here"; those put in may not.
  if (was === null) return [];
  const had = new Set((was.model.form?.fields ?? []).map((f) => f.fullName));
  const fields = (now.model.form?.fields ?? []).filter((f) => !had.has(f.fullName) && (f.kind === "text" || f.kind === "combo" || f.kind === "list"));
  return now.model.pages.flatMap((p): Finding[] => {
    const words = fields.flatMap((f: FieldModel) =>
      f.widgets
        .filter((w) => w.page === p.key && w.visible === "yes" && drawsGround(now.doc, w.ref))
        .flatMap((w) => p.lines.map((l) => ({ f, t: under(l, w.rect, true) })).filter(({ t }) => t.length > 1)),
    );
    const [first] = words;
    if (first === undefined) return [];
    const at = pageName(now.model, p);
    const fs = [...new Set(words.map(({ f }) => `"${cut(fieldName(f), 32)}"`))];
    return [{ key: `under a field ${at}`, at, seen: `${some(words.map(({ t }) => `"${cut(t, 32)}"`))} ${words.length === 1 ? "lies" : "lie"} under the new field${fs.length === 1 ? "" : "s"} ${some(fs)}, whose own ground hides ${words.length === 1 ? "it" : "them"}`, fix: "Set the field beside the words, or give it no ground", rank: 1 }];
  });
}
