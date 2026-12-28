// Words of a page that a filled note or field lies over: a text box or a shape set on the page as an annotation, or a
// field put into it, with a ground of its own, hides what is printed there, and anyone can still copy it out.
import type { FieldModel, NoteModel } from "@agentic-office/contracts";
import { contrast } from "../../core/checks/sheet-look.ts";
import { arrayOf, dictOf, numOf, pdfRef } from "../../core/pdf/objects/index.ts";
import { resolve, type PageModel, type TextLine } from "../../core/pdf/read/index.ts";
import { under } from "../../core/pdf/read/links.ts";
import { drawsGround, hasLook } from "./pdf-looks.ts";
import { fieldBefore, fieldName, pageName, type PdfRead } from "./pdf-things.ts";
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

/** Whether a text says anything: a row of dots or a printed line, set for an answer to stand on, does not. */
const isWords = (t: string): boolean => (t.match(/[\p{L}\p{N}]/gu) ?? []).length > 1;

const keyOf = (n: NoteModel): string => `${n.kind} ${Math.round(n.rect.x0)} ${Math.round(n.rect.top)} ${Math.round(n.rect.x1)} ${Math.round(n.rect.bottom)}`;

/** The share of a line's height from which one that a box runs into looks cut: into the heads of its letters, or up from their feet, past the tails of a few. */
const CUT = { heads: 0.2, feet: 0.35 };
/** The words of a line that the edge of a box runs through, its middle clear of it. */
function cutBy(l: TextLine, rect: NoteModel["rect"]): string {
  const { top, bottom } = l.rect;
  const middle = (top + bottom) / 2;
  const share = middle > rect.bottom ? (rect.bottom - top) / CUT.heads : middle < rect.top ? (bottom - rect.top) / CUT.feet : 0;
  return share < bottom - top ? "" : under(l, { ...rect, top, bottom }, true);
}
/** The lines that a box not there before covers in part, as its height was reckoned with room to spare. */
const cutThrough = (now: PdfRead, boxes: readonly NoteModel[]): Finding[] =>
  now.model.pages.flatMap((p) =>
    boxes.filter((n) => n.page === p.key).flatMap((n): Finding[] => {
      const words = p.lines.map((l) => cutBy(l, n.rect)).filter(isWords);
      if (words.length === 0) return [];
      const [at, box] = [pageName(now.model, p), (n.text ?? "").trim() === "" ? "a filled box set on the page as a note" : `the ground of the box "${cut(n.text ?? "", 32)}", set on the page as a note,`];
      return [{ key: `cut by a note ${at} ${words.join("|")}`, at, seen: `${box} covers ${some(words.map((t) => `"${cut(t, 32)}"`))} in part`, fix: `Make the box smaller, or move it clear of ${words.length === 1 ? "that line" : "these lines"}`, rank: 1 }];
    }),
  );

const linesUnder = (p: PageModel, n: NoteModel): TextLine[] => (n.page === p.key ? p.lines.filter((l) => isWords(under(l, n.rect, true))) : []);
const hides = (p: PageModel, n: NoteModel): string[] => linesUnder(p, n).map((l) => under(l, n.rect, true));
/** Whether a box is a note that runs over a line, not a correction of it: from the first line it hides to the last is under a quarter of its height. */
function runsOver(p: PageModel, n: NoteModel): boolean {
  const rects = linesUnder(p, n).map((l) => l.rect);
  return Math.max(...rects.map((r) => r.bottom)) - Math.min(...rects.map((r) => r.top)) < (n.rect.bottom - n.rect.top) / 4;
}
const hiddenBy = ({ model }: PdfRead, n: NoteModel): string => model.pages.flatMap((p) => hides(p, n)).join("|");

/** The filled notes not there before: neither at the same place, nor over the same words of a page that was cropped or turned. */
function newBoxes(was: PdfRead | null, now: PdfRead): NoteModel[] {
  const placed = (r: PdfRead | null): Set<string> => new Set((r?.model.notes ?? []).map(keyOf));
  const [had, has] = [placed(was), placed(now)];
  const boxes = now.model.notes.filter((n) => !had.has(keyOf(n)) && paintsGround(now, n));
  if (was === null || boxes.length === 0) return boxes;
  const went = was.model.notes.filter((n) => !has.has(keyOf(n)) && paintsGround(was, n)).map((n) => hiddenBy(was, n));
  return boxes.filter((n) => {
    const words = hiddenBy(now, n);
    const at = words === "" ? -1 : went.indexOf(words);
    if (at >= 0) went.splice(at, 1);
    return at < 0;
  });
}

/**
 * The words on each page that a note not there before hides. Where most of the new boxes stand clear of all words, the
 * others are notes laid badly and no corrections of what is under them; so may be a box that lies mostly on empty paper.
 */
export function boxedFindings(was: PdfRead | null, now: PdfRead): Finding[] {
  const boxes = newBoxes(was, now);
  const clear = boxes.filter((n) => now.model.pages.every((p) => hides(p, n).length === 0)).length;
  const notes = clear > boxes.length - clear;
  const lying = now.model.pages.flatMap((p: PageModel): Finding[] => {
    const over = boxes.filter((n) => hides(p, n).length > 0);
    const words = over.flatMap((n) => hides(p, n));
    if (words.length === 0) return [];
    const at = pageName(now.model, p);
    const [lies, them] = words.length === 1 ? ["lies", "it"] : ["lie", "them"];
    const seen = `${some(words.map((t) => `"${cut(t, 32)}"`))} ${lies} under a filled box set on the page as a note`;
    if (notes) return [{ key: `under a note ${at}`, at, seen: `${seen}, which hides ${them}`, fix: `Move the box clear of ${them}, as the other new ones are`, rank: 1 }];
    if (over.every((n) => runsOver(p, n))) return [{ key: `under a note ${at}`, at, seen: `${seen}, which hides ${them}`, fix: `Move the box clear of ${them}; or, if ${words.length === 1 ? "it is" : "they are"} to go, take the words themselves out of the page`, rank: 1 }];
    return [{ key: `under a note ${at}`, at, seen: `${seen}: anyone can move it, or copy ${them} out`, fix: "Take the words themselves out of the page, and write the new ones in their place", rank: 1 }];
  });
  return [...lying, ...cutThrough(now, boxes)];
}

const WHITE = "ffffff";
/** The contrast to 1 with paper under which printed words are paler than what a page has to say; white ones stand on a band. */
const PALE = 4.5;
/** Whether what a line has in a field's box is set pale, as "DD / MM / YYYY" is: a hint, which an answer takes the place of. */
const isHint = (l: TextLine, rect: NoteModel["rect"]): boolean =>
  l.spans.map((s) => ({ ...s.rect, ink: s.color.slice(1) })).every(({ x0, x1, ink }) => x1 <= rect.x0 || x0 >= rect.x1 || (ink !== WHITE && contrast(ink, WHITE) < PALE));

/** The words on each page that a field put into it hides: a text field or a list with a ground of its own. */
export function fieldsOver(was: PdfRead | null, now: PdfRead): Finding[] {
  // A form's own fields may stand on words they are meant to take the place of, a "write here"; those put in may not.
  if (was === null) return [];
  const before = fieldBefore(was, now);
  const fields = (now.model.form?.fields ?? []).filter((f) => before(f) === undefined && (f.kind === "text" || f.kind === "combo" || f.kind === "list"));
  return now.model.pages.flatMap((p): Finding[] => {
    const words = fields.flatMap((f: FieldModel) =>
      f.widgets
        .filter((w) => w.page === p.key && w.visible === "yes" && drawsGround(now.doc, w.ref))
        .flatMap((w) => p.lines.filter((l) => !isHint(l, w.rect)).map((l) => ({ f, t: under(l, w.rect, true) })).filter(({ t }) => isWords(t))),
    );
    const [first] = words;
    if (first === undefined) return [];
    const at = pageName(now.model, p);
    const fs = [...new Set(words.map(({ f }) => `"${cut(fieldName(f), 32)}"`))];
    return [{ key: `under a field ${at}`, at, seen: `${some(words.map(({ t }) => `"${cut(t, 32)}"`))} ${words.length === 1 ? "lies" : "lie"} under the new field${fs.length === 1 ? "" : "s"} ${some(fs)}, whose own ground hides ${words.length === 1 ? "it" : "them"}`, fix: "Set the field beside the words, or give it no ground", rank: 1 }];
  });
}
