// Notes as read: each page's markup annotations with author, text, date, display rectangle, the page text under
// their quads (or under a note's rectangle) through PDFium's character boxes, the note they reply to, and whether
// they are hidden. Widgets and links are not notes; popups belong to their parent.
import type { NoteKind, NoteModel } from "@agentic-office/contracts";
import type { NoteInk, ObjRef, PageKey, Rect } from "@agentic-office/types";
import { dictOf, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { inkOfColour, inkOfDa } from "../notes/inks.ts";
import { isGenerated, type EngineChar } from "./lines.ts";
import type { PdfAnchors } from "./model.ts";
import { boxOf, toDisplay, uprightDisplay, type PageNode } from "./pages.ts";
import { arrayAt, at, nameAt, numAt, numbers, pdfDate, textAt } from "./values.ts";

const KINDS: Readonly<Record<string, NoteKind>> = {
  Text: "note",
  FreeText: "free_text",
  Highlight: "highlight",
  Underline: "underline",
  StrikeOut: "strikeout",
  Squiggly: "squiggly",
  Ink: "ink",
  Square: "shape",
  Circle: "shape",
  Line: "shape",
  Polygon: "shape",
  PolyLine: "shape",
  Stamp: "stamp",
  FileAttachment: "file",
  Redact: "redact",
  Caret: "other",
  Sound: "other",
  Projection: "other",
};
/** The /NM every note these tools write starts with (notes/write.ts): a note of ours, in any session. */
export const OURS = "ao-";
/** Annotation flags Hidden (bit 2) and NoView (bit 6), ISO 32000-2 12.5.3. */
export const HIDDEN_FLAGS: number = 2 | 32;
/** Annotation flag NoRotate (bit 5). */
const NO_ROTATE = 16;

export interface AnnotRef {
  readonly ref: ObjRef;
  readonly subtype: string;
  readonly page: number;
}

/** Every annotation of every page that is an indirect object, with its subtype. */
export function annotsOf(doc: ObjectDoc, pages: readonly PageNode[]): AnnotRef[] {
  return pages.flatMap((p, page) =>
    arrayAt(doc, { t: "dict", v: p.dict }, "Annots").flatMap((a) => {
      const ref = refOf(a);
      const subtype = nameAt(doc, a, "Subtype");
      return ref === null || subtype === null ? [] : [{ ref, subtype, page }];
    }),
  );
}

/**
 * The ink a note of ours is drawn in, from its colour: a mark's or a sticky note's /C, a printed note's /DA; null for
 * its kind's own colour, a printed note in none of the inks (one typed into a form's place is black), a reply, and
 * any other kind.
 */
function inkOf(doc: ObjectDoc, a: PdfValue, subtype: string): NoteInk | null {
  const kind =
    subtype === "Highlight"
      ? "highlight"
      : subtype === "Underline"
        ? "underline"
        : subtype === "Text" && at(doc, a, "IRT") === null
          ? "icon"
          : null;
  if (kind !== null) return inkOfColour(kind, numbers(doc, at(doc, a, "C")) ?? []);
  if (subtype !== "FreeText") return null;
  return inkOfDa(textAt(doc, a, "DA") ?? "");
}

/** The quads of a markup annotation, each as a display rectangle. */
function quadsOf(doc: ObjectDoc, a: PdfValue, page: PageNode): Rect[] {
  const q = numbers(doc, at(doc, a, "QuadPoints")) ?? [];
  const out: Rect[] = [];
  for (let i = 0; i + 7 < q.length; i += 8) {
    const xs = [q[i], q[i + 2], q[i + 4], q[i + 6]].map((n) => n ?? 0);
    const ys = [q[i + 1], q[i + 3], q[i + 5], q[i + 7]].map((n) => n ?? 0);
    out.push(toDisplay(page, [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)]));
  }
  return out;
}

/** A word longer than this is a run of script with no spaces, as Chinese is: it is cut to the characters under. */
const WORD = 24;

const LETTER = /[\p{L}\p{N}]/u;

/**
 * The words under the rectangles, in PDFium's order, one space between: a word more than half of whose letters and
 * figures have their centres inside, less the stops at its ends that are not ("C" of "C,"); the characters under of a
 * run longer than WORD.
 */
export function textUnder(chars: readonly EngineChar[], rects: readonly Rect[]): string {
  const words: { readonly ch: string; readonly hit: boolean }[][] = [];
  let word: { readonly ch: string; readonly hit: boolean }[] = [];
  for (const c of [...chars, null]) {
    if (c === null || c.ch.trim() === "" || isGenerated(c)) {
      if (word.length > 0) words.push(word);
      word = [];
      continue;
    }
    const x = (c.rect.x0 + c.rect.x1) / 2;
    const y = (c.rect.top + c.rect.bottom) / 2;
    word.push({ ch: c.ch, hit: rects.some((r) => x >= r.x0 && x <= r.x1 && y >= r.top && y <= r.bottom) });
  }
  const text = (w: readonly { readonly ch: string }[]): string => w.map((c) => c.ch).join("");
  return words
    .flatMap((w) => {
      if (w.length > WORD) return w.some((c) => c.hit) ? [text(w.filter((c) => c.hit))] : [];
      const letters = w.filter((c) => LETTER.test(c.ch));
      const of = letters.length === 0 ? w : letters;
      if (of.filter((c) => c.hit).length * 2 <= of.length) return [];
      const stop = (c: { readonly ch: string; readonly hit: boolean } | undefined): boolean =>
        c !== undefined && !c.hit && !LETTER.test(c.ch);
      let [a, b] = [0, w.length];
      while (a < b && stop(w[a])) a++;
      while (b > a && stop(w[b - 1])) b--;
      return [text(w.slice(a, b))];
    })
    .join(" ");
}

export interface NoteInput {
  readonly doc: ObjectDoc;
  readonly pages: readonly PageNode[];
  readonly chars: readonly (readonly EngineChar[])[];
  readonly anchors: PdfAnchors;
}

export function readNotes(input: NoteInput, annots: readonly AnnotRef[]): NoteModel[] {
  const { doc, pages, anchors } = input;
  const markup = annots.filter((a) => KINDS[a.subtype] !== undefined);
  const where = new Map<ObjRef, { key: PageKey; nm: string | null }>();
  for (const a of markup) {
    const page = pages[a.page];
    if (page !== undefined)
      where.set(a.ref, { key: page.key, nm: textAt(doc, { t: "ref", v: a.ref }, "NM") });
  }
  const anchorOf = (ref: ObjRef): NoteModel["anchor"] | null => {
    const w = where.get(ref);
    return w === undefined ? null : anchors.anchorOf({ kind: "note", page: w.key, ref, nm: w.nm });
  };
  return markup.flatMap((a): NoteModel[] => {
    const page = pages[a.page];
    const anchor = anchorOf(a.ref);
    if (page === undefined || anchor === null) return [];
    const v: PdfValue = { t: "ref", v: a.ref };
    const box = boxOf(doc, at(doc, v, "Rect")) ?? [0, 0, 0, 0];
    const flags = numAt(doc, v, "F") ?? 0;
    // A sticky note, or a note flagged NoRotate, is drawn upright whatever the page's turn: where it shows.
    const upright = a.subtype === "Text" || (flags & NO_ROTATE) !== 0;
    const rect = upright ? uprightDisplay(page, box) : toDisplay(page, box);
    const quads = quadsOf(doc, v, page);
    const under = quads.length > 0 ? quads : [rect];
    const quoted = textUnder(input.chars[a.page] ?? [], under);
    const irt = refOf(dictOf(doc.get(a.ref))?.get("IRT"));
    const m = textAt(doc, v, "M");
    const nm = textAt(doc, v, "NM");
    return [
      {
        anchor,
        ref: a.ref,
        page: page.key,
        kind: KINDS[a.subtype] ?? "other",
        author: textAt(doc, v, "T"),
        text: textAt(doc, v, "Contents"),
        modified: m === null ? null : pdfDate(m),
        rect,
        on: quoted === "" ? null : { quads: under, quoted },
        replyTo: irt === null ? null : anchorOf(irt),
        hidden: (flags & HIDDEN_FLAGS) !== 0,
        ours: nm?.startsWith(OURS) ?? false,
        nm,
        ink: nm?.startsWith(OURS) === true ? inkOf(doc, v, a.subtype) : null,
      },
    ];
  });
}
