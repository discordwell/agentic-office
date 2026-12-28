// Notes as read: each page's markup annotations with author, text, date, display rectangle, the page text under
// their quads (or under a note's rectangle) through PDFium's character boxes, a caret's point between words, the note
// they reply to or make one change with, and whether they are hidden. Widgets and links are not notes; popups belong
// to their parent.
import type { CaretPoint, NoteKind, NoteModel } from "@agentic-office/contracts";
import type { NoteInk, ObjRef, PageKey, Rect } from "@agentic-office/types";
import { dictOf, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { inkOfColour, inkOfDa } from "../notes/inks.ts";
import type { EngineChar } from "./lines.ts";
import type { PdfAnchors, PdfPieceName } from "./model.ts";
import { boxOf, toDisplay, uprightDisplay, type PageNode } from "./pages.ts";
import { signedAs } from "./signed.ts";
import { arrayAt, at, nameAt, numAt, numbers, pdfDate, textAt } from "./values.ts";
import { isGenerated } from "./spaces.ts";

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
  Caret: "caret",
  Sound: "other",
  Projection: "other",
  Movie: "other",
  Screen: "other",
  RichMedia: "other",
  "3D": "other",
  Watermark: "other",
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
export function quadsOf(doc: ObjectDoc, a: PdfValue, page: PageNode): Rect[] {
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

/** The words a caret's point quotes on each side of it. */
const AROUND = 3;

/**
 * A caret's point (ISO 32000-1 12.5.6.11): the middle across of its box, on the line of the character its box meets
 * nearest its middle; the last AROUND words of that line before the point and the first AROUND after it, a word
 * the point falls in split there. Null when its box meets no character.
 */
export function caretPoint(chars: readonly EngineChar[], box: EngineChar["rect"]): CaretPoint | null {
  const mid = (c: EngineChar): number => (c.rect.top + c.rect.bottom) / 2;
  const middle = (box.top + box.bottom) / 2;
  const shown = chars.filter((c) => c.ch.trim() !== "" && !isGenerated(c));
  const near = shown
    .filter((c) => c.rect.top < box.bottom && c.rect.bottom > box.top)
    .sort((a, b) => Math.abs(mid(a) - middle) - Math.abs(mid(b) - middle))[0];
  if (near === undefined) return null;
  const x = (box.x0 + box.x1) / 2;
  const before: string[] = [];
  const after: string[] = [];
  let word: EngineChar[] = [];
  for (const c of [...chars, null]) {
    if (c !== null && c.ch.trim() !== "" && !isGenerated(c)) {
      if (mid(c) >= near.rect.top && mid(c) <= near.rect.bottom) word.push(c);
      continue;
    }
    const left = word.filter((w) => (w.rect.x0 + w.rect.x1) / 2 < x);
    const right = word.filter((w) => (w.rect.x0 + w.rect.x1) / 2 >= x);
    if (left.length > 0) before.push(left.map((w) => w.ch).join(""));
    if (right.length > 0) after.push(right.map((w) => w.ch).join(""));
    word = [];
  }
  return { before: before.slice(-AROUND).join(" "), after: after.slice(0, AROUND).join(" ") };
}

/** A caret's box: its rectangle less the /RD differences at its left, top, right and bottom, in user space. */
function caretBox(
  doc: ObjectDoc,
  v: PdfValue,
  [x0 = 0, y0 = 0, x1 = 0, y1 = 0]: readonly number[],
): [number, number, number, number] {
  const [l = 0, t = 0, r = 0, b = 0] = numbers(doc, at(doc, v, "RD")) ?? [];
  return [x0 + l, y0 + b, x1 - r, y1 - t];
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
  const where = new Map<ObjRef, { key: PageKey; nm: string | null; name: PdfPieceName }>();
  for (const a of markup) {
    const page = pages[a.page];
    if (page === undefined) continue;
    const nm = textAt(doc, { t: "ref", v: a.ref }, "NM");
    const words = nm ?? textAt(doc, { t: "ref", v: a.ref }, "Contents") ?? "";
    where.set(a.ref, { key: page.key, nm, name: { words, before: `page ${a.page + 1}` } });
  }
  const anchorOf = (ref: ObjRef): NoteModel["anchor"] | null => {
    const w = where.get(ref);
    return w === undefined
      ? null
      : anchors.anchorOf({ kind: "note", page: w.key, ref, nm: w.nm }, w.name);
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
    const by = signedAs(textAt(doc, v, "T") ?? "");
    const nm = textAt(doc, v, "NM");
    return [
      {
        anchor,
        ref: a.ref,
        page: page.key,
        kind: KINDS[a.subtype] ?? "other",
        author: by.name === "" ? null : by.name,
        text: textAt(doc, v, "Contents"),
        modified: (m === null ? null : pdfDate(m)) ?? by.day,
        rect,
        on: quoted === "" ? null : { quads: under, quoted },
        replyTo: irt === null ? null : anchorOf(irt),
        group: irt !== null && nameAt(doc, v, "RT") === "Group",
        point:
          a.subtype === "Caret"
            ? caretPoint(input.chars[a.page] ?? [], toDisplay(page, caretBox(doc, v, box)))
            : null,
        hidden: (flags & HIDDEN_FLAGS) !== 0,
        ...(a.subtype === "FreeText" && numbers(doc, at(doc, v, "CL")) !== null ? { callout: true as const } : {}),
        ours: nm?.startsWith(OURS) ?? false,
        nm,
        ink: nm?.startsWith(OURS) === true ? inkOf(doc, v, a.subtype) : null,
      },
    ];
  });
}
