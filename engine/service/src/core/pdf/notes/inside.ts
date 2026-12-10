// A printed note written inside a place a page prints for an answer, as a typewriter note (/IT /FreeTextTypeWriter)
// with no border and no ground, laid out as a person filling the form writes: a box's text padded by a share of its
// smaller side, at the size of the printed words beside it, or smaller to fit, down to 6 pt, on as many lines as its
// height holds, wrapped at words into lines of about even length; a short value in a box sized for a few characters
// in its middle; a row of character boxes one character to a box; a tick square a cross. A value that fits nowhere
// inside is refused with how much fits, so no answer is drawn over its place's edges. An answer to a form with no
// fields goes in its place, not in a bordered note beside its label.
import type { NoteModel, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, NotePlace, ObjRef, PageKey, PdfOp } from "@agentic-office/types";
import {
  newRef,
  pdfArray,
  pdfDict,
  pdfName,
  pdfNum,
  pdfRef,
  pdfStr,
  pdfStream,
  withKey,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { num, stringOf } from "../fill/appearance.ts";
import { textWidth, type DrawFont } from "../fill/fonts.ts";
import { wrap } from "../fill/layout.ts";
import type { PageModel, PagePlace, PdfModel } from "../read/index.ts";
import { placeNamed } from "./names.ts";
import { printedDa, printedFont, printedResources } from "./printed.ts";

/** The smallest size an answer is written at, and the step down to it. */
const LEAST = 6;
const STEP = 0.5;
const LEADING = 1.15;
/**
 * Between a box's text and its sides, as a share of the box's smaller side, as a person writing in it leaves: about 3
 * pt in a table's row, 6 pt in a box a line and a half high; never more than the text's size. It gives way, down to
 * PAD_LEAST, before the text is set smaller or refused.
 */
const PAD_SHARE = 1 / 4;
const PAD_LEAST = 3;
/** A box whose inside holds at most this many figures at its value's size is sized for a few characters. */
const FEW = 16;
/** Helvetica's cap height, in thousandths. */
const CAP = 718;

export type InsideLayout =
  | {
      readonly kind: "text";
      readonly lines: readonly string[];
      readonly size: number;
      /** Left of the text and right of its widest line, at least. */
      readonly pad: number;
      /** A short value in a box sized for a few characters, set in its middle. */
      readonly centred: boolean;
    }
  | { readonly kind: "chars"; readonly chars: readonly string[]; readonly size: number }
  | { readonly kind: "tick"; readonly size: number };

/** Why a value does not go inside its place: it fits there with at most `max` characters. */
export interface TooLong {
  readonly max: number;
  readonly got: number;
}

const wide = (font: DrawFont, s: string, size: number): number =>
  textWidth(font, font.encode(s).codes, size);

function sizesFrom(most: number): number[] {
  const out: number[] = [];
  for (let s = Math.max(LEAST, Math.round(most * 2) / 2); s >= LEAST; s -= STEP) out.push(s);
  return out;
}

/**
 * The narrowest width that keeps the text on as many lines as `room` does, its lines so wrapped: a long value's lines
 * come out about even, with no last word alone under a full line.
 */
function balanced(font: DrawFont, text: string, size: number, room: number): string[] {
  const lines = wrap(font, text, size, room);
  if (lines.length < 2) return lines;
  let [lo, hi] = [0, room];
  while (hi - lo > 0.5) {
    const mid = (lo + hi) / 2;
    if (wrap(font, text, size, mid).length === lines.length) hi = mid;
    else lo = mid;
  }
  return wrap(font, text, size, hi);
}

/**
 * The text on the fewest lines the box holds, at the largest size whose words each fit its width less its padding,
 * the padding as wide as lets it fit; a value of one line in a box sized for a few characters, set in its middle.
 */
function textIn(font: DrawFont, place: PagePlace, text: string): InsideLayout | null {
  const [w, h] = [place.rect.x1 - place.rect.x0, place.rect.bottom - place.rect.top];
  const words = text.split(/\s+/u).filter((x) => x !== "");
  const fits = (size: number, pad: number): boolean => {
    const room = w - 2 * pad;
    if (words.some((x) => wide(font, x, size) > room)) return false;
    return wrap(font, text, size, room).length * size * LEADING <= h - 2;
  };
  for (const size of sizesFrom(Math.min(place.size, (h - 2) / LEADING))) {
    const most = Math.min(size, Math.min(w, h) * PAD_SHARE);
    let [lo, hi] = [Math.min(most, PAD_LEAST), most];
    if (!fits(size, lo)) continue;
    if (fits(size, hi)) lo = hi;
    while (hi - lo > 0.25) {
      const mid = (lo + hi) / 2;
      if (fits(size, mid)) lo = mid;
      else hi = mid;
    }
    const room = w - 2 * lo;
    const lines = balanced(font, text, size, room);
    const centred = lines.length === 1 && room <= FEW * wide(font, "0", size);
    return { kind: "text", lines, size, pad: lo, centred };
  }
  return null;
}

/** How many characters of `text`, from its start, fit inside the place. */
function fitting(font: DrawFont, place: PagePlace, text: string): number {
  const chars = Array.from(text);
  let [lo, hi] = [0, chars.length];
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2);
    if (textIn(font, place, chars.slice(0, mid).join("")) === null) hi = mid - 1;
    else lo = mid;
  }
  return lo;
}

/** How `text` is laid out inside its place, or how much of it fits there. */
export function insideLayout(
  doc: ObjectDoc,
  place: PagePlace,
  text: string,
): InsideLayout | TooLong {
  const font = printedFont(doc);
  if (place.kind === "square") return { kind: "tick", size: place.size };
  if (place.kind === "boxes") {
    const chars = Array.from(text.replace(/\s+/gu, ""));
    if (chars.length > place.cells.length) return { max: place.cells.length, got: chars.length };
    const cell = place.cells[0] ?? place.rect;
    const [w, h] = [cell.x1 - cell.x0, cell.bottom - cell.top];
    const widest = Math.max(...chars.map((c) => wide(font, c, 1)), 0.01);
    const size = Math.max(LEAST, Math.min(place.size, (h - 2) / LEADING, (w - 2) / widest));
    return { kind: "chars", chars, size: Math.floor(size * 2) / 2 };
  }
  const laid = textIn(font, place, text);
  return laid ?? { max: fitting(font, place, text), got: Array.from(text).length };
}

/** A place a page prints for an answer, by its anchor, as a note's place: a printed note goes inside it. */
export function placeAnchored(model: PdfModel, anchor: AnchorId): NotePlace | null {
  for (const page of model.pages) {
    const place = page.places.findIndex((p) => p.anchor === anchor);
    const at = page.places[place]?.rect;
    if (at !== undefined)
      return { page: page.key, x: at.x0, top: at.top, words: [], quoted: "", place };
  }
  return null;
}

/** The place a note of ours is written in, by its page and its order there; null for any other note. */
export function placeOfNote(
  model: PdfModel,
  anchor: AnchorId,
): { readonly page: PageKey; readonly place: number } | null {
  const n = model.notes.find((x) => x.anchor === anchor);
  const place = n?.ours === true ? placeNamed(n.nm) : null;
  return n === undefined || place === null ? null : { page: n.page, place };
}

/** A printed note's text that does not fit inside the place it is written in, with how much fits; else null. */
export function overflowOf(doc: ObjectDoc, model: PdfModel, op: PdfOp): RefusalReason | null {
  const at =
    op.op === "note" && op.printed && "page" in op.on && op.on.place !== undefined
      ? { page: op.on.page, place: op.on.place }
      : op.op === "edit_note"
        ? placeOfNote(model, op.note)
        : null;
  const p = at === null ? undefined : model.pages.find((x) => x.key === at.page)?.places[at.place];
  if (p === undefined || (op.op !== "note" && op.op !== "edit_note")) return null;
  const laid = insideLayout(doc, p, op.text);
  return "max" in laid
    ? { code: "value_too_long", field: p.anchor, label: p.label, max: laid.max, got: laid.got }
    : null;
}

/** A note's appearance inside its place, and the keys that draw it with no border, as typed onto the page. */
export function insideLook(
  doc: ObjectDoc,
  place: PagePlace,
  laid: InsideLayout,
): { readonly ap: PdfValue; readonly frame: [string, PdfValue][] } {
  const r = place.rect;
  const ap = pdfStream(
    [
      ["Type", pdfName("XObject")],
      ["Subtype", pdfName("Form")],
      ["BBox", pdfArray([0, 0, r.x1 - r.x0, r.bottom - r.top].map(pdfNum))],
      ...printedResources(),
    ],
    latin1Bytes(insideContent(doc, place, laid)),
  );
  return {
    ap,
    frame: [
      ["BS", pdfDict([["W", pdfNum(0)]])],
      ["IT", pdfName("FreeTextTypeWriter")],
    ],
  };
}

/**
 * A changed note of ours written in a place: its new drawing as the `k`th new object of the update, and its new
 * version naming it, with the size its text is set at; null for a note in no place.
 */
export function insideEdit(
  doc: ObjectDoc,
  e: {
    readonly page: PageModel;
    readonly note: NoteModel;
    readonly ref: ObjRef;
    readonly value: PdfValue;
    readonly text: string;
  },
  k: number,
): ObjectChange[] | null {
  const at = e.note.ours ? placeNamed(e.note.nm) : null;
  const place = at === null ? undefined : e.page.places[at];
  const laid = place === undefined ? null : insideLayout(doc, place, e.text);
  if (place === undefined || laid === null || "max" in laid) return null;
  const ap = withKey(e.value, "AP", pdfDict([["N", pdfRef(newRef(doc, k))]]));
  const da = pdfStr(latin1Bytes(printedDa(laid.size)));
  return [
    { ref: "new", value: insideLook(doc, place, laid).ap, why: "note" },
    { ref: e.ref, value: withKey(ap, "DA", da), why: "edit_note" },
  ];
}

/** The drawing of a note inside its place, in the place's own space from its bottom left. */
function insideContent(doc: ObjectDoc, place: PagePlace, laid: InsideLayout): string {
  const r = place.rect;
  const [w, h] = [r.x1 - r.x0, r.bottom - r.top];
  if (laid.kind === "tick") {
    const i = Math.min(w, h) * 0.22;
    const lw = Math.max(0.8, Math.min(w, h) * 0.1);
    return `q 0 G ${num(lw)} w 1 J ${num(i)} ${num(i)} m ${num(w - i)} ${num(h - i)} l ${num(i)} ${num(h - i)} m ${num(w - i)} ${num(i)} l S Q`;
  }
  const font = printedFont(doc);
  const run = (s: string, x: number, y: number): string =>
    `1 0 0 1 ${num(x)} ${num(y)} Tm ${stringOf(font, font.encode(s).codes)} Tj`;
  const cap = (laid.size * CAP) / 1000;
  if (laid.kind === "chars") {
    const runs = laid.chars.map((c, k) => {
      const cell = place.cells[k] ?? r;
      const mid = (cell.x0 + cell.x1) / 2 - r.x0;
      return run(
        c,
        mid - wide(font, c, laid.size) / 2,
        h - (cell.top - r.top) - (cell.bottom - cell.top + cap) / 2,
      );
    });
    return ["BT", printedDa(laid.size), ...runs, "ET"].join("\n");
  }
  const pitch = laid.size * LEADING;
  const block = (laid.lines.length - 1) * pitch + cap;
  const first = h - (h - block) / 2 - cap;
  const x = (l: string): number => (laid.centred ? (w - wide(font, l, laid.size)) / 2 : laid.pad);
  const runs = laid.lines.map((l, k) => run(l, x(l), first - k * pitch));
  return ["BT", printedDa(laid.size), ...runs, "ET"].join("\n");
}
