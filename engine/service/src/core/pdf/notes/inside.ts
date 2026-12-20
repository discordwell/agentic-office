// An answer inside a place a page prints for one, laid out as a person filling the form writes: a box's text at the
// size of the printed words that ask for it (places.ts), or smaller to fit, down to 6 pt, its first line level with
// those words where they share its row, else at the box's top; padded alike in boxes short and tall, so a column's
// answers start in line; on one line where it fits, else on as many as its height holds, broken at the last comma that
// fits, as an address is written, or at words; a short value in a box sized for a few characters in its middle; a row
// of character boxes one character to a box; a tick square a cross. A value that fits
// nowhere inside is refused with how much fits, so no answer is drawn over its place's edges. The answer is written
// into the page (core/pdf/answer); on a file that takes no change to its pages' content, and as a file an earlier ao
// wrote holds it, it is a typewriter note (/IT /FreeTextTypeWriter) with no border and no ground.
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
import { num } from "../fill/appearance.ts";
import type { DrawFont } from "../fill/fonts.ts";
import { wrap } from "../fill/layout.ts";
import type { PageModel, PagePlace, PdfModel } from "../read/index.ts";
import { placeNamed } from "./names.ts";
import { shown } from "./symbols.ts";
import { balanced, printedDa, printedFont, printedResources, turnedKeys, wide } from "./printed.ts";

/** The smallest size an answer is written at, and the step down to it. */
const LEAST = 6;
const STEP = 0.5;
const LEADING = 1.15;
/**
 * Between a box's text and its sides, as a share of the box's smaller side, as a person writing in it leaves: about 3
 * pt in a table's row; never more than half the text's size, so a tall box's text starts where a short one's does. It
 * gives way, down to PAD_LEAST, before the text is set smaller or refused.
 */
const PAD_SHARE = 1 / 4;
const PAD_SIZE = 1 / 2;
const PAD_LEAST = 3;
/** A box whose inside holds at most this many figures at its value's size is sized for a few characters. */
const FEW = 16;
/** Helvetica's cap height and descender, in thousandths. */
const CAP = 718;
const DESCENT = 207;

export type InsideLayout =
  | {
      readonly kind: "text";
      readonly lines: readonly string[];
      readonly size: number;
      /** Left of the text and right of its widest line, at least. */
      readonly pad: number;
      /** A short value in a box sized for a few characters, set in its middle. */
      readonly centred: boolean;
      /** Its first baseline's distance below the box's top. */
      readonly top: number;
    }
  | { readonly kind: "chars"; readonly chars: readonly string[]; readonly size: number }
  | { readonly kind: "tick"; readonly size: number };

/** Why a value does not go inside its place: it fits there with at most `max` characters. */
export interface TooLong {
  readonly max: number;
  readonly got: number;
}

function sizesFrom(most: number): number[] {
  const out: number[] = [];
  for (let s = Math.max(LEAST, Math.round(most * 2) / 2); s >= LEAST; s -= STEP) out.push(s);
  return out;
}

/**
 * The first baseline of `n` lines at `size` below the box's top: on the baseline of the words that ask for it where
 * they share its row and the lines fit below it, else the box's top padded as its side is, or the middle of a box too
 * short for that.
 */
function firstLine(place: PagePlace, n: number, size: number, pad: number): number {
  const h = place.rect.bottom - place.rect.top;
  const cap = (size * CAP) / 1000;
  const down = (n - 1) * size * LEADING + (size * DESCENT) / 1000;
  const level = place.level === null ? null : place.level - place.rect.top;
  if (level !== null && level - cap >= 0.5 && level + down <= h - 0.5) return level;
  return Math.min(pad, (h - (n - 1) * size * LEADING - cap) / 2) + cap;
}

/** Each line the most words that fit `room`, but broken after the last of them that ends in a comma, if one does. */
function byCommas(font: DrawFont, text: string, size: number, room: number): string[] {
  const words = text.split(" ").filter((w) => w !== "");
  const out: string[] = [];
  while (words.length > 0) {
    let n = 1;
    while (n < words.length && wide(font, words.slice(0, n + 1).join(" "), size) <= room) n++;
    const comma = n < words.length ? words.slice(0, n).findLastIndex((w) => w.endsWith(",")) : -1;
    out.push(words.splice(0, comma < 0 ? n : comma + 1).join(" "));
  }
  return out;
}

/**
 * The text's lines as a hand writes them: one where it fits the box's width, however tall the box; else broken at the
 * last ", " that fits, as an address is written, where that takes no more lines than breaking at spaces; else about
 * even lines.
 */
function linesOf(font: DrawFont, text: string, size: number, room: number): string[] {
  const even = balanced(font, text, size, room);
  const parted = even.length < 2 ? even : byCommas(font, text, size, room);
  const atComma = parted.slice(0, -1).some((l) => l.endsWith(","));
  return atComma && parted.length <= even.length ? parted : even;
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
    const most = Math.min(size * PAD_SIZE, Math.min(w, h) * PAD_SHARE);
    let [lo, hi] = [Math.min(most, PAD_LEAST), most];
    if (!fits(size, lo)) continue;
    if (fits(size, hi)) lo = hi;
    while (hi - lo > 0.25) {
      const mid = (lo + hi) / 2;
      if (fits(size, mid)) lo = mid;
      else hi = mid;
    }
    const lines = linesOf(font, text, size, w - 2 * lo);
    const centred = lines.length === 1 && w - 2 * lo <= FEW * wide(font, "0", size);
    const top = firstLine(place, lines.length, size, lo);
    return { kind: "text", lines, size, pad: lo, centred, top };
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
export function placeAnchored(
  model: PdfModel,
  anchor: AnchorId,
): Extract<NotePlace, { readonly page: PageKey }> | null {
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

/** An answer's text, or a printed note's, that does not fit inside the place it is written in, with how much fits. */
export function overflowOf(doc: ObjectDoc, model: PdfModel, op: PdfOp): RefusalReason | null {
  const at =
    op.op === "note" && op.printed && "page" in op.on && op.on.place !== undefined
      ? { page: op.on.page, place: op.on.place, text: op.text }
      : op.op === "edit_note"
        ? { ...placeOfNote(model, op.note), text: op.text }
        : op.op === "answer" && op.text !== null
          ? { page: op.page, place: op.place, text: op.text }
          : null;
  const page = at?.page === undefined ? undefined : model.pages.find((x) => x.key === at.page);
  const p = at?.place === undefined ? undefined : page?.places[at.place];
  if (at === null || p === undefined) return null;
  const laid = insideLayout(doc, p, at.text);
  return "max" in laid
    ? { code: "value_too_long", field: p.anchor, label: p.label, max: laid.max, got: laid.got }
    : null;
}

/** A note's appearance inside its place, and the keys that draw it with no border, as typed onto the page. */
export function insideLook(
  doc: ObjectDoc,
  page: PageModel,
  place: PagePlace,
  laid: InsideLayout,
): { readonly ap: PdfValue; readonly frame: [string, PdfValue][] } {
  const r = place.rect;
  const ap = pdfStream(
    [
      ["Type", pdfName("XObject")],
      ["Subtype", pdfName("Form")],
      ["BBox", pdfArray([0, 0, r.x1 - r.x0, r.bottom - r.top].map(pdfNum))],
      ...turnedKeys(page),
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
    { ref: "new", value: insideLook(doc, e.page, place, laid).ap, why: "note" },
    { ref: e.ref, value: withKey(ap, "DA", da), why: "edit_note" },
  ];
}

/** A run of an answer's text: where its baseline starts, in its place's own space from its bottom left. */
export interface InsideRun {
  readonly text: string;
  readonly x: number;
  readonly y: number;
}

/**
 * Where each run of an answer's text starts inside its place: one character in the middle of each of a row's boxes, or
 * each line padded or centred, from the first baseline its layout sets. A tick is a run of its own: a cross in the
 * middle of its square, at the size whose capital fills three fifths of it.
 */
export function insideRuns(font: DrawFont, place: PagePlace, laid: InsideLayout): InsideRun[] {
  const r = place.rect;
  const [w, h] = [r.x1 - r.x0, r.bottom - r.top];
  const cap = (laid.size * CAP) / 1000;
  if (laid.kind === "tick") {
    const size = tickSize(place);
    const c = (size * CAP) / 1000;
    return [{ text: "X", x: (w - wide(font, "X", size)) / 2, y: (h - c) / 2 }];
  }
  if (laid.kind === "chars")
    return laid.chars.map((c, k) => {
      const cell = place.cells[k] ?? r;
      const mid = (cell.x0 + cell.x1) / 2 - r.x0;
      const y = h - (cell.top - r.top) - (cell.bottom - cell.top + cap) / 2;
      return { text: c, x: mid - wide(font, c, laid.size) / 2, y };
    });
  const pitch = laid.size * LEADING;
  const x = (l: string): number => (laid.centred ? (w - wide(font, l, laid.size)) / 2 : laid.pad);
  return laid.lines.map((l, k) => ({ text: l, x: x(l), y: h - laid.top - k * pitch }));
}

/** The size of a tick's cross typed into its square: its capital three fifths of the square's smaller side. */
export const tickSize = (place: PagePlace): number => {
  const r = place.rect;
  return Math.round(((0.6 * Math.min(r.x1 - r.x0, r.bottom - r.top) * 1000) / CAP) * 10) / 10;
};

/** The drawing of a note inside its place, in the place's own space from its bottom left: a tick drawn as two strokes. */
function insideContent(doc: ObjectDoc, place: PagePlace, laid: InsideLayout): string {
  const r = place.rect;
  const [w, h] = [r.x1 - r.x0, r.bottom - r.top];
  if (laid.kind === "tick") {
    const i = Math.min(w, h) * 0.22;
    const lw = Math.max(0.8, Math.min(w, h) * 0.1);
    return `q 0 G ${num(lw)} w 1 J ${num(i)} ${num(i)} m ${num(w - i)} ${num(h - i)} l ${num(i)} ${num(h - i)} m ${num(w - i)} ${num(i)} l S Q`;
  }
  const font = printedFont(doc);
  const runs = insideRuns(font, place, laid).map(
    (u) => `1 0 0 1 ${num(u.x)} ${num(u.y)} Tm ${shown(font.encode(u.text).codes, laid.size)}`,
  );
  return ["BT", printedDa(laid.size), ...runs, "ET"].join("\n");
}
