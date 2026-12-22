// The anchor grammar: five characters of lower-case Crockford base32 and one check character. Minting lives in
// @agentic-office/service, core/anchors.
import type { SlideKey } from "./deck.ts";
import type { AnchorId, DraftRev, OpId, StoryScope } from "./ids.ts";
import type { ObjRef, PageKey } from "./pdf.ts";
import type { SheetTarget } from "./sheet.ts";

/** No i, l, o, u. */
export const ANCHOR_ALPHABET = "0123456789abcdefghjkmnpqrstvwxyz";

export type AnchorParse =
  | { readonly ok: true; readonly anchor: AnchorId }
  | {
      readonly ok: false;
      readonly reason: "bad_length" | "bad_alphabet" | "bad_check_char";
      readonly text: string;
    };

// The check character makes a weighted sum over all six characters zero, with the arithmetic of GF(32).
// Integers mod 32 cannot do it: every weight must be odd to catch a single change, and two odd weights differ by an
// even number, so some neighbour swaps would pass. In GF(32) distinct nonzero weights catch both. Never change these.
const WEIGHTS = [5, 16, 8, 4, 2, 1] as const;

/** Multiplication in GF(32) modulo x^5 + x^2 + 1. */
function gfMul(a: number, b: number): number {
  let product = 0;
  let x = a;
  let y = b;
  while (y > 0) {
    if (y & 1) product ^= x;
    y >>= 1;
    x <<= 1;
    if (x & 0b100000) x ^= 0b100101;
  }
  return product;
}

function weightedSum(values: readonly number[]): number {
  return values.reduce((sum, v, i) => sum ^ gfMul(WEIGHTS[i] ?? 0, v), 0);
}

function strip(text: string): string {
  const t = text.trim();
  return t.startsWith("{") && t.endsWith("}") ? t.slice(1, -1) : t;
}

/** Accepts "k3f9am", "{k3f9am}" and " k3f9am ". */
export function checkAnchor(text: string): AnchorParse {
  const body = strip(text);
  if (body.length !== 6) return { ok: false, reason: "bad_length", text };
  const values = body.split("").map((c) => ANCHOR_ALPHABET.indexOf(c));
  if (values.some((v) => v < 0)) return { ok: false, reason: "bad_alphabet", text };
  if (weightedSum(values) !== 0) return { ok: false, reason: "bad_check_char", text };
  return { ok: true, anchor: body as AnchorId };
}

/** The anchor whose first five characters are `body`. Throws on a body that is not five alphabet characters. */
export function anchorWithCheck(body: string): AnchorId {
  const values = body.split("").map((c) => ANCHOR_ALPHABET.indexOf(c));
  if (values.length !== 5 || values.some((v) => v < 0))
    throw new Error(`anchor body ${JSON.stringify(body)} is not five alphabet characters`);
  // The check character has weight 1, so it equals the weighted sum of the other five.
  return `${body}${ANCHOR_ALPHABET[weightedSum(values)]}` as AnchorId;
}

/** Edit distance with neighbour swaps counted as one edit. */
function distance(a: string, b: string): number {
  const d: number[][] = Array.from({ length: a.length + 1 }, (_, i) =>
    Array.from({ length: b.length + 1 }, (_, j) => (i === 0 ? j : j === 0 ? i : 0)),
  );
  const at = (i: number, j: number): number => d[i]?.[j] ?? Number.POSITIVE_INFINITY;
  for (let i = 1; i <= a.length; i++) {
    for (let j = 1; j <= b.length; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      let best = Math.min(at(i - 1, j) + 1, at(i, j - 1) + 1, at(i - 1, j - 1) + cost);
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1])
        best = Math.min(best, at(i - 2, j - 2) + 1);
      const row = d[i];
      if (row !== undefined) row[j] = best;
    }
  }
  return at(a.length, b.length);
}

/** Issued anchors within two edits of `text`, nearest first, at most `max`. */
export function nearestIssued(
  text: string,
  issued: ReadonlySet<AnchorId>,
  max: number,
): readonly AnchorId[] {
  const given = strip(text);
  return [...issued]
    .map((anchor) => ({ anchor, d: distance(given, anchor) }))
    .filter((x) => x.d <= 2)
    .sort((x, y) => x.d - y.d || (x.anchor < y.anchor ? -1 : x.anchor > y.anchor ? 1 : 0))
    .slice(0, Math.max(0, max))
    .map((x) => x.anchor);
}

export type BlockKind =
  | "heading"
  | "paragraph"
  | "list_item"
  | "table"
  | "row"
  | "cell"
  | "opaque"
  | "section_mark";
/** Child indexes from the story root to the block. */
export type BlockPath = readonly number[];
/** What tells an entry's unit from every other of its version (core/anchors/named.ts), in a map that was stored. */
interface NamedEntry {
  readonly name?: string;
}
/** A Word block's entry. `format` tells it from a deck's in a map that holds both; absent: "docx". */
export interface AnchorEntry extends NamedEntry {
  readonly format?: "docx";
  readonly anchor: AnchorId;
  readonly scope: StoryScope;
  readonly path: BlockPath;
  readonly kind: BlockKind;
}
/** "paragraph" and "cell" are BlockKinds too, so only `format` tells a deck entry from a Word one. */
export type DeckNodeKind =
  | "slide"
  | "piece"
  | "member"
  | "bullet_group"
  | "paragraph"
  | "cell"
  | "notes";
export interface DeckAnchorEntry extends NamedEntry {
  readonly format: "pptx";
  readonly anchor: AnchorId;
  readonly kind: DeckNodeKind;
  readonly slide: SlideKey;
  /**
   * spTree child indexes, a group member one index deeper, then a paragraph index or a row and column. A notes
   * paragraph is [-1, paragraph] and the notes unit [-1]; a slide is [].
   */
  readonly path: readonly number[];
}
/** What a PDF anchor names. A page's names its line of page-order.md; a tool's call names a page by its number. */
export type PdfAnchorKind = "field" | "block" | "note" | "bookmark" | "mark" | "box" | "place" | "page";
export interface PdfAnchorEntry extends NamedEntry {
  readonly format: "pdf";
  readonly anchor: AnchorId;
  readonly kind: PdfAnchorKind;
  /** null for a field, whose widgets may sit on several pages, and for a bookmark. */
  readonly page: PageKey | null;
  /** A field's terminal field, a note's or a bookmark's object; null for a block and a mark. */
  readonly ref: ObjRef | null;
  /** A note's /NM, when it has one. */
  readonly nm: string | null;
  /**
   * A block's index on its page in the version the anchor was minted in, a black box's among the page's boxes, or
   * a printed place's among the page's places for answers; null for every other kind.
   */
  readonly block: number | null;
}
export type AnyAnchorEntry = AnchorEntry | DeckAnchorEntry | PdfAnchorEntry;
/** What a result names in any format: an anchor in Word, a deck or a PDF, a cell, lines or a sheet in a workbook. */
export type AnyTarget = AnchorId | SheetTarget;
export interface RetiredAnchor {
  readonly anchor: AnchorId;
  /**
   * null: retired by a version from outside the core, which gets fresh anchors, or by a decision on tracked changes,
   * which is no operation of its own (core/revisions/write/remap.ts).
   */
  readonly byOp: OpId | null;
  readonly inDraft: DraftRev;
}
/** One document's anchors: a Word map holds Word's entries, a deck's DeckAnchorEntry, a PDF's PdfAnchorEntry. */
export interface AnchorMap<Entry extends AnyAnchorEntry = AnchorEntry> {
  readonly entries: readonly Entry[];
  /** Never minted again. */
  readonly retired: readonly RetiredAnchor[];
}
/** Answers "why is this anchor not here?" */
export type AnchorFate =
  | { readonly fate: "live" }
  | { readonly fate: "deleted"; readonly byOp: OpId; readonly inDraft: DraftRev }
  | { readonly fate: "never_issued"; readonly nearest: readonly AnchorId[] }
  | { readonly fate: "other_document"; readonly doc: string }
  /** A deck that arrived from outside got fresh anchors at the turn's first read. */
  | { readonly fate: "outside_version"; readonly inDraft: DraftRev }
  /** Re-pairing after an outside save found no single match. */
  | { readonly fate: "lost_in_outside_save"; readonly inDraft: DraftRev };
