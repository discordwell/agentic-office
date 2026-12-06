// The elements that hold a parent's pieces, in the order core/pml reads them (pml/pieces.ts readPieces): each piece
// element, and each mc:AlternateContent, whose branch holds the pieces the model reads there. A restack moves these
// elements; a branch that holds several pieces cannot be split, so a parent with one is not restacked.
import { childElements, elementRange, localName, tagName } from "../../xml/access.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { isEl, kid, MC, P, P14 } from "../../pml/xml.ts";
import { pieceAt, type SlideModel } from "../../pml/index.ts";

const PIECES: ReadonlySet<string> = new Set(["sp", "pic", "graphicFrame", "grpSp", "cxnSp"]);

function isPiece(t: XmlTokens, el: number): boolean {
  const name = localName(tagName(t, el));
  return (PIECES.has(name) && isEl(t, el, name, P)) || isEl(t, el, "contentPart", P14);
}

/** How many pieces an mc:AlternateContent gives the model: those of its first Choice that holds one, else its Fallback. */
function branchCount(t: XmlTokens, el: number): number {
  for (const c of childElements(t, el))
    if (isEl(t, c, "Choice", MC)) {
      const n = childElements(t, c).filter((x) => isPiece(t, x)).length;
      if (n > 0) return n;
    }
  const fb = kid(t, el, "Fallback", MC);
  return fb === undefined ? 0 : childElements(t, fb).filter((x) => isPiece(t, x)).length;
}

export interface Slot {
  readonly from: number;
  readonly to: number;
}

/** The element token of a slide's spTree or of the group at `parent`. */
export function parentToken(
  t: XmlTokens,
  slide: SlideModel,
  parent: readonly number[],
): number | null {
  if (parent.length > 0) return pieceAt(slide.pieces, parent)?.src.token ?? null;
  const cSld = kid(t, t.root, "cSld", P);
  return (cSld === undefined ? undefined : kid(t, cSld, "spTree", P)) ?? null;
}

/** One source range per model child of the parent, or null when a branch holds several pieces. */
export function slotsOf(t: XmlTokens, parent: number): Slot[] | null {
  const out: Slot[] = [];
  for (const c of childElements(t, parent)) {
    if (isPiece(t, c)) out.push(elementRange(t, c));
    else if (isEl(t, c, "AlternateContent", MC)) {
      const n = branchCount(t, c);
      if (n > 1) return null;
      if (n === 1) out.push(elementRange(t, c));
    }
  }
  return out;
}
