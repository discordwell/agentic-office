// A filled placeholder the slide's new layout has no place for. It stays where it stands, as PowerPoint leaves one on a
// layout change: its p:ph takes the index of a placeholder of no layout, its box is written on it, and what its old
// layout said of its text, the sizes of each level, the anchor and the insets, comes onto it, so that it looks as it did.
import { attributesOf, childElements, elementRange, localName, tagName } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import type { PieceModel, PlaceholderModel } from "../../pml/index.ts";
import { A, kid, P } from "../../pml/xml.ts";

export interface Loose {
  readonly piece: PieceModel;
  /** The placeholder of the old layout it took its place and look from; null where that layout had none. */
  readonly was: PlaceholderModel | null;
}

/** The index PowerPoint gives a placeholder that is of no placeholder of its layout: the largest there is. */
export const LOOSE_IDX = 4_294_967_295;

const source = (t: XmlTokens, el: number | undefined): string => {
  if (el === undefined) return "";
  const r = elementRange(t, el);
  return t.source.slice(r.from, r.to);
};
const inner = (t: XmlTokens, el: number | undefined): string =>
  el === undefined ? "" : childElements(t, el).map((k) => source(t, k)).join("");

function phSplice(t: XmlTokens, el: number): XmlSplice[] {
  const nv = ["nvSpPr", "nvGraphicFramePr", "nvPicPr"].map((n) => kid(t, el, n, P)).find((k) => k !== undefined);
  const nvPr = nv === undefined ? undefined : kid(t, nv, "nvPr", P);
  const ph = nvPr === undefined ? undefined : kid(t, nvPr, "ph", P);
  if (ph === undefined) return [];
  const idx = attributesOf(t, ph).find((a) => a.name === "idx");
  if (idx !== undefined) return [{ from: idx.valueStart, to: idx.valueEnd, text: String(LOOSE_IDX) }];
  const at = (t.start[ph] ?? 0) + 1 + tagName(t, ph).length;
  return [{ from: at, to: at, text: ` idx="${LOOSE_IDX}"` }];
}

/** Its box on a p:sp or a p:pic that had its layout's; a frame states its own always. */
function boxSplices(t: XmlTokens, piece: PieceModel): XmlSplice[] {
  const spPr = kid(t, piece.src.token, "spPr", P);
  if (spPr === undefined || kid(t, spPr, "xfrm", A) !== undefined) return [];
  const { x, y, w, h } = piece.box;
  const attrs = attributesOf(t, spPr).map((a) => ` ${a.name}="${a.raw}"`).join("");
  const xfrm = `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`;
  return [{ ...elementRange(t, spPr), text: `<p:spPr${attrs}>${xfrm}${inner(t, spPr)}</p:spPr>` }];
}

/** The old layout's text body properties and levels, each where the piece states none of its own. */
function textSplices(t: XmlTokens, wasT: XmlTokens, { piece, was }: Loose): XmlSplice[] {
  const [own, theirs] = [kid(t, piece.src.token, "txBody", P), was === null ? undefined : kid(wasT, was.src.token, "txBody", P)];
  if (own === undefined || theirs === undefined) return [];
  const [body, from] = [kid(t, own, "bodyPr", A), kid(wasT, theirs, "bodyPr", A)];
  const out: XmlSplice[] = [];
  if (body !== undefined && from !== undefined) {
    const had = attributesOf(t, body);
    const attrs = [...had, ...attributesOf(wasT, from).filter((a) => !had.some((h) => h.name === a.name))];
    const kids = inner(t, body) === "" ? inner(wasT, from) : inner(t, body);
    const text = `<a:bodyPr${attrs.map((a) => ` ${a.name}="${a.raw}"`).join("")}>${kids}</a:bodyPr>`;
    out.push({ ...elementRange(t, body), text });
  }
  const [levels, given] = [kid(t, own, "lstStyle", A), inner(wasT, kid(wasT, theirs, "lstStyle", A))];
  if (given === "" || (levels !== undefined && inner(t, levels) !== "")) return out;
  const text = `<a:lstStyle>${given}</a:lstStyle>`;
  if (levels !== undefined) return [...out, { ...elementRange(t, levels), text }];
  const after = body === undefined ? undefined : elementRange(t, body).to;
  return after === undefined ? out : [...out, { from: after, to: after, text }];
}

export const looseSplices = (t: XmlTokens, wasT: XmlTokens, loose: readonly Loose[]): XmlSplice[] =>
  loose.flatMap((l) => [
    ...phSplice(t, l.piece.src.token),
    ...boxSplices(t, l.piece),
    ...(localName(tagName(t, l.piece.src.token)) === "sp" ? textSplices(t, wasT, l) : []),
  ]);
