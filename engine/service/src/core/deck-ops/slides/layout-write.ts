// The slide part's splices for a layout change: each mapped placeholder's p:ph start tag written
// with the new placeholder's attributes, a mapped p:sp's slide-level a:xfrm and its text body's own anchor cut, a
// mapped graphic frame's p:xfrm set to the new box (a table's a:off only, as its frame is the sum of its rows and
// columns), and the new layout's free placeholders added empty in front, each with an id above every id of the part.
// An anchor the slide set for its old place drew a divider's subtitle 0.55 in below the other dividers', so the new
// place's own anchor applies, as its box does.
import type { Box } from "@agentic-office/types";
import { combineEdits, type TokenEdit } from "../../deck-refs/holders.ts";
import { dropAttribute, setAttribute } from "../../deck-refs/xml-edits.ts";
import { topShapeId } from "../../deck-write/ids.ts";
import type { PieceModel, PlaceholderModel } from "../../pml/index.ts";
import { A, kid, P } from "../../pml/xml.ts";
import { attributesOf, localName, tagName } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { recoloured, type Recolour } from "./foot-colour.ts";
import { placeholderXml } from "./new-slide.ts";

export interface Remap {
  readonly piece: PieceModel;
  readonly to: PlaceholderModel;
  /** The place the piece takes: the new placeholder's box, or for a table its top left with its own size. */
  readonly box: Box | null;
  /** What a date, a footer or a number changes in colour with its layout. */
  readonly colour?: Recolour | null;
}

function phOf(t: XmlTokens, el: number): number | undefined {
  const nv =
    kid(t, el, "nvSpPr", P) ?? kid(t, el, "nvGraphicFramePr", P) ?? kid(t, el, "nvPicPr", P);
  const nvPr = nv === undefined ? undefined : kid(t, nv, "nvPr", P);
  return nvPr === undefined ? undefined : kid(t, nvPr, "ph", P);
}

/** The slide's p:ph start tag with the new layout placeholder's attributes, hasCustomPrompt left out. */
function phSplice(t: XmlTokens, layoutT: XmlTokens, r: Remap): XmlSplice | null {
  const ph = phOf(t, r.piece.src.token);
  const want = phOf(layoutT, r.to.src.token);
  if (ph === undefined || want === undefined) return null;
  const attrs = attributesOf(layoutT, want)
    .filter((a) => a.name !== "hasCustomPrompt")
    .map((a) => ` ${a.name}="${a.raw}"`)
    .join("");
  const from = t.start[ph] ?? 0;
  const to = t.start[ph + 1] ?? from;
  const close = t.source.slice(from, to).trimEnd().endsWith("/>") ? "/>" : ">";
  return { from, to, text: `<${tagName(t, ph)}${attrs}${close}` };
}

const localOf = (t: XmlTokens, el: number): string => localName(tagName(t, el));

/** A mapped piece's place: a p:sp's own a:xfrm and text anchor cut; a graphic frame's p:xfrm set to the box. */
function placeEdits(t: XmlTokens, r: Remap): { cut: TokenEdit[]; splices: XmlSplice[] } {
  const el = r.piece.src.token;
  if (localOf(t, el) === "sp") {
    const spPr = kid(t, el, "spPr", P);
    const xfrm = spPr === undefined ? undefined : kid(t, spPr, "xfrm", A);
    const tx = kid(t, el, "txBody", P);
    const pr = tx === undefined ? undefined : kid(t, tx, "bodyPr", A);
    const anchor =
      pr === undefined ? [] : ["anchor", "anchorCtr"].flatMap((n) => dropAttribute(t, pr, n) ?? []);
    return { cut: xfrm === undefined ? [] : [{ remove: xfrm }], splices: anchor };
  }
  const xfrm = localOf(t, el) === "graphicFrame" ? kid(t, el, "xfrm", P) : undefined;
  const off = xfrm === undefined ? undefined : kid(t, xfrm, "off", A);
  const ext = xfrm === undefined ? undefined : kid(t, xfrm, "ext", A);
  if (r.box === null || off === undefined) return { cut: [], splices: [] };
  const splices = [
    setAttribute(t, off, "x", String(r.box.x)),
    setAttribute(t, off, "y", String(r.box.y)),
  ];
  if (ext !== undefined && r.piece.kind !== "table")
    splices.push(
      setAttribute(t, ext, "cx", String(r.box.w)),
      setAttribute(t, ext, "cy", String(r.box.h)),
    );
  return { cut: [], splices };
}

/** Where new pieces go: in front of every piece, before the shape tree's p:extLst. */
export function frontOf(t: XmlTokens): number {
  const cSld = kid(t, t.root, "cSld", P);
  const tree = cSld === undefined ? undefined : kid(t, cSld, "spTree", P);
  if (tree === undefined) return t.source.length;
  const ext = kid(t, tree, "extLst", P);
  return ext !== undefined ? (t.start[ext] ?? 0) : (t.start[t.pair[tree] ?? tree] ?? 0);
}

export function relayoutSplices(
  t: XmlTokens,
  layoutT: XmlTokens,
  remaps: readonly Remap[],
  added: readonly PlaceholderModel[],
  lang: string,
): XmlSplice[] {
  const cut: TokenEdit[] = [];
  const out: XmlSplice[] = [];
  for (const r of remaps) {
    const ph = phSplice(t, layoutT, r);
    if (ph !== null) out.push(ph);
    const p = placeEdits(t, r);
    cut.push(...p.cut);
    out.push(...p.splices);
    if (r.colour != null) out.push(...recoloured(t, r.piece.src, r.colour));
  }
  out.push(...combineEdits(t, cut));
  const top = topShapeId(t);
  const xml = added
    .map((ph, k) =>
      placeholderXml({ layoutTokens: layoutT, lang, habit: () => null }, ph, top + 1 + k),
    )
    .join("");
  if (xml !== "") {
    const at = frontOf(t);
    out.push({ from: at, to: at, text: xml });
  }
  return out;
}
