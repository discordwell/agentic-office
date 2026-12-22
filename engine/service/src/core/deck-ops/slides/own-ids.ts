// A slide some other program wrote may give two of its shapes one id. PowerPoint opens it, but a copy ao makes must
// not repeat an id: the second shape and each after it get one the slide does not use. The first keeps the id, as
// the slide's connectors and animations that name it mean the first shape found.
import { topShapeId } from "../../deck-write/ids.ts";
import { setAttribute } from "../../deck-refs/xml-edits.ts";
import type { PieceModel, SlideModel } from "../../pml/index.ts";
import { attr, descendants, isEl, MC, P } from "../../pml/xml.ts";
import { childElements } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";

const all = (pieces: readonly PieceModel[]): PieceModel[] => pieces.flatMap((p) => [p, ...all(p.children)]);

/** The mc:AlternateContent around element `el`, whose forms hold one shape under one id, or null. */
function formsAround(t: XmlTokens, el: number): number | null {
  for (let p = t.parent[el] ?? -1; p >= 0; p = t.parent[p] ?? -1)
    if (isEl(t, p, "AlternateContent", MC)) return p;
  return null;
}

/** The elements that hold the piece's id: its own, and those of the same shape in the forms not read. */
function idsOf(t: XmlTokens, piece: PieceModel): number[] {
  const el = piece.src.token;
  const own = descendants(t, el, "cNvPr", P)[0];
  const forms = piece.alternate ? formsAround(t, el) : null;
  if (own === undefined || forms === null) return own === undefined ? [] : [own];
  const read = childElements(t, forms).find((c) => c < el && el < (t.pair[c] ?? 0));
  const others = childElements(t, forms).filter((c) => c !== read);
  return [own, ...others.flatMap((c) => descendants(t, c, "cNvPr", P)).filter((i) => Number(attr(t, i, "id")) === piece.fileId)];
}

/** The splices that give each shape of the slide's copy an id of its own. */
export function ownIds(t: XmlTokens, slide: SlideModel): XmlSplice[] {
  const seen = new Set<number>();
  const given = new Set<number>();
  let top = topShapeId(t);
  return all(slide.pieces).flatMap((p) => {
    const first = !seen.has(p.fileId);
    seen.add(p.fileId);
    if (first) return [];
    top += 1;
    const at = idsOf(t, p).filter((i) => !given.has(i));
    for (const i of at) given.add(i);
    return at.map((i) => setAttribute(t, i, "id", String(top)));
  });
}
