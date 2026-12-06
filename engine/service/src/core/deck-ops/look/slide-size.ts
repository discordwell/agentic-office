// A deck's slide size changed (set_file's size): p:sldSz takes it, and each master's and layout's own pieces move and
// size with it in proportion, so a placeholder keeps its place on the page and a slide made from a layout fits. A
// picture, or a group that holds one, keeps its aspect: it takes the smaller of the two scales about its moved centre.
// The slides' own pieces, p:notesSz and the notes and handout masters stay as they are: a receipt names what that
// leaves past an edge, for the agent to move with the lines it has.
import type { PartName } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { readEl, withAttr, writeEl } from "../../deck-write/el.ts";
import { inchesText } from "../../pieces/header.ts";
import type { DeckModel } from "../../pml/index.ts";
import { A, attr, descendants, int, kid, MC, P } from "../../pml/xml.ts";
import { childElements, elementRange, localName, namespaceOf, tagName } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";

export interface SlideSize {
  readonly cx: number;
  readonly cy: number;
}

/** The p:sldSz type PowerPoint writes for a size it names; any other size it writes as custom, with no type. */
const NAMED: Readonly<Record<string, string>> = {
  "9144000x6858000": "screen4x3",
  "9144000x5143500": "screen16x9",
  "9144000x5715000": "screen16x10",
};

/** p:sldSz at the new size, or one written before p:notesSz, which every presentation holds, when it has none. */
function sizeSplice(t: XmlTokens, to: SlideSize, pfx: string): XmlSplice | null {
  const type = NAMED[`${to.cx}x${to.cy}`] ?? null;
  const sz = kid(t, t.root, "sldSz", P);
  if (sz !== undefined) {
    const order = ["cx", "cy", "type"];
    let el = withAttr(readEl(t, sz), "cx", String(to.cx), order);
    el = withAttr(el, "cy", String(to.cy), order);
    return { ...elementRange(t, sz), text: writeEl(withAttr(el, "type", type, order)) };
  }
  const notes = kid(t, t.root, "notesSz", P);
  if (notes === undefined) return null;
  const at = elementRange(t, notes).from;
  const typed = type === null ? "" : ` type="${type}"`;
  return { from: at, to: at, text: `<${pfx}sldSz cx="${to.cx}" cy="${to.cy}"${typed}/>` };
}

/** The pieces of a shape tree, those inside markup compatibility's choices and fallbacks included. */
function piecesOf(t: XmlTokens, tree: number): number[] {
  return childElements(t, tree).flatMap((el) =>
    namespaceOf(t, el) === MC && localName(tagName(t, el)) === "AlternateContent"
      ? childElements(t, el).flatMap((branch) => piecesOf(t, branch))
      : namespaceOf(t, el) === P
        ? [el]
        : [],
  );
}

/** A piece's own a:xfrm, or a graphic frame's p:xfrm; undefined when it takes its box from its layout or master. */
function xfrmOf(t: XmlTokens, el: number): number | undefined {
  const name = localName(tagName(t, el));
  if (name === "graphicFrame") return kid(t, el, "xfrm", P);
  const pr = kid(t, el, name === "grpSp" ? "grpSpPr" : "spPr", P);
  return pr === undefined ? undefined : kid(t, pr, "xfrm", A);
}

interface Frame {
  readonly x: number;
  readonly y: number;
  readonly cx: number;
  readonly cy: number;
}

/** The frame scaled by sx and sy, or at its own aspect by the smaller about its moved centre. */
function scaled(f: Frame, sx: number, sy: number, keepAspect: boolean): Frame {
  if (!keepAspect)
    return {
      x: Math.round(f.x * sx),
      y: Math.round(f.y * sy),
      cx: Math.round(f.cx * sx),
      cy: Math.round(f.cy * sy),
    };
  const s = Math.min(sx, sy);
  const [cx, cy] = [Math.round(f.cx * s), Math.round(f.cy * s)];
  return {
    x: Math.round((f.x + f.cx / 2) * sx - cx / 2),
    y: Math.round((f.y + f.cy / 2) * sy - cy / 2),
    cx,
    cy,
  };
}

/** One piece's a:off and a:ext at its scaled frame, every other attribute kept. */
function pieceSplices(t: XmlTokens, el: number, sx: number, sy: number): XmlSplice[] {
  const x = xfrmOf(t, el);
  if (x === undefined) return [];
  const off = kid(t, x, "off", A);
  const ext = kid(t, x, "ext", A);
  const n = (e: number | undefined, name: string): number =>
    int(e === undefined ? undefined : attr(t, e, name)) ?? 0;
  const picture = localName(tagName(t, el)) === "pic" || descendants(t, el, "pic", P).length > 0;
  const f = scaled(
    { x: n(off, "x"), y: n(off, "y"), cx: n(ext, "cx"), cy: n(ext, "cy") },
    sx,
    sy,
    picture,
  );
  const set = (e: number | undefined, a: string, b: string, va: number, vb: number): XmlSplice[] =>
    e === undefined
      ? []
      : [
          {
            ...elementRange(t, e),
            text: writeEl(withAttr(withAttr(readEl(t, e), a, String(va), []), b, String(vb), [])),
          },
        ];
  return [...set(off, "x", "y", f.x, f.y), ...set(ext, "cx", "cy", f.cx, f.cy)];
}

/** The slide size's splices by part: the presentation's p:sldSz, then each master's and layout's own pieces. */
export function slideSizeSplices(
  deck: DeckModel,
  to: SlideSize,
  tokens: (part: PartName) => XmlTokens,
): Map<PartName, XmlSplice[]> {
  const out = new Map<PartName, XmlSplice[]>();
  const pres = tokens(deck.part);
  const p = prefixFor(pres, P);
  const sz = sizeSplice(pres, to, p === null ? "" : `${p}:`);
  if (sz !== null) out.set(deck.part, [sz]);
  const [sx, sy] = [to.cx / deck.size.cx, to.cy / deck.size.cy];
  const parts = deck.masters.flatMap((m) => [m.part, ...m.layouts.map((l) => l.part)]);
  for (const part of new Set(parts)) {
    const t = tokens(part);
    const cSld = kid(t, t.root, "cSld", P);
    const tree = cSld === undefined ? undefined : kid(t, cSld, "spTree", P);
    const list =
      tree === undefined ? [] : piecesOf(t, tree).flatMap((el) => pieceSplices(t, el, sx, sy));
    if (list.length > 0) out.set(part, list);
  }
  return out;
}

/** The receipt's words for the change. */
export const slideSizeFact = (deck: DeckModel, to: SlideSize): string =>
  `slide size ${inchesText(to.cx, to.cy)}, was ${inchesText(deck.size.cx, deck.size.cy)}: each master's and layout's pieces moved and sized with it, a picture at its own aspect; the slides' own pieces and the notes pages as they were`;
