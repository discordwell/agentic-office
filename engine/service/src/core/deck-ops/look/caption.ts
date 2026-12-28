// A picture's caption moves with it. A text box of one short paragraph that sat directly under or over a picture, lined
// up with it by its left edge, its centre or its width, is moved and sized with the picture when deck.place or
// deck.picture moves or resizes it, so the two stay lined up. One as wide as its picture takes the picture's new width
// only while its words fit there: else it keeps its width, or where that would run past the slide or over another
// piece, it takes the picture's and grows to its words. A text box that was not lined up stays, and so does one the op
// places itself. Under or over a picture that lands centred on the slide, the caption is centred on it and its words
// centred too (its box moved with the picture and its paragraph still set left).
import type { AnchorId, Box, Emu, OpId } from "@agentic-office/types";
import { effectivePara, type PieceModel } from "../../pml/index.ts";
import { intersect, layoutBody, roomShare, type BodyLayout } from "../../fit/index.ts";
import { plainText } from "../../pieces/text.ts";
import { unitAt } from "../../deck-write/units.ts";
import { forward, ownOf, placedAt, sameBox, sizedTo, type Placed } from "./frame.ts";
import { writeParagraph } from "./paragraphs.ts";
import { anchorAt, type PieceUnit } from "./targets.ts";
import type { LookWork } from "./work.ts";

/** 0.05 in: edges this close are lined up. */
const TOL = 45_720;
/** 0.6 in: a caption at most this far under or over its picture sits with it. */
const GAP = 548_640;
/** A caption is one paragraph of at most this many characters. */
const CHARS = 200;
/** 0.1 in: a picture whose middle is this close to the slide's sits centred. */
const MIDDLE = 91_440;

/** A top-level text box that reads as a caption: one short paragraph, unturned. */
function isCaption(p: PieceModel): boolean {
  if (p.kind !== "text" || p.placeholder !== null || p.hidden || p.xfrm === null) return false;
  const paragraphs = p.text?.paragraphs ?? [];
  const first = paragraphs[0];
  if (p.xfrm.rot !== 0 || paragraphs.length !== 1 || first === undefined) return false;
  const text = plainText(first).trim();
  return text !== "" && text.length <= CHARS;
}

interface Side {
  /** Under its picture, not over it. */
  readonly under: boolean;
  /** As wide as its picture. */
  readonly wide: boolean;
  /** Lined up by its left edge, not its centre. */
  readonly left: boolean;
}

/** How a caption at `c` sits with a picture at `was`; null when it is not lined up with it. */
function sits(c: Box, was: Box): Side | null {
  const foot = was.y + was.h;
  const under = c.y >= foot - TOL && c.y - foot <= GAP;
  const over = c.y + c.h <= was.y + TOL && was.y - (c.y + c.h) <= GAP;
  const wide = Math.abs(c.w - was.w) <= TOL;
  const left = Math.abs(c.x - was.x) <= TOL;
  const centre = Math.abs(c.x + c.w / 2 - (was.x + was.w / 2)) <= TOL;
  if (!(under || over) || !(wide || left || centre) || c.w > was.w * 1.5 + TOL) return null;
  return { under, wide, left: wide || left };
}

/** The caption's box, `w` wide and `h` high, at its picture's new place, in its middle or by its left edge. */
function follows(
  m: { readonly c: Box; readonly was: Box; readonly now: Box; readonly under: boolean; readonly middle: boolean },
  w: number,
  h: number,
): Box {
  const { c, was, now } = m;
  const x = m.middle ? now.x + (now.w - w) / 2 : now.x + (c.x - was.x);
  const y = m.under ? now.y + now.h + (c.y - was.y - was.h) : now.y - (was.y - c.y - c.h) - h;
  const r = (n: number): Emu => Math.round(n) as Emu;
  return { x: r(x), y: r(y), w: r(w), h: r(h) };
}

const drawn = (p: PieceModel): boolean =>
  !p.hidden &&
  (p.placeholder === null ||
    p.kind !== "text" ||
    (p.text?.paragraphs.some((x) => plainText(x).trim() !== "") ?? false));

/** Whether a caption put from `c` to `to` runs past the slide or over a piece it was clear of. */
function inTheWay(w: LookWork, u: PieceUnit, caption: PieceModel, to: Box): boolean {
  const { cx, cy } = w.state.deck.size;
  if (to.x < 0 || to.y < 0 || to.x + to.w > cx || to.y + to.h > cy) return true;
  return u.slide.pieces.some(
    (p) =>
      p !== caption &&
      p !== u.piece &&
      drawn(p) &&
      intersect(p.box, to) !== null &&
      intersect(p.box, caption.box) === null,
  );
}

/** Where the caption at `k` goes when its picture moves from `was` to `now`; null when it was not lined up with it. */
function captionBox(w: LookWork, u: PieceUnit, k: number, was: Box, now: Box): Box | null {
  const p = u.slide.pieces[k];
  const s = p === undefined ? null : sits(p.box, was);
  if (p === undefined || s === null || p.text === null) return null;
  const [c, body, deck] = [p.box, p.text, w.state.deck];
  const at = { piece: [k] };
  const middle =
    Math.abs(now.x + now.w / 2 - deck.size.cx / 2) <= MIDDLE ||
    !s.left ||
    (s.wide && effectivePara(deck, u.slide, at, 0).align === "ctr");
  const boxed = (width: number, h: number): Box =>
    follows({ c, was, now, under: s.under, middle }, width, h);
  const own = boxed(c.w, c.h);
  if (!s.wide) return own;
  const same = boxed(now.w + (c.w - was.w), c.h);
  const laid = (b: Box): BodyLayout => layoutBody(body, b, deck, u.slide, at, w.ctx.fonts);
  const words = laid(same);
  if (words.status === "fits" || words.status === "not_computed" || words.needs <= laid(c).needs)
    return same;
  if (!inTheWay(w, u, p, own)) return own;
  const more = Math.ceil(words.needs / roomShare(words)) - words.has;
  const grown = boxed(same.w, c.h + Math.max(0, more));
  return inTheWay(w, u, p, grown) ? same : grown;
}

/** The caption's paragraph set centred; false when it already reads so. */
function centre(w: LookWork, anchor: AnchorId, id: OpId): boolean {
  const r = unitAt(w.d.bound, anchor);
  if (!r.ok || r.value.kind !== "piece" || r.value.body === null) return false;
  return writeParagraph(w, r.value.body, 0, { run: {}, para: { algn: "ctr" } }, id);
}

/**
 * Each caption of the picture `u` moved and sized with it, declared and told as moved with the picture. `targets`
 * are the anchors the op places itself; a caption another op of the batch places is left to that op.
 */
export function captionsFollow(
  w: LookWork,
  u: PieceUnit,
  was: Box,
  now: Box,
  op: { readonly id: OpId; readonly index: number; readonly targets: ReadonlySet<AnchorId> },
): void {
  if (w.ctx.onlyAsked === true || u.piece.kind !== "picture" || u.path.length !== 1 || sameBox(was, now)) return;
  u.slide.pieces.forEach((p, k) => {
    const anchor = anchorAt(w, u.slide, [k]);
    const own = ownOf(p, []);
    if (k === u.path[0] || anchor === null || op.targets.has(anchor) || w.placed.has(anchor) || own === null) return;
    if (!isCaption(p)) return;
    const to = captionBox(w, u, k, was, now);
    if (to === null || sameBox(to, p.box)) return;
    if (w.d.claim(`place:${u.slide.key}:${k}`, op.index, anchor) !== null) return;
    const sized: Placed = { own: sizedTo({ own, groups: [] }, to.w, to.h), groups: [] };
    const moved = placedAt(sized, to.x, to.y);
    w.piece(u.slide, p).xfrm = { x: moved.x, y: moved.y, cx: moved.cx, cy: moved.cy };
    const after = forward({ own: moved, groups: [] });
    w.d.declare({ op: op.id, anchor, kind: "piece", text: null, box: after });
    const middle = Math.abs(now.x + now.w / 2 - w.state.deck.size.cx / 2) <= MIDDLE;
    const words = middle && centre(w, anchor, op.id) ? ", its words centred under it" : "";
    w.facts.pieces.push({
      op: op.id,
      anchor,
      before: p.box,
      after,
      what: `${after.w === p.box.w ? "moved" : "moved and resized"} with picture {${u.anchor}}, its caption${words}`,
    });
    w.changed(u.slide, anchor);
  });
}
