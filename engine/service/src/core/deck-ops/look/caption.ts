// A picture's caption moves with it. A text box of one short paragraph that sat directly under or over a picture, lined
// up with it by its left edge, its centre or its width, is moved and sized with the picture when deck.place or
// deck.picture moves or resizes it, so the two stay lined up. A text box that was not lined up stays, and so does one
// the op places itself. Under or over a picture that lands centred on the slide, the caption is centred on it and its
// words centred too (its box moved with the picture and its paragraph still set left).
import type { AnchorId, Box, Emu, OpId } from "@agentic-office/types";
import type { PieceModel } from "../../pml/index.ts";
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

/** Where a caption at `c` goes when its picture moves from `was` to `now`; null when it was not lined up with it. */
function captionBox(c: Box, was: Box, now: Box): Box | null {
  const foot = was.y + was.h;
  const under = c.y >= foot - TOL && c.y - foot <= GAP;
  const over = c.y + c.h <= was.y + TOL && was.y - (c.y + c.h) <= GAP;
  const wide = Math.abs(c.w - was.w) <= TOL;
  const left = Math.abs(c.x - was.x) <= TOL;
  const centre = Math.abs(c.x + c.w / 2 - (was.x + was.w / 2)) <= TOL;
  if (!(under || over) || !(wide || left || centre) || c.w > was.w * 1.5 + TOL) return null;
  const w = wide ? now.w + (c.w - was.w) : c.w;
  const x = wide || left ? now.x + (c.x - was.x) : now.x + now.w / 2 - c.w / 2;
  const y = under ? now.y + now.h + (c.y - foot) : now.y - (was.y - c.y);
  const r = (n: number): Emu => Math.round(n) as Emu;
  return { x: r(x), y: r(y), w: r(w), h: c.h };
}

/** The caption's paragraph set centred; false when it already reads so. */
function centre(w: LookWork, anchor: AnchorId, id: OpId): boolean {
  const r = unitAt(w.d.bound, anchor);
  if (!r.ok || r.value.kind !== "piece" || r.value.body === null) return false;
  return writeParagraph(w, r.value.body, 0, { run: {}, para: { algn: "ctr" } }, id);
}

/**
 * Each caption of the picture `u` moved and sized with it, declared and told as moved with the picture. `targets`
 * are the anchors the op places itself; a caption another op of the batch has claimed is left to that op.
 */
export function captionsFollow(
  w: LookWork,
  u: PieceUnit,
  was: Box,
  now: Box,
  op: { readonly id: OpId; readonly index: number; readonly targets: ReadonlySet<AnchorId> },
): void {
  if (u.piece.kind !== "picture" || u.path.length !== 1 || sameBox(was, now)) return;
  u.slide.pieces.forEach((p, k) => {
    const anchor = anchorAt(w, u.slide, [k]);
    const own = ownOf(p, []);
    if (k === u.path[0] || anchor === null || op.targets.has(anchor) || own === null) return;
    if (!isCaption(p)) return;
    const box = captionBox(p.box, was, now);
    const centred = Math.abs(now.x + now.w / 2 - w.state.deck.size.cx / 2) <= MIDDLE;
    const to =
      box === null || !centred
        ? box
        : { ...box, x: Math.round(now.x + now.w / 2 - box.w / 2) as Emu };
    if (to === null || sameBox(to, p.box)) return;
    if (w.d.claim(`place:${u.slide.key}:${k}`, op.index, anchor) !== null) return;
    const sized: Placed = { own: sizedTo({ own, groups: [] }, to.w, to.h), groups: [] };
    const moved = placedAt(sized, to.x, to.y);
    w.piece(u.slide, p).xfrm = { x: moved.x, y: moved.y, cx: moved.cx, cy: moved.cy };
    const after = forward({ own: moved, groups: [] });
    w.d.declare({ op: op.id, anchor, kind: "piece", text: null, box: after });
    const words = centred && centre(w, anchor, op.id) ? ", its words centred under it" : "";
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
