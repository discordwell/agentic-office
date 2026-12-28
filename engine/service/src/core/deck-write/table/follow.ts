// The line to remember under a table, a layout's takeaway: it stands a quarter of an inch under the table's foot, not
// at the foot of the room the layout keeps for a taller one, and so under cards and dates. A new table draws it up; a table an edit makes taller or
// shorter takes it along, down to its layout's place at most, and one that goes leaves it there. One that somebody put
// elsewhere stays.
import type { Emu, OpId } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { isTakeaway, SEEN, UNDER_TABLE as GAP } from "../../pieces/under-table.ts";
import { layoutOf, type PieceModel, type SlideModel } from "../../pml/index.ts";
import { A, kid, P } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import { readEl, writeEl } from "../el.ts";
import type { DeckWork } from "../work.ts";

const IN = 914_400;
/** Closer than this to where it would go, it stays: a tenth of an inch is no gap anybody sees. */
const NEAR = IN / 10;

interface Takeaway {
  readonly piece: PieceModel;
  readonly index: number;
  /** Its top as its layout places it. */
  readonly layoutY: number;
}

function takeawayOf(w: DeckWork, slide: SlideModel): Takeaway | null {
  if (w.ctx.onlyAsked === true) return null;
  const index = slide.pieces.findIndex((p) => isTakeaway(w.state.deck, slide, p));
  const piece = slide.pieces[index];
  const place = layoutOf(w.state.deck, slide)?.placeholders.find((p) => p.idx === piece?.placeholder?.idx);
  return piece === undefined || place?.box == null ? null : { piece, index, layoutY: place.box.y };
}

/** The takeaway at `y`, or back in its layout's own place, with no box of its own. */
function movedTo(w: DeckWork, op: OpId, slide: SlideModel, t: Takeaway, y: number | "layout"): void {
  const anchor = w.bound.anchorOf(slide.key, "piece", [t.index]);
  const tokens = w.plan.tokens(slide.part);
  const spPr = kid(tokens, t.piece.src.token, "spPr", P);
  if (anchor === null || spPr === undefined) return;
  const box = { ...t.piece.box, y: Math.round(y === "layout" ? t.layoutY : y) as Emu };
  const p = prefixFor(tokens, A);
  const a = p === null || p === "" ? "" : `${p}:`;
  const xfrm = `<${a}xfrm><${a}off x="${box.x}" y="${box.y}"/><${a}ext cx="${box.w}" cy="${box.h}"/></${a}xfrm>`;
  const own = readEl(tokens, spPr);
  // The first child of p:spPr, whatever else it holds.
  const rest = own.kids.filter((k) => k.local !== "xfrm");
  const kids = y === "layout" ? rest : [{ local: "xfrm", ns: A, xml: xfrm }, ...rest];
  w.plan.splice(slide.part, { ...elementRange(tokens, spPr), text: writeEl({ ...own, kids }) });
  w.declare({ op, anchor, kind: "piece", text: null, box });
}

/** Where a new table's foot may come down to, `foot` its place's: a quarter of an inch over the takeaway under it. */
export function footOver(w: DeckWork, slide: SlideModel, foot: number): number {
  const t = takeawayOf(w, slide);
  return t === null || t.piece.boxFrom === "slide" ? foot : Math.min(foot, t.piece.box.y - GAP);
}

/** The takeaway of the slide a new table, or new cards or dates, went on, drawn up under the foot. */
export function followsNew(w: DeckWork, op: OpId, slide: SlideModel, foot: number): void {
  const t = takeawayOf(w, slide);
  if (t === null || t.piece.boxFrom === "slide" || t.piece.box.y - (foot + GAP) < NEAR) return;
  movedTo(w, op, slide, t, foot + GAP);
}

/** The takeaway under a table whose foot an edit moved from `was` to `now`. */
export function followsEdit(w: DeckWork, op: OpId, slide: SlideModel, was: number, now: number): void {
  const t = takeawayOf(w, slide);
  if (t === null || t.piece.boxFrom !== "slide" || Math.abs(t.piece.box.y - (was + GAP)) > SEEN) return;
  const y = Math.min(now + GAP, t.layoutY);
  if (Math.abs(y - t.piece.box.y) > SEEN) movedTo(w, op, slide, t, y);
}

/** The takeaway that stood under a table or a block a save deletes, back in its layout's place, as what comes there has its room. */
export function followsGone(w: DeckWork, op: OpId, slide: SlideModel, block: PieceModel): void {
  const t = takeawayOf(w, slide);
  if (t === null || t.piece.boxFrom !== "slide") return;
  const { box } = block;
  if (Math.abs(t.piece.box.y - (box.y + box.h + GAP)) <= SEEN) movedTo(w, op, slide, t, "layout");
}
