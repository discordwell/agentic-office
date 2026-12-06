// The pieces a place or picture op names: a piece or a group member by its anchor, its expect one of its labels or
// its first words. A group member is taken only with member: true, a bullet group never, since it shares its box
// with another unit; a piece inside mc:AlternateContent and ink are read only.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, Box } from "@agentic-office/types";
import { inches } from "@agentic-office/types";
import type { PieceModel, SlideModel } from "../../pml/index.ts";
import { mismatch, pieceExpectOk, pieceLabels } from "../../deck-write/expect.ts";
import { wrongUnit } from "../../deck-write/target.ts";
import { no, ok, unitAt, type Resolved, type Unit } from "../../deck-write/units.ts";
import type { LookWork } from "./work.ts";

export type PieceUnit = Extract<Unit, { kind: "piece" | "member" }>;

const boxText = (b: Box): string =>
  `x ${inches(b.x)} in, y ${inches(b.y)} in, w ${inches(b.w)} in, h ${inches(b.h)} in`;
export { boxText };

/** The top-level group that holds a member: what a person points at and moves. */
export function outerGroup(w: LookWork, u: PieceUnit): { anchor: AnchorId; piece: PieceModel } {
  const top = u.slide.pieces[u.path[0] ?? 0];
  const anchor = w.d.bound.anchorOf(u.slide.key, "piece", [u.path[0] ?? 0]);
  if (top === undefined || anchor === null) throw new RangeError(`no group above {${u.anchor}}`);
  return { anchor, piece: top };
}

/** The anchor of the piece or member at a path of a slide. */
export function anchorAt(w: LookWork, slide: SlideModel, path: readonly number[]): AnchorId | null {
  return w.d.bound.anchorOf(slide.key, path.length > 1 ? "member" : "piece", path);
}

export interface PieceTarget {
  readonly anchor: AnchorId;
  readonly expect: string;
}

/**
 * A piece an op names, checked against its expect. `wants` says what the op takes and `textTool` the tool that takes
 * a paragraph, a cell or a bullet group instead, for wrong_unit; `memberRefusal` answers a group member the op takes
 * only when the op says so, null where it takes members as they are.
 */
export function pieceTarget(
  w: LookWork,
  t: PieceTarget,
  wants: string,
  textTool: string | null,
  memberRefusal: ((u: PieceUnit) => RefusalReason) | null,
): Resolved<PieceUnit> {
  const r = unitAt(w.d.bound, t.anchor);
  if (!r.ok) return r;
  const u = r.value;
  if (u.kind !== "piece" && u.kind !== "member")
    return no(wrongUnit(u, wants, u.kind === "slide" ? "deck.slides" : textTool));
  if (u.piece.alternate)
    return no({
      code: "read_only_piece",
      anchor: u.anchor,
      why: "alternate_content",
      capability: null,
    });
  if (!pieceExpectOk(w.d.bound, u, t.expect))
    return no(mismatch(w.d.bound, u.anchor, t.expect, pieceLabels(w.d.bound, u)[0] ?? ""));
  if (u.kind === "member" && memberRefusal !== null) return no(memberRefusal(u));
  return ok(u);
}
