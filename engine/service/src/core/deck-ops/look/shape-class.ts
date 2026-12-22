// set_look on a shape class: a shape class declares nothing a person sees, so its look is written on each member:
// the fill on each shape with a geometry, the text look on each paragraph.
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId } from "@agentic-office/types";
import type { ShapeClass } from "../../pieces/shapes.ts";
import type { PieceModel } from "../../pml/index.ts";
import { pieceBody } from "../../deck-write/units.ts";
import { askedLook } from "./look-props.ts";
import { paragraphUnit, writeParagraph } from "./paragraphs.ts";
import { styleCall, type SetLook } from "./set-look.ts";
import type { LookWork } from "./work.ts";

export function shapeClassLook(
  w: LookWork,
  op: SetLook,
  shape: ShapeClass,
  index: number,
  id: OpId,
): RefusalReason | null {
  const first = shape.pieces[0];
  const slide = first === undefined ? undefined : w.state.deck.slides[first.slideIndex];
  if (first === undefined || slide === undefined) return null;
  const asked = askedLook(w, op.set, {
    slide,
    anchor: null,
    field: `ops[${index}].set`,
    classRef: shape.look.color?.ref ?? null,
    departure: op.departure,
    fontAsked: op.fontAsked,
    asSaid: op.asSaid,
    call: (change) => styleCall(w, { ...op, set: { ...op.set, ...change } }, [{ class: shape.id }]),
  });
  if (!asked.ok) return asked.reason;
  const members = [];
  for (const at of shape.pieces) {
    const s = w.state.deck.slides[at.slideIndex];
    const top = s?.pieces[at.path[0]];
    if (s === undefined || top === undefined) continue;
    const walk = (p: PieceModel, path: readonly number[]): RefusalReason | null => {
      if (asked.value.fill !== undefined && p.geometry !== null && p.kind !== "group")
        w.piece(s, p).fill = asked.value.fill;
      if (asked.value.outline !== undefined && p.geometry !== null && p.kind !== "group")
        w.piece(s, p).outline = asked.value.outline;
      if (asked.value.anchored !== undefined && p.text !== null) w.piece(s, p).anchored = asked.value.anchored;
      const loc = pieceBody(w.d.bound, s, at.slideIndex, path, p);
      if (loc !== null)
        for (const [k, para] of loc.body.paragraphs.entries()) {
          if (para.runs.length === 0) continue;
          const clash = w.d.claim(`look:${loc.key}:${k}`, index, paragraphUnit(w, loc, k).anchor);
          if (clash !== null) return clash;
          writeParagraph(w, loc, k, asked.value.set, id);
        }
      for (const [j, c] of p.children.entries()) {
        const r = walk(c, [...path, j]);
        if (r !== null) return r;
      }
      return null;
    };
    const r = walk(top, at.path);
    if (r !== null) return r;
    members.push(
      ...w.d.classes.members.filter(
        (m) => m.slideIndex === at.slideIndex && m.path[0] === at.path[0],
      ),
    );
  }
  w.classWrites.push({ op: id, id: shape.id, set: asked.value.set, members });
  return null;
}
