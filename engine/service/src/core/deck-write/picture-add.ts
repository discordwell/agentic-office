// add_picture: a file of the session on a slide at its own aspect, fitted inside and centred in the empty picture
// or content placeholder it takes the place of (its p:ph kept, as PowerPoint fills one), or in the box sent, or the
// master's content area. The image itself, its media part and its p:pic are picture-file.ts's.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AddPicture, OpId } from "@agentic-office/types";
import { placeOf } from "./content-area.ts";
import { deletePiece } from "./delete.ts";
import { relType } from "./parts.ts";
import {
  fitted,
  imageFile,
  mediaFor,
  pictureName,
  picturePrefixes,
  pictureXml,
} from "./picture-file.ts";
import { wrongUnit } from "./target.ts";
import { unitAt } from "./units.ts";
import type { DeckWork } from "./work.ts";

const TYPES: readonly string[] = ["pic", "obj"];

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

export function planAddPicture(
  w: DeckWork,
  op: AddPicture,
  index: number,
  id: OpId,
): RefusalReason | null {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const at = placeOf(w, r.value, op.box, TYPES);
  if (at === "wrong")
    return wrongUnit(r.value, "a slide, or an empty picture placeholder of one", null);
  if (at === "none")
    return {
      code: "invalid_input",
      issues: [
        {
          path: `add[${index}].at`,
          problem: "the slide has no content area",
          expected: 'a box in inches: {"x":0.9,"y":2,"w":6,"h":4}',
          didYouMean: null,
        },
      ],
    };
  const img = imageFile(w.ctx.images, op.image);
  if ("code" in img) return img;
  const part = at.slide.slide.part;
  const t = w.plan.tokens(part);
  const prefixes = picturePrefixes(t);
  if (prefixes === null) return fault(`prefixes of ${part}`);
  if (at.placeholder !== null) {
    const gone = deletePiece(w, at.placeholder, index, id, !at.ph);
    if (gone !== null) return gone;
  }
  const media = mediaFor(w.state.doc, w.plan, w.ctx.usedParts, img);
  const rel = w.plan.relate(part, relType("image"), { part: media });
  const box = fitted(at.box, img.px);
  const shapeId = w.shapeIds.next(part, t);
  const ph = at.ph ? (at.placeholder?.piece.placeholder ?? null) : null;
  const xml = pictureXml(prefixes, { id: shapeId, alt: op.alt, rel, box, ph });
  const anchor = w.mint(id);
  w.pieces.push({ op: id, slide: at.slide.slide, xml, anchor, paragraphs: [], id: shapeId });
  const slide = w.slideNumber(at.slide.slide);
  const what = `picture "${img.name}", ${img.px.w} × ${img.px.h} px at its own aspect ${at.where}`;
  w.facts.made.push({
    op: id,
    anchor,
    kind: "piece",
    slide,
    label: `picture "${pictureName(shapeId)}"`,
    from: null,
  });
  w.declare({ op: id, anchor, kind: "piece", text: null, box });
  w.facts.pieces.push({ op: id, anchor, before: null, after: box, what });
  return null;
}
