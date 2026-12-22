// add_picture: a file of the session on a slide at its own aspect: over the whole of the empty picture placeholder it
// takes the place of, cropped to it and in its shape and border, as PowerPoint fills one; fitted inside and centred in
// an empty content placeholder, whose p:ph it keeps too, in the box sent, or in the master's content area. The image
// itself, its media part and its p:pic are picture-file.ts's.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AddPicture, OpId } from "@agentic-office/types";
import { placeOf } from "./content-area.ts";
import { deletePiece } from "./delete.ts";
import { relType } from "./parts.ts";
import {
  fitted,
  imageFile,
  mediaFor,
  nameOfFile,
  picturePrefixes,
  pictureXml,
} from "./picture-file.ts";
import type { PieceModel } from "../pml/index.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { cropWords, fillCrop, shownOf } from "../pml/crop.ts";
import { wrongUnit } from "./target.ts";
import { unitAt } from "./units.ts";
import type { DeckWork } from "./work.ts";

const TYPES: readonly string[] = ["pic", "obj"];

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

/** The placeholder's own box, shape and border as its slide writes them, which are its layout's where it writes none. */
function ownFrame(t: XmlTokens, held: PieceModel, p: string): string {
  const own = t.source.slice(held.src.from, held.src.to);
  return new RegExp(`<${p}:spPr\\b[^>]*?(?:/>|>[\\s\\S]*?</${p}:spPr>)`, "u").exec(own)?.[0] ?? `<${p}:spPr/>`;
}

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
  const held = at.ph ? (at.placeholder?.piece ?? null) : null;
  const ph = held?.placeholder ?? null;
  const spPr = held !== null && ph?.type === "pic" && op.box === null ? ownFrame(t, held, prefixes.p) : null;
  const frame = spPr === null || held === null ? at.box : held.box;
  // A picture's own place, and a crop to fill, keep the box; any other is fitted inside it, by what of it is shown.
  const fills = spPr !== null || op.crop === "fill";
  const crop = spPr !== null || op.crop === "fill" ? fillCrop(frame, img.px) : (op.crop ?? null);
  const box = fills ? frame : fitted(frame, crop === null ? img.px : shownOf(img.px, crop));
  const shapeId = w.shapeIds.next(part, t);
  const name = op.name ?? nameOfFile(img.name);
  const xml = pictureXml(prefixes, { id: shapeId, name, alt: op.alt, rel, box, crop, ph, ...(spPr === null ? {} : { spPr }) });
  const anchor = w.mint(id);
  w.pieces.push({ op: id, slide: at.slide.slide, xml, anchor, paragraphs: [], id: shapeId });
  const slide = w.slideNumber(at.slide.slide);
  const cut = crop === null || spPr !== null ? null : cropWords(crop);
  const where = spPr === null ? at.where : "over the picture placeholder, cropped to it";
  const what = `picture "${img.name}", ${img.px.w} × ${img.px.h} px${cut === null ? "" : `, ${cut},`} at its own aspect ${where}`;
  w.facts.made.push({
    op: id,
    anchor,
    kind: "piece",
    slide,
    label: `picture "${name}"`,
    from: null,
  });
  w.declare({ op: id, anchor, kind: "piece", text: null, box });
  w.facts.pieces.push({ op: id, anchor, before: null, after: box, what });
  return null;
}
