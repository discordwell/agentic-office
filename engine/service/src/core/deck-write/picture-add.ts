// add_picture: a file of the session on a slide at its own aspect: over the whole of the empty picture placeholder it
// takes the place of, cropped to it and in its shape and border, as PowerPoint fills one; fitted inside and centred in
// an empty content placeholder, whose p:ph it keeps too, in the box sent, or in the largest part of the content area no
// other piece's ink reaches. The image itself, its media part and its p:pic are picture-file.ts's.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AddPicture, OpId } from "@agentic-office/types";
import { clearOf, crowdedBy, isEmptyContent, placeOf, slideOf, type Placed } from "./content-area.ts";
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
import { nameOf, unitAt, type Unit } from "./units.ts";
import type { DeckWork } from "./work.ts";

/** What a picture takes the place of where no line names one, and with a name: a text's own place too. */
const TYPES: readonly string[] = ["pic", "obj"];
const NAMED: readonly string[] = [...TYPES, "body"];
/** The least width and height, in EMU, of the free part of a slide that a picture goes in: 1.2 in. */
const LEAST = 1_097_280;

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

/** The slide's empty placeholder of this name, as the unit it is, or why there is none. */
function named(w: DeckWork, u: Unit, name: string): Unit | RefusalReason {
  const s = slideOf(w, u);
  if (s === null) return wrongUnit(u, "a slide", null);
  const { slide } = s;
  const empty = slide.pieces.flatMap((p, i) => (isEmptyContent(p, NAMED) ? [{ i, name: nameOf(w.bound, slide, p) }] : []));
  const hit = empty.find((x) => x.name === name);
  const anchor = hit === undefined ? null : w.bound.anchorOf(slide.key, "piece", [hit.i]);
  const at = anchor === null ? null : unitAt(w.bound, anchor);
  if (at?.ok === true) return at.value;
  const layout = w.state.deck.masters.flatMap((m) => m.layouts).find((l) => l.part === slide.layout);
  return {
    code: "placeholder_not_found",
    layout: layout?.name ?? "",
    name,
    placeholders: empty.flatMap((x) => (x.name === null ? [] : [x.name])),
  };
}

const noArea = (index: number): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `add[${index}].at`,
      problem: "the slide has no content area",
      expected: 'a box in inches: {"x":0.9,"y":2,"w":6,"h":4}',
      didYouMean: null,
    },
  ],
});

/** Where the picture goes: the placeholder named, else the box sent, else the free part of its place. */
function placed(w: DeckWork, op: AddPicture, index: number): Placed | RefusalReason {
  const r = unitAt(w.bound, op.anchor);
  if (!r.ok) return r.reason;
  const u = op.into === undefined ? r.value : named(w, r.value, op.into);
  if ("code" in u) return u;
  const at = placeOf(w, u, op.box, u.kind === "piece" ? NAMED : TYPES);
  if (at === "wrong") return wrongUnit(u, "a slide, or an empty picture or content placeholder of one", null);
  if (at === "none") return noArea(index);
  if (op.box !== null || at.placeholder?.piece.placeholder?.type === "pic") return at;
  const holds = (p: Placed): boolean => p.box.w >= LEAST && p.box.h >= LEAST;
  const free = clearOf(w, at, index, holds);
  return "code" in free || holds(free) ? free : crowdedBy(free.box, index, "a picture", LEAST, LEAST);
}

export function planAddPicture(
  w: DeckWork,
  op: AddPicture,
  index: number,
  id: OpId,
): RefusalReason | null {
  const at = placed(w, op, index);
  if ("code" in at) return at;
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
  // PowerPoint puts no picture in a text's own place: the picture stands there by its box.
  const ph = held?.placeholder != null && TYPES.includes(held.placeholder.type) ? held.placeholder : null;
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
