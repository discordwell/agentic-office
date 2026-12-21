// add_picture: a file of the session on a slide at its own aspect, fitted inside and centred in the empty picture
// or content placeholder it takes the place of (its p:ph kept, as PowerPoint fills one), or in the box sent, or the
// master's content area. PNG, JPEG and GIF read from the header, under 25 MB; the deck's media part with the same
// bytes is reused, else /ppt/media/imageN.ext with N above every number in use there.
import { digest } from "@agentic-office/crypto/keyless";
import type { RefusalReason } from "@agentic-office/contracts";
import type { AddPicture, Box, Emu, OpId, PartName } from "@agentic-office/types";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { nextPartName } from "../opc/edits.ts";
import { packageParts, partBytes } from "../opc/index.ts";
import { pixelSize } from "../pml/image-size.ts";
import { A, P, R } from "../pml/xml.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { placeOf } from "./content-area.ts";
import { deletePiece } from "./delete.ts";
import { relType } from "./parts.ts";
import { wrongUnit } from "./target.ts";
import { unitAt } from "./units.ts";
import type { DeckWork } from "./work.ts";

const MAX_BYTES = 25 * 1024 * 1024;
const TYPES: readonly string[] = ["pic", "obj"];

function formatOf(b: Uint8Array): { ext: string; type: string } | null {
  if (b[0] === 0x89 && b[1] === 0x50) return { ext: "png", type: "image/png" };
  if (b[0] === 0xff && b[1] === 0xd8) return { ext: "jpeg", type: "image/jpeg" };
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return { ext: "gif", type: "image/gif" };
  return null;
}
const sha = (b: Uint8Array): string => digest("sha256", b);

/** The media part that holds these bytes already, or a new one taken for them. */
function mediaFor(w: DeckWork, bytes: Uint8Array, ext: string, type: string): PartName {
  const hash = sha(bytes);
  for (const p of packageParts(w.state.doc)) {
    if (!p.name.startsWith("/ppt/media/")) continue;
    const b = partBytes(w.state.doc, p.name);
    if (b !== undefined && b.ok && sha(b.bytes) === hash) return p.name;
  }
  const used = [...w.ctx.usedParts, ...packageParts(w.state.doc).map((p) => p.name)].map((n) =>
    n.replace(/\.[^./]+$/u, `.${ext}`),
  );
  const part = nextPartName(w.state.doc, "/ppt/media/", "image", ext, used);
  w.plan.copy(part, bytes, type);
  return part;
}

/** The image's box inside `box`: as large as fits at its aspect, centred. */
function fitted(box: Box, px: { w: number; h: number }): Box {
  const ia = px.w / px.h;
  const wide = ia > box.w / box.h;
  const w = wide ? box.w : box.h * ia;
  const h = wide ? box.w / ia : box.h;
  return {
    x: Math.round(box.x + (box.w - w) / 2) as Emu,
    y: Math.round(box.y + (box.h - h) / 2) as Emu,
    w: Math.round(w) as Emu,
    h: Math.round(h) as Emu,
  };
}

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

interface Image {
  readonly name: string;
  readonly bytes: Uint8Array;
  readonly ext: string;
  readonly type: string;
  readonly px: NonNullable<ReturnType<typeof pixelSize>>;
}

/** The session file the op names, read as an image, or why it cannot be. */
function imageOf(w: DeckWork, op: AddPicture): Image | RefusalReason {
  const files = [...(w.ctx.images?.values() ?? [])].map((i) => i.name);
  const got = w.ctx.images?.get(op.image);
  const refuse = (why: "not_found" | "format" | "too_large" | "svg"): RefusalReason => ({
    code: "image_unreadable",
    image: got?.name ?? op.image,
    why,
    files,
  });
  if (got === undefined) return refuse("not_found");
  if (got.bytes.length > MAX_BYTES) return refuse("too_large");
  const format = formatOf(got.bytes);
  const px = pixelSize(got.bytes);
  if (format === null || px === null || px.w === 0 || px.h === 0) return refuse("format");
  return { name: got.name, bytes: got.bytes, ...format, px };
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
  const img = imageOf(w, op);
  if ("code" in img) return img;
  const part = at.slide.slide.part;
  const t = w.plan.tokens(part);
  const p = prefixFor(t, P);
  const a = prefixFor(t, A);
  const rp = prefixFor(t, R);
  if (p === null || a === null || rp === null) return fault(`prefixes of ${part}`);
  if (at.placeholder !== null) {
    const gone = deletePiece(w, at.placeholder, index, id, !at.ph);
    if (gone !== null) return gone;
  }
  const media = mediaFor(w, img.bytes, img.ext, img.type);
  const rel = w.plan.relate(part, relType("image"), { part: media });
  const box = fitted(at.box, img.px);
  const shapeId = w.shapeIds.next(part, t);
  const ph = at.ph ? (at.placeholder?.piece.placeholder ?? null) : null;
  const phXml =
    ph === null ? "" : `<${p}:ph${ph.type === "obj" ? "" : ` type="${ph.type}"`} idx="${ph.idx}"/>`;
  const xml =
    `<${p}:pic><${p}:nvPicPr><${p}:cNvPr id="${shapeId}" name="Picture ${shapeId - 1}" descr="${escapeAttribute(op.alt)}"/>` +
    `<${p}:cNvPicPr><${a}:picLocks noChangeAspect="1"/></${p}:cNvPicPr><${p}:nvPr>${phXml}</${p}:nvPr></${p}:nvPicPr>` +
    `<${p}:blipFill><${a}:blip ${rp}:embed="${rel}"/><${a}:stretch><${a}:fillRect/></${a}:stretch></${p}:blipFill>` +
    `<${p}:spPr><${a}:xfrm><${a}:off x="${box.x}" y="${box.y}"/><${a}:ext cx="${box.w}" cy="${box.h}"/></${a}:xfrm>` +
    `<${a}:prstGeom prst="rect"><${a}:avLst/></${a}:prstGeom></${p}:spPr></${p}:pic>`;
  const anchor = w.mint(id);
  w.pieces.push({ op: id, slide: at.slide.slide, xml, anchor, paragraphs: [], id: shapeId });
  const slide = w.slideNumber(at.slide.slide);
  const what = `picture "${img.name}", ${img.px.w} × ${img.px.h} px at its own aspect ${at.where}`;
  w.facts.made.push({
    op: id,
    anchor,
    kind: "piece",
    slide,
    label: `picture "Picture ${shapeId - 1}"`,
    from: null,
  });
  w.declare({ op: id, anchor, kind: "piece", text: null, box });
  w.facts.pieces.push({ op: id, anchor, before: null, after: box, what });
  return null;
}
