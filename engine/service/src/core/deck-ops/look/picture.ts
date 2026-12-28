// replace_picture: a picture's image and alt text. The frame keeps its place, its p:nvPicPr, its outline and
// its effects; `fill` crops the image to the frame from the image's own size, the side that overhangs cropped
// equally both ways, `crop` cuts what it names, and `fit` writes a smaller extent centred in the old box with no crop, a lone picture then
// centred across its content area (pieces/aside.ts). An old picture with alt text takes new alt text or "keep",
// never silence; an op's alt "" is the wire's absent alt. The old relationship goes when no other markup of the
// slide names it, and the old image when nothing reaches it. Alt text and a link alone are any piece's: a table's, a
// chart's, a group's or a title's description is its p:cNvPr descr too, and where a click on it leads its a:hlinkClick.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, Box, Emu, OpId, PartName, PictureOp } from "@agentic-office/types";
import { frameOf } from "../../fit/index.ts";
import { partBytes, relationshipsOf } from "../../opc/index.ts";
import { cropWords, fillCrop } from "../../pml/crop.ts";
import type { PieceModel } from "../../pml/index.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { linkProblem, PartLinks } from "../../deck-write/links.ts";
import { relType } from "../../deck-write/parts.ts";
import { wrongUnit } from "../../deck-write/target.ts";
import { unitAt } from "../../deck-write/units.ts";
import { forward, groupsOf, ownOf, placedAt, type Placed } from "./frame.ts";
import { centredX, loneArea } from "../../pieces/aside.ts";
import { pieceLink } from "../../pieces/text.ts";
import { A } from "../../pml/xml.ts";
import { captionsFollow } from "./caption.ts";
import { across } from "./place-write.ts";
import { readImage, sha, type Image } from "./media.ts";
import { pieceTarget, type PieceUnit } from "./targets.ts";
import type { LookWork, PieceEdit } from "./work.ts";
import { pieceLinkXml } from "./write-pieces.ts";

type Target = PictureOp["targets"][number];

/** Whether the target gives the picture another image, a file's or that of another picture of the deck. */
const isNew = (t: Target): boolean => t.image !== null || t.from !== undefined;

interface Fitted {
  readonly own: Placed["own"];
  /** The content area a lone picture was centred across. */
  readonly centred: Box | null;
}

/** The own values of a frame fitted to an image's aspect, centred in its old box, then a lone one in its area. */
function fitted(w: LookWork, u: PieceUnit, p: Placed, image: { w: number; h: number }): Fitted {
  const [box, frame] = [forward(p), frameOf(u.slide, u.path, u.piece)];
  // What of the frame's width or of its height the whole image fills: the frame's own sides, whatever its turn.
  const part = (image.w * frame.h) / (image.h * frame.w);
  const cx = Math.round(p.own.cx * Math.min(part, 1)) as Emu;
  const cy = Math.round(p.own.cy / Math.max(part, 1)) as Emu;
  const sized: Placed = { own: { ...p.own, cx, cy }, groups: p.groups };
  const is = forward(sized);
  const y = Math.round(box.y + (box.h - is.h) / 2);
  const own = placedAt(sized, Math.round(box.x + (box.w - is.w) / 2), y);
  const at = u.path.length === 1 ? forward({ own, groups: p.groups }) : null;
  const area = at === null ? null : loneArea(w.state.deck, u.slide, u.path[0] ?? -1, at);
  const x = area === null || at === null ? null : centredX(area, at.w);
  // Said only when it moves the picture: one fitted in a box already centred there sits where it was drawn.
  if (x === null || at === null || Math.abs(x - at.x) < 2) return { own, centred: null };
  return { own: placedAt(sized, x, y), centred: area };
}

/** The target's piece: a picture, or for alt text or a link alone any piece, such as a table, a chart or a title. */
function pictureOf(
  w: LookWork,
  t: Target,
): { ok: true; u: PieceUnit } | { ok: false; reason: RefusalReason } {
  const altOnly = !isNew(t) && t.aspect === undefined && t.crop === undefined && t.name === undefined;
  const r = pieceTarget(w, t, altOnly ? "a piece" : "a picture", null, null);
  if (!r.ok) return r;
  const u = r.value;
  if (altOnly && u.piece.kind !== "picture") return { ok: true, u };
  if (u.piece.kind !== "picture" || u.piece.picture === null)
    return { ok: false, reason: wrongUnit(u, "a picture", null) };
  if (u.piece.picture.linked)
    return {
      ok: false,
      reason: {
        code: "image_unreadable",
        image: u.piece.picture.rel,
        why: "linked",
        files: [...w.ctx.images.values()].map((i) => i.name),
      },
    };
  return { ok: true, u };
}

/** The relationship id the slide names the image by: one it has to that part, else a new one. */
function relFor(w: LookWork, u: PieceUnit, part: PartName): string {
  const have = relationshipsOf(w.state.doc, u.slide.part).find(
    (r) => r.part === part && r.type === relType("image"),
  );
  return have?.id ?? w.d.plan.relate(u.slide.part, relType("image"), { part });
}

/**
 * The picture it holds drawn again at its own aspect: "fit" takes off any crop and fits the frame to the whole
 * image, centred in its old box; "fill" keeps the frame and crops the image to it.
 */
function atOwnAspect(
  w: LookWork,
  u: PieceUnit,
  aspect: "fit" | "fill",
):
  | {
      blip: NonNullable<PieceEdit["blip"]>;
      xfrm: Exclude<PieceEdit["xfrm"], "remove" | undefined> | null;
      box: PieceUnit["piece"]["box"];
      centred: Box | null;
    }
  | RefusalReason {
  const pic = u.piece.picture;
  const px = pic?.pixels ?? null;
  const groups = groupsOf(u.slide, u.path);
  const own = ownOf(u.piece, groups);
  if (pic === null || px === null || own === null)
    return { code: "image_unreadable", image: u.piece.name, why: "format", files: [] };
  const placed: Placed = { own, groups };
  if (aspect === "fill")
    return {
      blip: { embed: pic.rel, crop: fillCrop(frameOf(u.slide, u.path, u.piece), px) },
      xfrm: null,
      box: u.piece.box,
      centred: null,
    };
  const { own: next, centred } = fitted(w, u, placed, px);
  return {
    blip: { embed: pic.rel, crop: null },
    xfrm: { x: next.x, y: next.y, cx: next.cx, cy: next.cy },
    box: forward({ own: next, groups }),
    centred,
  };
}

type Drawn = Pick<Image, "part" | "pixels" | "digest">;

/** The image the picture at `anchor` shows as the deck stands, whichever pictures the save gives another. */
function imageAt(w: LookWork, anchor: AnchorId): { ok: true; image: Drawn } | { ok: false; reason: RefusalReason } {
  const r = unitAt(w.d.bound, anchor);
  if (!r.ok) return r;
  const held = r.value.kind === "piece" || r.value.kind === "member" ? r.value.piece.picture : null;
  const bytes = held?.media == null ? undefined : partBytes(w.state.doc, held.media);
  if (held?.media == null || held.pixels === null || bytes?.ok !== true)
    return { ok: false, reason: wrongUnit(r.value, "a picture whose image is in the file", null) };
  return { ok: true, image: { part: held.media, pixels: held.pixels, digest: sha(bytes.bytes) } };
}

/** A new image in the frame, fitted to it or cropped to fill it as `fit` says, and the box it then fills. */
function replaced(
  w: LookWork,
  u: PieceUnit,
  t: Target,
  e: PieceEdit,
  img: ReturnType<typeof imageAt>,
): Redrawn | RefusalReason {
  if (!img.ok) return img.reason;
  const groups = groupsOf(u.slide, u.path);
  const own = ownOf(u.piece, groups);
  if (own === null) return { code: "image_unreadable", image: u.piece.name, why: "format", files: [] };
  const placed: Placed = { own, groups };
  e.blip = {
    embed: relFor(w, u, img.image.part),
    crop: t.crop ?? (t.fit === "fill" ? fillCrop(frameOf(u.slide, u.path, u.piece), img.image.pixels) : null),
  };
  if (t.fit !== "fit") return { box: u.piece.box, digest: img.image.digest, centred: null };
  const { own: next, centred } = fitted(w, u, placed, img.image.pixels);
  e.xfrm = { x: next.x, y: next.y, cx: next.cx, cy: next.cy };
  return { box: forward({ own: next, groups }), digest: img.image.digest, centred };
}

interface Redrawn {
  readonly box: Box;
  readonly digest: string | null;
  readonly centred: Box | null;
}

/** The picture drawn again, with a new image, cropped, or at its own aspect; null when only its alt text changes. */
function redrawn(
  w: LookWork,
  u: PieceUnit,
  t: Target,
  e: PieceEdit,
): Redrawn | RefusalReason | null {
  if (t.image !== null) return replaced(w, u, t, e, readImage(w, t.image));
  if (t.from !== undefined) return replaced(w, u, t, e, imageAt(w, t.from));
  if (t.crop !== undefined && u.piece.picture !== null) {
    e.blip = { embed: u.piece.picture.rel, crop: t.crop };
    return { box: u.piece.box, digest: null, centred: null };
  }
  if (t.aspect === undefined) return null;
  const r = atOwnAspect(w, u, t.aspect);
  if ("code" in r) return r;
  e.blip = r.blip;
  if (r.xfrm !== null) e.xfrm = r.xfrm;
  return { box: r.box, digest: null, centred: r.centred };
}

/** The link the target sends, set on the piece's edit when it leads elsewhere than the piece's; whether it does. */
function linkSet(
  w: LookWork,
  t: Target,
  u: PieceUnit,
  e: PieceEdit,
  path: string,
): boolean | RefusalReason {
  const { part } = u.slide;
  if (t.link === undefined || t.link === (pieceLink(w.state.doc, part, u.piece) ?? ""))
    return false;
  if (t.link === "") {
    e.link = null;
    return true;
  }
  const why = linkProblem(w.d, [{ target: t.link }], path);
  if (why !== null) return why;
  const tokens = w.d.plan.tokens(part);
  const a = prefixFor(tokens, A);
  const old = pieceLinkXml(tokens, u.piece.src.token);
  e.link = new PartLinks(w.d, part).to(t.link, old, a === null ? "" : `${a}:`);
  return true;
}

const WHAT = {
  fit: "drawn whole at its own aspect",
  fill: "cropped to fill its frame at its own aspect",
} as const;
function whatOf(t: Target, centred: Box | null): string {
  const what =
    isNew(t)
      ? "picture replaced"
      : t.crop !== undefined
        ? (cropWords(t.crop) ?? "crop taken off")
      : t.aspect !== undefined
        ? WHAT[t.aspect]
        : t.link === undefined
          ? "alt text"
          : "link";
  return centred === null ? what : `${what}, centred in its content area${across(centred)}`;
}

/** The alt title the target sends, set on the piece's edit when it changes it; whether it does. */
function titleSet(t: Target, piece: PieceModel, e: PieceEdit): boolean {
  const title = t.altTitle;
  if (title === undefined || title === (piece.altTitle ?? "")) return false;
  e.altTitle = title;
  return true;
}

function onePicture(w: LookWork, t: Target, index: number, id: OpId): RefusalReason | null {
  const r = pictureOf(w, t);
  if (!r.ok) return r.reason;
  const { u } = r;
  const old = u.piece.alt ?? "";
  // A picture drawn again at its own aspect or given a link keeps its image, so its description holds unless one is
  // sent.
  const keeps = !isNew(t) && (t.crop !== undefined || t.aspect !== undefined || t.link !== undefined);
  if (t.alt === "" && old !== "" && !keeps && w.ctx.onlyAsked !== true)
    return { code: "alt_text_needed", anchor: u.anchor, oldAlt: old };
  const alt = t.alt === "keep" || ((keeps || w.ctx.onlyAsked === true) && t.alt === "") ? old : t.alt;
  const clash = w.d.claim(`picture:${u.slide.key}:${u.path.join(".")}`, index, u.anchor);
  if (clash !== null) return clash;
  const e = w.piece(u.slide, u.piece);
  if (alt !== old) e.alt = alt;
  if (t.name !== undefined && t.name !== u.piece.name) e.name = t.name;
  const titled = titleSet(t, u.piece, e);
  const led = linkSet(w, t, u, e, `ops[${index}].targets.link`);
  if (typeof led === "object") return led;
  const got = redrawn(w, u, t, e);
  if (got !== null && "code" in got) return got;
  if (got === null && alt === old && e.name === undefined && !titled && !led)
    return { code: "no_change", index, why: "already_formatted" };
  const drawn: Redrawn = got ?? { box: u.piece.box, digest: null, centred: null };
  w.pictures.push({
    op: id,
    anchor: u.anchor,
    digest: drawn.digest,
    alt,
    ...(titled ? { altTitle: e.altTitle } : {}),
    ...(led ? { link: t.link } : {}),
  });
  w.d.declare({ op: id, anchor: u.anchor, kind: u.kind, text: null, box: drawn.box });
  w.facts.pieces.push({
    op: id,
    anchor: u.anchor,
    before: u.piece.box,
    after: drawn.box,
    what: whatOf(t, drawn.centred),
  });
  w.changed(u.slide, u.anchor);
  captionsFollow(w, u, u.piece.box, drawn.box, { id, index, targets: new Set([u.anchor]) });
  return null;
}

export function planPicture(
  w: LookWork,
  op: PictureOp,
  index: number,
  id: OpId,
): RefusalReason | null {
  if (op.targets.length === 0)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].targets`,
          problem: "empty",
          expected: "one picture or more",
          didYouMean: null,
        },
      ],
    };
  for (const t of op.targets) {
    const r = onePicture(w, t, index, id);
    if (r !== null) return r;
  }
  return null;
}
