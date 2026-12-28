// set_picture resolved: the picture the op names, as set_alt names it, and the frame it stands in then. One side of a
// size follows the other. One in the line grows no wider than its text nor higher than its page. Another file's picture goes
// in the same frame, whole; with a size asked as well, the frame takes the new picture's shape.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { OpId, SetChart, SetPicture } from "@agentic-office/types";
import { partBytes, relationshipsOf } from "../opc/index.ts";
import { imageOf, roomAt, type Image } from "../ops/new-picture.ts";
import { found, notEditable, refuse, type Context, type Found, type Target } from "../ops/targets.ts";
import { shutBox } from "../projection/policy.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import { frameOf, imageIdOf, type Frame } from "../wml/frames.ts";
import type { Named, WPara } from "../wml/index.ts";
import { picturesOf, type PicturePiece } from "./alt.ts";
import { issue, namedOf } from "./words.ts";

export interface PicturePlan {
  readonly k: "picture";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly target: Target;
  /** As AltPlan's. */
  readonly para: WPara | null;
  readonly picture: PicturePiece;
  readonly nth: number;
  readonly frame: Frame;
  /** The size it takes, in points. */
  readonly width: number;
  readonly height: number;
  /** The file that takes the place of its own; null where that stays. */
  readonly image: Image | null;
  readonly svg: Uint8Array | null;
}

const same = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((x, i) => x === b[i]);

/** Whether the frame's own file holds these bytes. */
function holds(c: Context, t: Target, n: Named, f: Frame, bytes: Uint8Array): boolean {
  const id = imageIdOf(n, f);
  const part = relationshipsOf(c.state.doc, t.story.story.part).find((r) => r.id === id)?.part;
  const own = part === null || part === undefined ? undefined : partBytes(c.state.doc, part);
  return own?.ok === true && same(own.bytes, bytes);
}

/** The picture an operation names, by its block and its place in it. */
export interface PictureAt {
  readonly target: Target;
  readonly n: Named;
  readonly picture: PicturePiece;
  readonly frame: Frame;
}

export function pictureAt(c: Context, op: SetPicture | SetChart, index: number): Found<PictureAt> {
  const at = c.bound.at.get(op.anchor);
  const story = at === undefined ? undefined : c.bound.stories[at.story];
  const block = at === undefined ? undefined : story?.story.blocks[at.block];
  if (at === undefined || story === undefined || block === undefined)
    return refuse(issue(`ops[${index}].anchor`, `{${op.anchor}} is not a block`, "a block's anchor"));
  const target: Target = { anchor: op.anchor, story, index: at.block, block };
  const own = (block.source.k === "object" || story.story.lock === "letterhead") && !shutBox(story.story, c.parts);
  const closed = own ? unsafeShape(c.state, op.anchor) : notEditable(c, target);
  if (closed !== null) return refuse(closed);
  const n = namedOf(c, target);
  const picture = picturesOf(block.source)[op.picture - 1];
  const frame = n === undefined || picture === undefined ? null : frameOf(n, picture.el);
  if (n === undefined || picture === undefined || frame === null || (frame.width === 0 && frame.height === 0))
    return refuse(issue(`ops[${index}].picture`, `{${op.anchor}} shows no picture ${op.picture} of a size`, "a picture the block shows"));
  return found({ target, n, picture, frame });
}

export function resolvePicture(c: Context, op: SetPicture, index: number, id: OpId): Found<PicturePlan> {
  const at = pictureAt(c, op, index);
  if (!at.ok) return at;
  const { target, n, picture, frame } = at.value;
  const image = op.image === undefined ? null : imageOf(c, op.image);
  if (image?.ok === false) return image;
  if (image !== null && (frame.kind !== "picture" || (frame.k === "vml" && op.svg !== undefined)))
    return refuse(issue(`ops[${index}].image`, "a drawing, which holds no picture's file", "a picture"));
  const svg = op.svg === undefined ? null : (c.images?.get(op.svg) ?? null);
  const file = image === null || (svg === null && holds(c, target, n, frame, image.value.bytes)) ? null : image.value;
  const shape = file ?? frame;
  // The other side of a drawn line, which has one alone, stays.
  const width = op.width ?? (op.height === undefined || shape.height === 0 ? frame.width : (op.height * shape.width) / shape.height);
  const height = op.height ?? (op.width === undefined || shape.width === 0 ? frame.height : (op.width * shape.height) / shape.width);
  const sized = op.width !== undefined || op.height !== undefined;
  const room = picture.construct === "drawing.inline" && sized ? roomAt(c, target, { where: "before", index, at: picture.el }, n) : null;
  // One that stands past the margins already may stay past them.
  const less = room === null ? 1 : Math.min(1, Math.max(room.width, frame.width) / width, Math.max(room.height, frame.height) / height);
  const size = { width: width * less, height: height * less };
  if (file === null && Math.abs(size.width - frame.width) < 0.05 && Math.abs(size.height - frame.height) < 0.05)
    return refuse({ code: "no_change", index, why: "same_text" });
  const { source } = target.block;
  const para = source.k === "p" ? source.para : null;
  return found({ k: "picture", index, op: id, notes: [], target, para, picture, nth: op.picture, frame, ...size, image: file, svg });
}
