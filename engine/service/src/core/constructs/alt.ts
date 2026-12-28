// set_alt resolved: the block's pictures whose tokens show alt text, in reading order, or the floating one a line of
// its own shows, and the one the op names. An alt text is not a revision, as Word does not track one; the checks take
// it as a declared construct write of the block.
import type { ReceiptNote } from "@agentic-office/contracts";
import { askedAlt } from "@agentic-office/contracts/marks";
import type { OpId, SetAlt } from "@agentic-office/types";
import {
  found,
  notEditable,
  refuse,
  type Context,
  type Found,
  type Target,
} from "../ops/targets.ts";
import type { ViewSource } from "../projection/model.ts";
import { shutBox } from "../projection/policy.ts";
import { removes } from "../revisions/read/shape.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import { placesOf, type Named, type ObjectPiece, type Piece, type WPara } from "../wml/index.ts";
import { issue, namedOf } from "./words.ts";

/** A picture that shows alt text, "" for none. */
export type PicturePiece = ObjectPiece & { readonly alt: string };

const isPicture = (p: Piece): p is PicturePiece => p.k === "object" && p.alt !== null;

/** The pictures these pieces show in the text, in reading order; not one inside a field's or a control's words. */
export function picturesIn(pieces: readonly Piece[]): PicturePiece[] {
  return pieces.flatMap((p) =>
    p.k === "link"
      ? picturesIn(p.children)
      : isPicture(p) && p.construct === "drawing.inline" && !removes(p.revs)
        ? [p]
        : [],
  );
}

const DRAWN = ["w:drawing", "w:pict", "w:object"];
/** Whether a part draws anything: where it does not, no block of it needs a look for pictures. */
export const drawsAny = (n: Named): boolean => DRAWN.some((name) => placesOf(n, name).length > 0);

/** A block's pictures: those its text shows, or itself. */
export function picturesOf(source: ViewSource): PicturePiece[] {
  if (source.k === "p") return picturesIn(source.para.pieces);
  return source.k === "object" && isPicture(source.piece) ? [source.piece] : [];
}

export interface AltPlan {
  readonly k: "alt";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly target: Target;
  readonly n: Named;
  /** The paragraph whose text shows the picture; null where the picture has a line of its own. */
  readonly para: WPara | null;
  readonly picture: PicturePiece;
  /** Which of the block's pictures it is, from 1. */
  readonly nth: number;
  readonly alt: string;
}

export function resolveAlt(c: Context, op: SetAlt, index: number, id: OpId): Found<AltPlan> {
  const at = c.bound.at.get(op.anchor);
  const story = at === undefined ? undefined : c.bound.stories[at.story];
  const block = at === undefined ? undefined : story?.story.blocks[at.block];
  if (at === undefined || story === undefined || block === undefined)
    return refuse(
      issue(`ops[${index}].anchor`, `{${op.anchor}} is not a block`, "a block's anchor"),
    );
  const t: Target = { anchor: op.anchor, story, index: at.block, block };
  // A header or footer that holds a drawing alone, as a letterhead, is closed to edits of its words, not to this.
  const own = (block.source.k === "object" || story.story.lock === "letterhead") && !shutBox(story.story, c.parts);
  const closed = own ? unsafeShape(c.state, op.anchor) : notEditable(c, t);
  if (closed !== null) return refuse(closed);
  const n = namedOf(c, t);
  const pictures = picturesOf(block.source);
  const picture = pictures[op.picture - 1];
  if (n === undefined || picture === undefined)
    return refuse(
      issue(
        `ops[${index}].picture`,
        `{${op.anchor}} shows ${pictures.length} picture${pictures.length === 1 ? "" : "s"}`,
        pictures.length === 0 ? "the anchor of a block that shows a picture" : `1 to ${pictures.length}`,
      ),
    );
  const alt = askedAlt(picture.alt, op.text.trim());
  if (alt === picture.alt) return refuse({ code: "no_change", index, why: "same_text" });
  const para = block.source.k === "p" ? block.source.para : null;
  return found({ k: "alt", index, op: id, notes: [], target: t, n, para, picture, nth: op.picture, alt });
}
