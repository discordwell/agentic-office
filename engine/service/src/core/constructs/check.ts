// set_check resolved: the block's check boxes in reading order, a content control's (inline, or a block one read as
// its paragraph's) and a form field's, and the one the op names. A tick is not a revision, as Word does not track
// one; the checks take it as a declared construct write of the block.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { OpId, SetCheck } from "@agentic-office/types";
import {
  found,
  notEditable,
  refuse,
  type Context,
  type Found,
  type Target,
} from "../ops/targets.ts";
import type { Named, Piece, WPara } from "../wml/index.ts";
import { issue, namedOf } from "./words.ts";

/** A content control or a form field that is a check box. */
export type BoxPiece = Extract<Piece, { k: "control" | "field" }>;

/** The check boxes among these pieces, in reading order. */
export function boxesIn(pieces: readonly Piece[]): BoxPiece[] {
  const out: BoxPiece[] = [];
  for (const p of pieces) {
    if ((p.k === "control" && p.props.box !== null) || (p.k === "field" && p.box !== undefined))
      out.push(p);
    else if (p.k === "control" || p.k === "link") out.push(...boxesIn(p.children));
    else if (p.k === "field") out.push(...boxesIn(p.result));
  }
  return out;
}

/** A box's state: a control's w14:checked, a form field's w:checked or w:default. */
export const boxChecked = (b: BoxPiece): boolean =>
  b.k === "field" ? b.box === true : b.props.box?.checked === true;

export interface CheckPlan {
  readonly k: "check";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly target: Target;
  readonly n: Named;
  readonly para: WPara;
  readonly box: BoxPiece;
  readonly checked: boolean;
}

export function resolveCheck(c: Context, op: SetCheck, index: number, id: OpId): Found<CheckPlan> {
  const at = c.bound.at.get(op.anchor);
  const story = at === undefined ? undefined : c.bound.stories[at.story];
  const block = at === undefined ? undefined : story?.story.blocks[at.block];
  if (at === undefined || story === undefined || block === undefined)
    return refuse(
      issue(`ops[${index}].anchor`, `{${op.anchor}} is not a block`, "a block's anchor"),
    );
  const t: Target = { anchor: op.anchor, story, index: at.block, block };
  const closed = notEditable(c, t);
  if (closed !== null) return refuse(closed);
  const para = block.source.k === "p" ? block.source.para : null;
  const n = namedOf(c, t);
  const boxes = para === null ? [] : boxesIn(para.pieces);
  const box = boxes[op.box - 1];
  if (para === null || n === undefined || box === undefined)
    return refuse(
      issue(
        `ops[${index}].box`,
        `{${op.anchor}} holds ${boxes.length} check box${boxes.length === 1 ? "" : "es"}`,
        boxes.length === 0
          ? "the anchor of a block that holds a check box"
          : `1 to ${boxes.length}`,
      ),
    );
  return found({
    k: "check",
    index,
    op: id,
    notes: [],
    target: t,
    n,
    para,
    box,
    checked: op.checked,
  });
}
