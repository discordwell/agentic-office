// set_equation resolved: the block's equations in reading order, the one the op names, and the new text of each of
// its runs from the line's form (contracts marks/equation.ts). An equation inside another author's pending change
// whole, or one the form cannot show, is refused: no insertion of ours can close around part of an m:oMath. One in the
// turn's own insertion is rewritten in place. Pending changes inside it are its runs' (write-equation.ts); a save that
// tracks nothing may not change words of another author's insertion among them.
import type { ReceiptNote } from "@agentic-office/contracts";
import { equationEdit, type EquationWhy } from "@agentic-office/contracts/marks";
import type { OpId, SetEquation } from "@agentic-office/types";
import { removes } from "../revisions/read/shape.ts";
import {
  found,
  notEditable,
  ownBy,
  refuse,
  type Context,
  type Found,
  type Target,
} from "../ops/targets.ts";
import { mathParts, type MathPart } from "../wml/math.ts";
import type { Named, ObjectPiece, Piece, WPara } from "../wml/index.ts";
import { issue, namedOf } from "./words.ts";

/** The equations a line shows among these pieces, in reading order: none a pending deletion takes. */
export function equationsIn(pieces: readonly Piece[]): ObjectPiece[] {
  return pieces.flatMap((p) => {
    if (p.k === "link") return equationsIn(p.children);
    return p.k === "object" && p.label.startsWith("equation") && !removes(p.revs) ? [p] : [];
  });
}

export interface EquationPlan {
  readonly k: "equation";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly target: Target;
  readonly n: Named;
  readonly para: WPara;
  readonly piece: ObjectPiece;
  readonly parts: readonly MathPart[];
  readonly texts: readonly string[];
  /** In the turn's own insertion: rewritten in place in either mode. */
  readonly own: boolean;
}

/** What a refused form changed, as the folder's refusal says it (diff/problems.ts equationRefused). */
export const EQUATION_WHY: Readonly<Record<EquationWhy, string>> = {
  sign: "it changes a sign of the equation's structure",
  new_sign: "it types a new fraction, script or root",
  between: "it puts words between two signs, where the equation has no run",
  emptied: "it empties a part of a fraction, a script or the equation",
};

export function resolveEquation(
  c: Context,
  op: SetEquation,
  index: number,
  id: OpId,
  tracked: boolean,
): Found<EquationPlan> {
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
  const all = para === null ? [] : equationsIn(para.pieces);
  const piece = all[op.equation - 1];
  if (para === null || n === undefined || piece === undefined)
    return refuse(
      issue(
        `ops[${index}].equation`,
        `{${op.anchor}} holds ${all.length} equation${all.length === 1 ? "" : "s"}`,
        all.length === 0 ? "the anchor of a block that holds an equation" : `1 to ${all.length}`,
      ),
    );
  const own = ownBy(c.stamp);
  const mine = piece.revs.length > 0 && piece.revs.every((r) => r.kind === "ins" && own(r));
  const parts = mathParts(n, piece.el);
  if (parts === null || (piece.revs.length > 0 && !mine))
    return refuse(
      issue(
        `ops[${index}].equation`,
        parts === null
          ? "the equation has no linear form a line can change"
          : "the equation is in another author's pending change",
        "an equation the line shows in its linear form, outside a pending change",
      ),
    );
  const edit = equationEdit(parts, op.text);
  if (!edit.ok)
    return refuse(
      issue(
        `ops[${index}].text`,
        EQUATION_WHY[edit.why],
        "the equation's form with only figures, symbols and words changed",
      ),
    );
  // Untracked, new words in their insertion would change their change, which the save's own check forbids.
  const theirs = parts.some(
    (p, k) => (edit.texts[k] ?? p.text) !== p.text && p.revs.some((r) => !own(r)),
  );
  if (theirs && !tracked)
    return refuse(
      issue(
        `ops[${index}].text`,
        "it changes words of another author's pending insertion, which a save that tracks nothing would alter",
        "a save with --track, or that change accepted or rejected first",
      ),
    );
  return found({
    k: "equation",
    index,
    op: id,
    notes: [],
    target: t,
    n,
    para,
    piece,
    parts,
    texts: edit.texts,
    own: mine,
  });
}
