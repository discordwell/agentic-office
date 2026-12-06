// A copy placed at its own box (place `copy`): one target, a piece or a group member, copied whole under a new id
// into the same parent at the box the op gives, holding the op's text in the look of its first paragraph, or its own
// words. Nothing else moves, so a new column of a drawn plan lands where it is written. The target is only read, so
// a move of it in the same batch does not clash. Guards: on the slide, inside its group.
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId, PlaceOp } from "@agentic-office/types";
import { inches } from "@agentic-office/types";
import { forward, placedAt, sizedTo, type Placed } from "./frame.ts";
import type { Item } from "./place.ts";
import { copyGuards } from "./place-guards.ts";
import { addCopy, newTexts, uncopiable, type Copy } from "./row-copy.ts";
import type { LookWork } from "./work.ts";

const invalid = (
  index: number,
  field: string,
  problem: string,
  expected: string,
): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${field}`, problem, expected, didYouMean: null }],
});

export function planCopy(
  w: LookWork,
  op: PlaceOp,
  copy: NonNullable<PlaceOp["copy"]>,
  targets: readonly Item[],
  index: number,
  id: OpId,
): RefusalReason | null {
  if ([op.move, op.size, op.align, op.distribute, op.order, op.row].some((a) => a !== undefined))
    return invalid(index, "copy", "copy with another step", "copy alone");
  const src = targets[0];
  if (src === undefined || targets.length > 1)
    return invalid(index, "targets", `${targets.length} targets`, "one piece to copy");
  const why = uncopiable(src.u.piece);
  if (why !== null)
    return invalid(
      index,
      "targets",
      `{${src.u.anchor}} is ${why}`,
      "a shape, text box, picture or line",
    );
  const texts = newTexts(copy.text === null ? [] : [copy.text], index);
  if (!Array.isArray(texts)) return texts;
  if (texts.length > 0 && (src.u.piece.text?.paragraphs.length ?? 0) === 0)
    return invalid(
      index,
      "copy.text",
      `{${src.u.anchor}} holds no text`,
      "a piece that holds text",
    );
  const sized: Placed = { ...src.placed, own: sizedTo(src.placed, copy.w, copy.h) };
  const placed: Placed = { own: placedAt(sized, copy.x, copy.y), groups: src.placed.groups };
  const guard = copyGuards(w, src, placed);
  if (guard !== null) return guard;
  const c: Copy = { of: src, text: texts[0] ?? null, placed };
  addCopy(w, c, id, src.u.anchor);
  const b = forward(placed);
  w.facts.said.push(
    `a copy of {${src.u.anchor}} at x ${inches(b.x)} y ${inches(b.y)} w ${inches(b.w)} h ${inches(b.h)} in; nothing else moved`,
  );
  return null;
}
