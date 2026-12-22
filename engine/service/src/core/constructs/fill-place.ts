// fill_place resolved: the form field a line shows at that place of its block, a content control's
// ⟦control "…"⟧ or an older form field's token, whether or not it has a name, and whatever others share its tag.
import type { FillPlace, OpId } from "@agentic-office/types";
import { removes } from "../revisions/read/shape.ts";
import {
  found,
  locateTarget,
  notEditable,
  refuse,
  type Context,
  type Found,
} from "../ops/targets.ts";
import type { Piece } from "../wml/index.ts";
import { itemOf, type FillItem, type FillPlan } from "./fill.ts";
import { isOlder, resolveOlder, type FieldPiece } from "./older.ts";
import { issue, namedOf } from "./words.ts";

type FormPiece = Extract<Piece, { k: "control" }> | FieldPiece;

/** The form fields these pieces show with their words, in reading order; a control inside another is its words. */
export function fillablesIn(pieces: readonly Piece[]): FormPiece[] {
  return pieces.flatMap((p): FormPiece[] => {
    if (p.k === "link") return fillablesIn(p.children);
    if (p.k === "control") return removes(p.revs) || p.props.box !== null ? [] : [p];
    return p.k === "field" && isOlder(p) ? [p] : [];
  });
}

export function resolveFillPlace(
  c: Context,
  op: FillPlace,
  index: number,
  id: OpId,
): Found<FillPlan> {
  const path = `ops[${index}]`;
  const located = locateTarget(c, op.anchor);
  if (!located.ok) return located;
  const target = located.value;
  const { block } = target;
  const para = block.source.k === "p" ? block.source.para : null;
  const n = namedOf(c, target);
  const fields = para === null ? [] : fillablesIn(para.pieces);
  const field = fields[op.place - 1];
  if (para === null || n === undefined || field === undefined)
    return refuse(
      issue(
        `${path}.place`,
        `{${op.anchor}} holds ${fields.length} form field${fields.length === 1 ? "" : "s"}`,
        fields.length === 0 ? "the anchor of a line that shows one" : `1 to ${fields.length}`,
      ),
    );
  const plan = (item: Found<FillItem>, name: string): Found<FillPlan> =>
    item.ok ? found({ k: "fill", index, op: id, notes: [], name, items: [item.value] }) : item;
  if (field.k === "field") {
    const stop = notEditable(c, target);
    return stop !== null
      ? refuse(stop)
      : plan(resolveOlder(c, { target, n, para }, field, op.text, path), "");
  }
  const at = c.bound.at.get(op.anchor);
  const name = field.props.title ?? field.props.tag ?? "";
  const slot = {
    anchor: op.anchor,
    story: at?.story ?? -1,
    block: at?.block ?? -1,
    by: "control",
    where: "inline",
    name,
    para,
    control: field,
  } as const;
  return plan(itemOf(c, slot, { op: "fill_slot", by: "control", name, text: op.text }, path), name);
}
