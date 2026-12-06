// doc.fill's wire input as the core's operations: each name fills the content controls whose w:tag it is, else
// the MERGEFIELDs of that name, else every {{name}} tag, which becomes a replace_text of the tag's words. A name
// with no slot is slot_not_found, the fillable names nearest first.
import type { DocState, FillInput, FillItem, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { bindAnchors } from "../../core/anchors/bind.ts";
import { nearestSlots, slotsOf, type Slot } from "../../core/constructs/slots.ts";
import { viewOf } from "../../core/projection/view.ts";

export type Filled =
  | { readonly ok: true; readonly ops: DocOp[]; readonly path: (core: string) => string }
  | { readonly ok: false; readonly reason: RefusalReason };

const issue = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/**
 * A tag's replace_text: the tag's own words in its block, and which of their occurrences there it is when they occur
 * more than once. An occurrence the block does not need would come back as a repair of a field the caller never sent.
 */
function tagOp(slot: Extract<Slot, { by: "tag" }>, text: string, value: string): DocOp {
  const words = text.slice(slot.from, slot.to);
  let occurrence = 1;
  for (let at = text.indexOf(words); at >= 0 && at < slot.from; at = text.indexOf(words, at + 1))
    occurrence++;
  const once = occurrence === 1 && text.indexOf(words, slot.from + 1) < 0;
  return {
    op: "replace_text",
    anchor: slot.anchor,
    expect: words,
    replace: value,
    ...(once ? {} : { occurrence }),
    exact: true,
  };
}

function itemOps(
  f: FillItem,
  k: number,
  slots: readonly Slot[],
  textOf: (a: AnchorId) => string,
  anchor: (t: string) => AnchorId,
): DocOp[] | RefusalReason {
  const path = `fills[${k}]`;
  if (f.name.trim() === "") return issue(`${path}.name`, "empty", "a name doc.outline lists");
  const by = (["control", "merge_field", "tag"] as const).find((b) =>
    slots.some((s) => s.by === b && s.name === f.name),
  );
  if (by === undefined)
    return { code: "slot_not_found", name: f.name, candidates: nearestSlots(f.name, slots) };
  if (by !== "tag") {
    const blocks = f.blocks?.map((b) =>
      b.like === undefined ? { text: b.text } : { text: b.text, like: anchor(b.like) },
    );
    return [
      {
        op: "fill_slot",
        by,
        name: f.name,
        ...(f.occurrence === undefined ? {} : { occurrence: f.occurrence }),
        ...(f.text === undefined ? {} : { text: f.text }),
        ...(blocks === undefined ? {} : { blocks }),
      },
    ];
  }
  if (f.text === undefined || f.blocks !== undefined)
    return issue(
      `${path}.text`,
      f.text === undefined ? "missing" : "a {{tag}} takes text, not blocks",
      "text: the value",
    );
  const tags = slots.filter(
    (s): s is Extract<Slot, { by: "tag" }> => s.by === "tag" && s.name === f.name,
  );
  const picked = f.occurrence === undefined ? tags : tags.slice(f.occurrence - 1, f.occurrence);
  if (picked.length === 0)
    return issue(
      `${path}.occurrence`,
      `"${f.name}" has ${tags.length} tags`,
      `1 to ${tags.length}`,
    );
  return picked.map((s) => tagOp(s, textOf(s.anchor), f.text ?? ""));
}

/** A core issue's path, "ops[i].field", as the fill the caller sent: a tag's replace_text replaces with its text. */
function fillPath(items: readonly number[], core: string): string {
  return core.replace(/^ops\[(\d+)\](\.replace\b)?/u, (whole, i: string, replace?: string) => {
    const k = items[Number(i)];
    return k === undefined ? whole : `fills[${k}]${replace === undefined ? "" : ".text"}`;
  });
}

/**
 * The fills as ops on the draft, in item order, with the path of an op's field as the caller sent it; the first
 * refusal otherwise.
 */
export function fillOps(
  state: DocState,
  input: FillInput,
  anchor: (t: string) => AnchorId,
): Filled {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const slots = slotsOf(bound);
  const texts = new Map<AnchorId, string>();
  bound.stories.forEach((s) =>
    s.story.blocks.forEach((b, i) => {
      const a = s.anchors[i];
      if (a !== undefined && b.body.k === "text") texts.set(a, b.body.text);
    }),
  );
  const ops: DocOp[] = [];
  const items: number[] = [];
  if (input.fills.length === 0)
    return { ok: false, reason: issue("fills", "empty", "at least one fill") };
  for (const [k, f] of input.fills.entries()) {
    const r = itemOps(f, k, slots, (a) => texts.get(a) ?? "", anchor);
    if (!Array.isArray(r)) return { ok: false, reason: r };
    ops.push(...r);
    items.push(...r.map(() => k));
  }
  return { ok: true, ops, path: (core) => fillPath(items, core) };
}
