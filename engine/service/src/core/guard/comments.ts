// The effect guard's comment half: each block lists exactly the comments it listed before, plus the ones the batch
// declares on it, less the threads it declares deleted, with the done flags the batch declares. A writer that puts a marker on another block, or a done
// flag on another thread, is caught here before the draft moves.
import type { EffectDiff, OpEffect } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { BoundDoc } from "../anchors/bind.ts";
import {
  listedSets,
  listedUnder,
  movable,
  PENDING,
  rootOf,
  struckMarks,
  threadOf,
  withReplies,
} from "../comments/threads.ts";

/**
 * The comments the guard does not place: those threads.ts `movable` names, and those a decision took with their mark
 * (an accepted deletion or a rejected insertion held it), whose own paragraphs it declares deleted (ops/apply.ts
 * takenComments, ops/review.ts). A comment whose mark no pending change held stays placed, so one a decision loses is
 * caught.
 */
function loosed(bound: BoundDoc, left: ReadonlySet<AnchorId>): Set<string> {
  const out = movable(bound, left);
  const taken = new Set<number>();
  for (const s of bound.stories.filter((x) => x.story.scope === "cmt"))
    s.story.blocks.forEach((b, i) => {
      const anchor = s.anchors[i];
      if (b.source.k === "p" && anchor !== undefined && left.has(anchor))
        taken.add(b.source.para.at);
    });
  const struck = struckMarks(bound.view.wdoc, PENDING);
  for (const c of bound.view.wdoc.comments.values())
    if (struck.has(c.id) && c.blocks.some((p) => taken.has(p.at))) out.add(c.id);
  return out;
}

function expected(
  before: BoundDoc,
  after: BoundDoc,
  effect: OpEffect,
  loose: ReadonlySet<string>,
): Map<AnchorId, string> {
  const wdoc = before.view.wdoc;
  const on = listedUnder(before);
  for (const id of loose) on.delete(id);
  const done = new Map([...wdoc.comments.values()].map((c) => [c.id, c.resolved]));
  const settled = (c: OpEffect["comments"][number]): boolean => c.action === "resolve" || c.action === "reopen";
  const resolving = new Map(effect.comments.filter(settled).map((c) => [c.id, c.action === "resolve"]));
  for (const c of effect.comments) {
    if (c.action === "reword") continue;
    if (settled(c)) {
      for (const x of threadOf(wdoc, c.id)) done.set(x.id, c.action === "resolve");
      continue;
    }
    if (c.action === "delete") {
      for (const x of withReplies(wdoc, c.id)) on.delete(x.id);
      continue;
    }
    on.set(c.id, c.on);
    const root = c.action === "reply" ? rootOf(after.view.wdoc, c.id) : c.id;
    const resolved = resolving.get(root) ?? wdoc.comments.get(root)?.resolved === true;
    done.set(c.id, c.action === "reply" && resolved);
  }
  const out = new Map<AnchorId, string[]>();
  for (const [id, anchor] of on)
    out.set(anchor, [...(out.get(anchor) ?? []), `${id}${done.get(id) === true ? "+" : ""}`]);
  return new Map([...out].map(([a, ids]) => [a, ids.sort().join(" ")]));
}

/**
 * `deleted`: the blocks the effect deletes and those under them, a row's cells and their paragraphs, a table's rows. A
 * deleted block's comments stay in the file with their range, listed under no block, or, where the deletion is
 * tracked, under the block that lists it (projection/flatten.ts).
 */
export function commentDiffs(
  before: BoundDoc,
  after: BoundDoc,
  effect: OpEffect,
  deleted: ReadonlySet<AnchorId>,
): EffectDiff[] {
  const emptied = effect.changed.flatMap((c) => (c.after === "" ? [c.anchor] : []));
  const loose = loosed(before, new Set([...deleted, ...emptied]));
  const want = expected(before, after, effect, loose);
  const declared = new Set(effect.comments.map((c) => c.on));
  const got = listedSets(after, (id) => !loose.has(id));
  const out: EffectDiff[] = [];
  for (const anchor of new Set([...want.keys(), ...got.keys()])) {
    if (deleted.has(anchor) && !got.has(anchor)) continue;
    const w = want.get(anchor) ?? "";
    const g = got.get(anchor) ?? "";
    if (w === g) continue;
    out.push({
      anchor,
      what: declared.has(anchor) ? "changed_text_differs" : "untouched_block_differs",
      detail: `lists comments [${g}], not [${w}]`,
    });
  }
  return out;
}
