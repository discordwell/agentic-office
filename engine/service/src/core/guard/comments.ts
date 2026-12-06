// The effect guard's comment half: each block lists exactly the comments it listed before, plus the ones the batch
// declares on it, less the threads it declares deleted, with the done flags the batch declares. A writer that puts a marker on another block, or a done
// flag on another thread, is caught here before the draft moves.
import type { EffectDiff, OpEffect } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { BoundDoc } from "../anchors/bind.ts";
import { listedSets, listedUnder, rootOf, threadOf } from "../comments/threads.ts";

function expected(before: BoundDoc, after: BoundDoc, effect: OpEffect): Map<AnchorId, string> {
  const wdoc = before.view.wdoc;
  const on = listedUnder(before);
  const done = new Map([...wdoc.comments.values()].map((c) => [c.id, c.resolved]));
  const resolving = new Set(effect.comments.filter((c) => c.action === "resolve").map((c) => c.id));
  for (const c of effect.comments) {
    if (c.action === "resolve") {
      for (const x of threadOf(wdoc, c.id)) done.set(x.id, true);
      continue;
    }
    if (c.action === "delete") {
      for (const x of threadOf(wdoc, c.id)) on.delete(x.id);
      continue;
    }
    on.set(c.id, c.on);
    const root = c.action === "reply" ? rootOf(after.view.wdoc, c.id) : c.id;
    const resolved = wdoc.comments.get(root)?.resolved === true || resolving.has(root);
    done.set(c.id, c.action === "reply" && resolved);
  }
  const out = new Map<AnchorId, string[]>();
  for (const [id, anchor] of on)
    out.set(anchor, [...(out.get(anchor) ?? []), `${id}${done.get(id) === true ? "+" : ""}`]);
  return new Map([...out].map(([a, ids]) => [a, ids.sort().join(" ")]));
}

export function commentDiffs(before: BoundDoc, after: BoundDoc, effect: OpEffect): EffectDiff[] {
  const want = expected(before, after, effect);
  const got = listedSets(after);
  const declared = new Set(effect.comments.map((c) => c.on));
  // A deleted block's comments stay in the file with their range, listed under no block.
  const deleted = new Set(effect.deleted.map((d) => d.anchor));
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
