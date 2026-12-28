// What no write of a batch may do: change another author's pending change, which only a review decides. Direct, a
// write is its tracked form with its own revisions accepted, and a deletion of words another author inserted is
// written inside their insertion, so accepting it takes their words: the batch is refused instead, naming their
// change, on the operation that reached its block, so the save writes the rest and says what to decide.
import type { DocState, OpEffect, RefusalReason } from "@agentic-office/contracts";
import { ownStamp, type OpId, type TurnStamp } from "@agentic-office/types";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { registryOf, revisionsOf, stillAs } from "../revisions/registry/index.ts";
import { related } from "../wml/index.ts";

/**
 * The refusal of a write whose result `next` changed another author's pending change of `base`, or null; `index`: the
 * operation whose effect names the change's block, null when none does.
 */
export function foreignTaken(
  base: DocState,
  next: DocState,
  stamp: TurnStamp,
  effect: OpEffect,
  ops: readonly { readonly id: OpId }[],
): { readonly reason: RefusalReason; readonly index: number | null } | null {
  // One in a comment's own words goes with the comment, which is nobody's to decide.
  const said = related(relationshipsOf(base.doc, mainDocumentPart(base.doc)), "comments");
  const theirs = revisionsOf(base.doc).entries.filter((r) => r.part !== said && !ownStamp(stamp, r.author, r.date));
  if (theirs.length === 0) return null;
  const [was, now] = [revisionsOf(base.doc), revisionsOf(next.doc)];
  const taken = theirs.find((r) => !stillAs(r, was, now, stamp));
  if (taken === undefined) return null;
  const anchor = registryOf(base).byKey.get(taken.key)?.anchor ?? null;
  if (anchor === null)
    return {
      reason: { code: "core_fault", guard: "post_write_check", id: `${taken.key} changed` },
      index: null,
    };
  const reached = [...effect.changed, ...effect.deleted, ...effect.formatted];
  const at = ops.findIndex((o) => o.id === reached.find((e) => e.anchor === anchor)?.op);
  const revision = {
    key: taken.key,
    kind: taken.kind,
    author: taken.author,
    date: taken.date,
    yours: false,
    text: taken.text,
  };
  return {
    reason: { code: "overlaps_foreign_revision", anchor, revision },
    index: at < 0 ? null : at,
  };
}
