// What an applied replacement kept, as its receipt lists it: each atom it matched, in place or deleted, and each other
// author's pending change in the block, untouched or holding the batch's edit.
import type { DocState } from "@agentic-office/contracts";
import type { DocOp, RevisionKey, ToolActor } from "@agentic-office/types";
import { tokensIn } from "@agentic-office/contracts/marks";
import type { Shown } from "../../core/checks/index.ts";
import { newRevisions, revisionsOf } from "../../core/revisions/registry/index.ts";

/** Other authors' changes the batch wrote inside: one a new revision nests in, or one split around ours. */
export function holdingOf(before: DocState, after: DocState): Set<RevisionKey> {
  const was = revisionsOf(before.doc).byKey;
  const out = new Set<RevisionKey>();
  for (const e of newRevisions(before.doc, after.doc)) if (e.within !== null) out.add(e.within);
  for (const e of revisionsOf(after.doc).entries) {
    const had = was.get(e.key)?.elements.length;
    if (had !== undefined && had < e.elements.length) out.add(e.key);
  }
  return out;
}

export function kept(
  op: Extract<DocOp, { op: "replace_text" }>,
  block: Shown | undefined,
  actor: ToolActor,
  holding: ReadonlySet<RevisionKey>,
): string[] {
  const atoms = tokensIn(op.expect).map(
    (a) => `${a} ${op.replace.includes(a) ? "in place" : "deleted"}`,
  );
  const others = (block?.pending ?? []).filter((p) => p.author !== actor.author);
  const groups = new Map<string, { author: string; inside: boolean; n: number }>();
  for (const p of others) {
    const inside = holding.has(p.key);
    const g = groups.get(`${inside}\u0000${p.author}`) ?? { author: p.author, inside, n: 0 };
    g.n += 1;
    groups.set(`${inside}\u0000${p.author}`, g);
  }
  const pending = [...groups.values()].map(({ author, inside, n }) => {
    const what = `${n} pending ${n === 1 ? "change" : "changes"} by ${author === "" ? "no author" : author}`;
    return inside
      ? `${what} kept, your edit inside ${n === 1 ? "it" : "them"}`
      : `${what} untouched`;
  });
  return [...atoms, ...pending];
}
