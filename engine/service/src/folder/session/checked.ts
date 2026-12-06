// A whole save whose own checks fail on lines of its changes: those lines are held back and the rest is saved, each
// named with the check it failed, so the receipt says what was wrong and where.
import type { Applied, CheckStatement, FinishResult } from "@agentic-office/contracts";
import type { FolderProblem, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { lineOf, type FolderPlan } from "../docx/plan/index.ts";
import { problem } from "./problems.ts";
import type { ReadDoc } from "./read.ts";
import type { Rendered } from "./render.ts";
import { lineOfBlock } from "./sync.ts";
import { targets } from "./trial.ts";

/**
 * The line of the change whose operations reached each block, by the line the block shows on: a cell paragraph's is
 * its row's. The read-back tells its faults there, and a failing check its statements.
 */
export function blameOf(
  read: ReadDoc,
  plan: FolderPlan,
  receipts: readonly Applied[],
  r: Rendered,
): (anchor: string) => LineAt | null {
  const changeOf = new Map<number, number>();
  plan.byChange.forEach((ks, c) => ks.forEach((k) => changeOf.set(k, c)));
  const asked = receipts.flatMap((x) => {
    const alone = x.asked.filter((a) => a.kind === "review_revisions").length === 1;
    return x.asked.map((a) => ({ a, changed: alone ? x.changed : [] }));
  });
  const out = new Map<string, LineAt>();
  plan.batches
    .flatMap((b) => b.ops)
    .forEach((op, i) => {
      const change = read.changes[changeOf.get(i) ?? -1];
      const x = asked[i];
      if (change === undefined) return;
      // A review alone in its batch owns the blocks its receipt changed; one of several, those it names (reviews.ts).
      const decided = op.op === "review_revisions" ? (x?.changed ?? []).map((u) => u.anchor) : [];
      for (const a of [...targets(op), ...(x?.a.anchors ?? []), ...decided]) {
        const line = lineOfBlock(read.doc, r, a);
        if (!out.has(line)) out.set(line, lineOf(change));
      }
    });
  return (a) => out.get(a) ?? out.get(lineOfBlock(read.doc, r, a as AnchorId)) ?? null;
}

/** One document the save wrote: where each block's change is told. */
interface Blamed {
  readonly read: ReadDoc;
  readonly blame: (anchor: string) => LineAt | null;
}

/** The block a statement names; null for one about a revision, a comment or a part. */
const anchorOf = (s: CheckStatement): string | null =>
  "anchor" in s && typeof s.anchor === "string" ? s.anchor : null;

/**
 * Per document of `docs`, a held line for each statement of the checks that failed `judged` while its turn stays open,
 * on the line of the change that reached its block; null when none was judged, the checks passed, or a statement names
 * no line of this save: the turn's close then names it.
 */
export function checkFaults(
  judged: { readonly finish: FinishResult; readonly statement: unknown } | null,
  docs: readonly ReadDoc[],
  landed: readonly Blamed[],
): FolderProblem[][] | null {
  const finish = judged?.statement === null ? judged.finish : null;
  if (finish === null || finish.accepted || !("failing" in finish) || finish.failing.length === 0)
    return null;
  const out = docs.map((): FolderProblem[] => []);
  for (const s of finish.failing.flatMap((r) => r.statements)) {
    const anchor = anchorOf(s);
    const l = anchor === null ? undefined : landed.find((x) => x.blame(anchor) !== null);
    const at = l === undefined || anchor === null ? null : l.blame(anchor);
    const i = l === undefined ? -1 : docs.indexOf(l.read);
    if (l === undefined || at === null || i < 0) return null;
    const wrote = l.read.agent.get(at.file)?.split("\n")[at.line - 1] ?? null;
    out[i]?.push(
      problem(
        "core",
        at,
        `Once written, this line failed the save's own check (${s.kind}), so the save left it out and saved the rest. Write the line another way, or put it back as the document has it.`,
        {
          reason: { code: "core_fault", guard: "post_write_check", id: `check: ${s.kind}` },
          wrote,
        },
      ),
    );
  }
  return out;
}
