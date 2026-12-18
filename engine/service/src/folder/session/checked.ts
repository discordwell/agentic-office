// A save whose own checks fail on lines of its changes: those lines are held back and the rest is saved, each
// named with the check it failed, so the receipt says what was wrong and where. A statement no line of the save
// holds refuses the whole save, so a save never writes a file its own check fails on.
import type {
  Applied,
  CheckId,
  CheckResult,
  CheckStatement,
  FinishResult,
  PendingChange,
  ProjectedBlock,
  RefusalReason,
} from "@agentic-office/contracts";
import type { FolderBase, FolderProblem, LineAt } from "@agentic-office/contracts/folder";
import { statementText } from "@agentic-office/contracts/results";
import type { AnchorId } from "@agentic-office/types";
import { lineOf, type FolderPlan } from "../docx/plan/index.ts";
import { problem } from "./problems.ts";
import type { ReadDoc } from "./read.ts";
import type { Rendered } from "./render.ts";
import { lineOfBlock } from "./sync.ts";
import { targets } from "./trial.ts";
import type { SessionState } from "./types.ts";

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

/** One document the save wrote: where each block's change is told, and the folder's base before and after. */
interface Blamed {
  readonly read: ReadDoc;
  readonly blame: (anchor: string) => LineAt | null;
  readonly before: FolderBase;
  readonly rendered: Pick<Rendered, "base">;
}

/** The checks of the file itself, whose failure the turn's close refuses whole (session/kernel/close.ts). */
const OF_THE_FILE: ReadonlySet<CheckId> = new Set(["package", "signatures", "rights"]);

/** A block's pending changes and comments, by key: a row's own, the rows left out after it and its cells'. */
function keysOf(b: ProjectedBlock): (PendingChange | { readonly key: string })[] {
  if ("text" in b) return [...b.pending, ...b.comments];
  if (b.kind !== "row") return [];
  return [...b.pending, ...(b.after ?? []), ...b.grid.flatMap((g) => g.pending ?? [])];
}

/** The block of a base that holds this revision or comment, with the pending change where it is one. */
function holderOf(
  base: FolderBase,
  key: string,
): { readonly anchor: AnchorId; readonly change: PendingChange | null } | null {
  for (const [anchor, { block }] of base.blocks) {
    const held = keysOf(block).find(
      (k) => k.key === key || ("parts" in k && (k.parts ?? []).some((x) => x === key)),
    );
    if (held !== undefined) return { anchor, change: "kind" in held ? held : null };
  }
  return null;
}

/** The block a statement names: its anchor, or the block of its revision or comment before the save or after it. */
function blockOf(s: CheckStatement, l: Blamed): ReturnType<typeof holderOf> {
  if ("anchor" in s && typeof s.anchor === "string")
    return { anchor: s.anchor as AnchorId, change: null };
  const key = "rev" in s ? s.rev : "comment" in s ? s.comment : null;
  if (typeof key !== "string") return null;
  return holderOf(l.before, key) ?? holderOf(l.rendered.base, key);
}

/** The reason a held line gives: another author's change its write would alter, else the check that failed. */
function reasonOf(s: CheckStatement, anchor: AnchorId, change: PendingChange | null): RefusalReason {
  if (s.kind === "honesty.foreign_revision_changed" && change !== null && !change.yours)
    return { code: "overlaps_foreign_revision", anchor, revision: change };
  return { code: "core_fault", guard: "post_write_check", id: `check: ${s.kind}` };
}

/** A failing statement's problem: on the line of the change that reached its block, else on no line. */
function faultOf(
  s: CheckStatement,
  landed: readonly Blamed[],
): { readonly read: ReadDoc | null; readonly problem: FolderProblem } {
  for (const l of landed) {
    const held = blockOf(s, l);
    const at = held === null ? null : l.blame(held.anchor);
    if (held === null || at === null) continue;
    const wrote = l.read.agent.get(at.file)?.split("\n")[at.line - 1] ?? null;
    const said = `Once written, this line failed the save's own check (${s.kind}), so the save left it out and saved the rest. Write the line another way, or put it back as the document has it.`;
    const reason = reasonOf(s, held.anchor, held.change);
    return { read: l.read, problem: problem("core", at, said, { reason, wrote }) };
  }
  const text = statementText(s);
  const reason: RefusalReason = {
    code: "core_fault",
    guard: "post_write_check",
    id: `whole check: ${text}`,
  };
  const said = `Once written, the file failed the save's own check (${text}) on no line of this save, so the save wrote nothing.`;
  return { read: null, problem: problem("core", null, said, { reason }) };
}

/**
 * Per document of `docs`, a held line for each statement of the checks that `failing` names, on the line of the change
 * that reached its block; null when none failed. A statement on no line of this save is a problem on no line, which
 * refuses the save. The file's own checks are the turn's close's to refuse.
 */
export function checkFaults(
  failing: readonly CheckResult[],
  docs: readonly ReadDoc[],
  landed: readonly Blamed[],
): FolderProblem[][] | null {
  const statements = failing.flatMap((r) => (OF_THE_FILE.has(r.check) ? [] : r.statements));
  if (statements.length === 0) return null;
  const out = docs.map((): FolderProblem[] => []);
  for (const s of statements) {
    const f = faultOf(s, landed);
    out[Math.max(f.read === null ? 0 : docs.indexOf(f.read), 0)]?.push(f.problem);
  }
  return out;
}

/**
 * The failing checks a landing save is held by: a whole save's judged claim gives them, none once that claim closed
 * the turn; a save ao judges no claim for, as a partial one, asks each document's own checks.
 */
export async function failingOf(
  st: SessionState,
  docs: readonly ReadDoc[],
  judged: { readonly finish: FinishResult; readonly statement: unknown } | null,
): Promise<readonly CheckResult[]> {
  if (judged !== null)
    return judged.statement === null && "failing" in judged.finish ? judged.finish.failing : [];
  if (st.switches.voice !== "ao") return [];
  const out: CheckResult[] = [];
  for (const d of docs) {
    const r = await st.doc.check({ doc: d.doc.file }, st.call());
    if ("results" in r) out.push(...r.results.filter((x) => x.state === "fail"));
  }
  return out;
}
