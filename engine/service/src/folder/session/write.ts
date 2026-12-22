// The write of a save whose call is in order: every place with a refused line is held back, the rest is planned,
// tried, applied and read back. A place the core refuses in the trial, or whose lines the read-back finds written
// otherwise, is held back too, and the rest goes again. When every change stands the claim is judged; when a line was
// refused the save is partial and judges none.
import type { Applied, FinishInput, OpBatch } from "@agentic-office/contracts";
import type { FolderNote, FolderProblem, SaveResult } from "@agentic-office/contracts/folder";
import type { CallId, DocOp, DraftRev } from "@agentic-office/types";
import { lineOf, mintedOf, planFolder, resolved, type FolderPlan } from "../docx/plan/index.ts";
import { WHOLE } from "../docx/diff/index.ts";
import { applyAll, type DocBatches } from "./apply.ts";
import { leftOut, notWritten } from "./problems.ts";
import type { ReadDoc } from "./read.ts";
import { refuse } from "./refused.ts";
import { claimOnly, landed } from "./saved.ts";
import { batchesOf, placedOf, problemFor, trialOf } from "./trial.ts";
import type { SessionState } from "./types.ts";
import type { Part } from "./partial.ts";

/** A held place can hold another back once a try writes it otherwise; three tries settle a save. */
const TRIES = 4;

/** One document's changes still in the save, by their index in its full list, and the draft the plan goes on. */
interface Kept {
  readonly idx: readonly number[];
  readonly read: ReadDoc;
  readonly draft: DraftRev;
}

/**
 * `draft`: the draft the plan goes on. After a take-back it is the session's draft now, two past the folder's: the
 * reverted blocks hold the folder's text again, and a batch on the older draft would read them as changed since.
 */
function keptOf(d: ReadDoc, held: ReadonlySet<string>, draft: DraftRev): Kept {
  const idx = d.changes.flatMap((c, k) => (held.has(d.places.ofChange(c)) ? [] : [k]));
  const changes = idx.map((k) => d.changes[k] as ReadDoc["changes"][number]);
  return { idx, read: { ...d, changes }, draft };
}

/** The changes of a kept document that share change c's place. */
function together(k: Kept, c: number): number[] {
  const place = k.read.places.ofChange(k.read.changes[c] as ReadDoc["changes"][number]);
  return k.read.changes.flatMap((x, j) => (k.read.places.ofChange(x) === place ? [j] : []));
}

/** An operation of a change the trial found already in effect, by the change's line: its index moves between tries. */
const doneKey = (c: ReadDoc["changes"][number] | undefined, op: DocOp): string => {
  const at = c === undefined ? null : lineOf(c);
  return `${at?.file}:${at?.line}\u0000${JSON.stringify(op)}`;
};

/**
 * The core's refusals, per document: each refused change's place is held, with its problems. Each operation already
 * in effect goes in `done`.
 */
async function trial(
  st: SessionState,
  kept: readonly Kept[],
  plans: readonly FolderPlan[],
  call: CallId,
  done: readonly Set<string>[],
  left: readonly FolderNote[][],
): Promise<{ readonly found: FolderProblem[][]; readonly more: boolean }> {
  const found: FolderProblem[][] = [];
  let more = false;
  for (const [i, k] of kept.entries()) {
    const plan = plans[i];
    if (plan === undefined || plan.batches.length === 0) {
      found.push([]);
      continue;
    }
    const facts = {
      doc: st.doc,
      file: k.read.doc.file,
      base: { ...k.read.doc.base, draft: k.draft },
      changes: k.read.changes,
      agent: k.read.agent,
      call,
      together: (c: number) => together(k, c),
    };
    const r = await trialOf(facts, placedOf(plan, k.draft));
    for (const x of r.done) done[i]?.add(doneKey(k.read.changes[x.change], x.op));
    left[i]?.push(...r.left.map((l) => ({ note: "part_left" as const, ...l })));
    more ||= r.done.length > 0;
    found.push(r.problems);
  }
  return { found, more };
}

/** The place of a problem the trial or the read-back told on a change's line. */
function placeOf(k: Kept, p: FolderProblem): string {
  const c = k.read.changes.find((x) => {
    const at = lineOf(x);
    return p.at !== null && at.file === p.at.file && at.line === p.at.line;
  });
  return c === undefined ? k.read.places.ofProblem(p) : k.read.places.ofChange(c);
}

export async function write(
  st: SessionState,
  docs: readonly ReadDoc[],
  claim: FinishInput,
  call: CallId,
  input: unknown,
): Promise<SaveResult> {
  const held = docs.map((d) => new Set(d.problems.map((p) => d.places.ofProblem(p))));
  const done = docs.map(() => new Set<string>());
  // What the trial left as the file has it, though it wrote the rest of its line.
  const left = docs.map((): FolderNote[] => []);
  const problems = docs.map((d): FolderProblem[] => [...d.problems]);
  let taken = false;
  for (let n = 0; n < TRIES; n++) {
    if (held.some((h) => h.has(WHOLE))) break;
    const now = (d: ReadDoc): DraftRev =>
      taken
        ? (st.doc.drafts().find((x) => x.file === d.doc.file)?.draft ?? d.doc.base.draft)
        : d.doc.base.draft;
    // A style's look goes with a line this try writes, so the changes are asked again with the places held so far.
    const full = docs.map(
      (d, i): ReadDoc => ({
        ...d,
        changes: d.without(held[i] ?? new Set()),
        notes: [...d.notes, ...(left[i] ?? [])],
      }),
    );
    const kept = full.map((d, i) => keptOf(d, held[i] ?? new Set(), now(d)));
    if (kept.every((k) => k.idx.length === 0)) break;
    const plans = kept.map((k, i) =>
      planFolder(
        k.read.changes,
        { ...k.read.doc.base, draft: k.draft },
        st.switches,
        { start: k.read.doc.start, ops: k.read.doc.ops },
        (c, op) => done[i]?.has(doneKey(k.read.changes[c], op)) === true,
        k.read.keeps,
      ),
    );
    const { found: tried, more } = await trial(st, kept, plans, call, done, left);
    if (more || tried.some((t) => t.length > 0)) {
      tried.forEach((t, i) => {
        for (const p of t) held[i]?.add(placeOf(kept[i] as Kept, p));
        problems[i]?.push(...t);
      });
      continue;
    }
    const sending: DocBatches[] = kept.flatMap((k, i) => {
      const placed = batchesOf(
        placedOf(plans[i] ?? { batches: [], byChange: [], kept: [] }, k.draft),
      );
      const ops = placed.flatMap((b) => b.placed);
      const batches = placed.map((b) => b.batch);
      const resolve = (b: OpBatch, done: readonly Applied[]): OpBatch =>
        resolved(b, mintedOf(ops, done));
      return batches.length === 0 ? [] : [{ file: k.read.doc.file, batches, resolve }];
    });
    // Every operation left was already in effect: the file is as the folder asks, and nothing is written.
    if (sending.length === 0) {
      if (held.some((h) => h.size > 0)) break;
      return claimOnly(st, full, claim, call, input);
    }
    const applied = await applyAll(st.doc, sending, call);
    if (!applied.ok) {
      const at = kept.findIndex((k) => k.read.doc.file === applied.file);
      const per = docs.map((): FolderProblem[] => []);
      const k = kept[at];
      const plan = plans[at];
      if (k !== undefined && plan !== undefined)
        per[at] = [problemFor(k.read, plan, applied.batch, applied.refused)];
      return refuse(st, docs, [], per, claim);
    }
    const partial = held.some((h) => h.size > 0);
    const part: Part | null = !partial
      ? null
      : {
          full,
          problems: problems.map((ps) => ps.map(leftOut)),
          kept: kept.map((k) => k.idx),
          lines: docs.map((d, i) => d.places.linesIn(held[i] ?? new Set())),
          anchors: docs.map((d, i) => d.places.anchorsIn(held[i] ?? new Set())),
        };
    const r = await landed(
      st,
      kept.map((k) => k.read),
      plans,
      applied.docs,
      claim,
      call,
      input,
      part,
    );
    if (!("retry" in r)) return r;
    taken = true;
    r.retry.forEach((faults, i) => {
      const k = kept[i] as Kept;
      for (const p of faults) held[i]?.add(placeOf(k, p));
      problems[i]?.push(...faults);
    });
  }
  return refuse(
    st,
    docs,
    [],
    problems.map((ps) => ps.map(notWritten)),
    claim,
  );
}
