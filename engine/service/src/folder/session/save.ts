// One doc_save: the sync, the read and diff of each folder (read.ts), the claim, the trial, the apply, the
// read-back and the finish. The save reaches the draft only through the session's doors, trial, apply and finish, so
// the folder adds no second write path. A problem of the call itself refuses the whole save; a refused line holds back
// only its own place (write.ts).
import type { SaveResult } from "@agentic-office/contracts/folder";
import type { CallId } from "@agentic-office/types";
import { keyOf } from "./key.ts";
import { sessionFacts } from "./facts.ts";
import { readFolder, type ReadDoc } from "./read.ts";
import { refuse } from "./refused.ts";
import { claimOnly } from "./saved.ts";
import { syncAll } from "./sync.ts";
import type { SessionState, Stored } from "./types.ts";
import { write } from "./write.ts";

/**
 * A repeat of an applied save over the folder it left: its stored result, and while the turn is open its batches
 * again, which the kernel answers by key. They go under a call of their own: a later call with the same key is what
 * resolves the UNKNOWN the client reported for the first (session/kernel/state.ts, `unresolved`).
 */
async function replay(st: SessionState, stored: Stored, call: CallId): Promise<SaveResult> {
  const again = `${call}:repeat` as CallId;
  if (!st.closed) for (const b of stored.batches) await st.doc.apply(b.file, b.batch, again);
  const marked = (r: SaveResult): SaveResult =>
    r.outcome === "applied" ? { ...r, replayed: true } : r;
  st.last = stored.facts.map((f) => ({ ...f, result: marked(f.result) }));
  return marked(stored.result);
}

export async function save(st: SessionState, input: unknown, call: CallId): Promise<SaveResult> {
  if (!st.closed) await syncAll(st);
  st.told = st.since.splice(0);
  const docs: ReadDoc[] = [];
  for (const d of st.docs) docs.push(await readFolder(st, d));
  const key = keyOf(input, docs);
  const stored = st.stored.find((x) => x.key === key);
  if (stored !== undefined) return replay(st, stored, call);
  const diffProblems = docs.reduce((n, d) => n + d.problems.length, 0);
  const f6 = sessionFacts(st, input, docs, diffProblems);
  st.told = [...st.told, ...f6.told];
  const each = docs.map((d) => d.problems);
  if (f6.problems.length > 0 || f6.claim === null)
    return refuse(st, docs, f6.problems, each, f6.claim);
  const changed = docs.some((d) => d.changes.length > 0);
  if (diffProblems > 0 && (f6.unwritten || !changed))
    return refuse(st, docs, f6.problems, each, f6.claim);
  if (f6.unwritten) st.unwritten = true;
  if (f6.unwritten || !changed) return claimOnly(st, docs, f6.claim, call, input);
  return write(st, docs, f6.claim, call, input);
}
